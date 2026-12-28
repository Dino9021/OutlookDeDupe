"""
conflict_worker.py
QThread 背景工作：在獨立 COM Session 中將衝突郵件搬移到 Duplicates_Conflict 資料夾。
"""

import logging
import time
import threading
from datetime import datetime
from typing import Any, Dict, List, Set

import pythoncom
import win32com.client
from PySide6.QtCore import QThread, Signal

logger = logging.getLogger(__name__)

# 與 action_executor 相同的 RPC 保護常數
_RPC_ERROR_CODES = {-2147023170, -2147023174}
_MAX_CONSECUTIVE_RPC_ERRORS = 5
_MOVE_THROTTLE_SEC = 0.05


def _is_rpc_error(exc: Exception) -> bool:
    if hasattr(exc, "hresult"):
        return exc.hresult in _RPC_ERROR_CODES
    args = getattr(exc, "args", ())
    if args and isinstance(args[0], int):
        return args[0] in _RPC_ERROR_CODES
    return False


def _is_object_not_found(exc: Exception) -> bool:
    """判斷錯誤是否為 'An object cannot be found'（原件已不存在/已搬移）。"""
    err_str = str(exc)
    return "An object cannot be found" in err_str


class ConflictMoveTask:
    """單一衝突群組的搬移指令。"""

    def __init__(
        self,
        dedup_key: str,
        keeper_entry_id: str,
        move_items: List[Dict[str, str]],
        store_id: str,
        store_display_name: str,
        subject: str,
    ):
        self.dedup_key = dedup_key
        self.keeper_entry_id = keeper_entry_id
        self.move_items = move_items  # [{"entry_id": ..., "folder": ...}, ...]
        self.store_id = store_id
        self.store_display_name = store_display_name
        self.subject = subject


class ConflictMoveResult:
    """單封郵件的搬移結果。"""

    def __init__(self, entry_id: str, dedup_key: str, success: bool, error: str = ""):
        self.entry_id = entry_id
        self.dedup_key = dedup_key
        self.success = success
        self.error = error


def _extract_relative_folder_path(folder_path: str, store_root_path: str) -> str:
    """從完整的 folder_path 擷取相對於 Store 根目錄的路徑。"""
    fp = folder_path.replace("/", "\\")
    rp = store_root_path.replace("/", "\\")
    if fp.startswith(rp):
        rel = fp[len(rp):]
    else:
        rel = fp.rsplit("\\", 1)[-1] if "\\" in fp else fp
    return rel.strip("\\")


def _get_or_create_subfolder(parent_folder: Any, relative_path: str) -> Any:
    """在 parent_folder 下依照相對路徑建立子資料夾鏈。"""
    parts = [p for p in relative_path.replace("/", "\\").split("\\") if p]
    current = parent_folder
    for part in parts:
        found = False
        try:
            for i in range(1, current.Folders.Count + 1):
                if current.Folders.Item(i).Name == part:
                    current = current.Folders.Item(i)
                    found = True
                    break
        except Exception:
            pass
        if not found:
            current = current.Folders.Add(part)
    return current


class ConflictWorker(QThread):
    """
    背景執行緒：針對衝突郵件執行 Move 操作。
    獨立建立 COM Session。
    """

    log_message = Signal(str)
    progress = Signal(int, int)  # (completed, total)
    move_result = Signal(object)  # ConflictMoveResult
    finished_all = Signal(list)  # List[ConflictMoveResult]
    paused = Signal()  # 確認已暫停

    def __init__(
        self,
        profile_name: str,
        tasks: List[ConflictMoveTask],
        parent=None,
    ):
        super().__init__(parent)
        self._profile_name = profile_name
        self._tasks = tasks
        self._pause_event = threading.Event()
        self._pause_event.set()  # 初始為未暫停
        self._cancel_flag = threading.Event()

    def pause(self) -> None:
        self._pause_event.clear()

    def resume(self) -> None:
        self._pause_event.set()

    def _check_pause(self) -> None:
        """若已暫停，發出 paused 訊號並阻塞等待恢復。"""
        if not self._pause_event.is_set():
            self.paused.emit()
            self._pause_event.wait()

    def cancel(self) -> None:
        self._cancel_flag.set()
        self._pause_event.set()  # 避免卡在暫停狀態無法結束

    def _is_cancelled(self) -> bool:
        return self._cancel_flag.is_set()

    def run(self) -> None:
        pythoncom.CoInitialize()
        try:
            self._run_impl()
        except Exception as exc:
            logger.exception("ConflictWorker error")
            self.log_message.emit(f"[ERROR] 衝突處理執行錯誤: {exc}")
        finally:
            pythoncom.CoUninitialize()

    def _run_impl(self) -> None:
        self.log_message.emit(f"[INFO] 初始化 Outlook COM (Profile: {self._profile_name})")
        outlook = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")
        namespace.Logon(self._profile_name, "", False, False)

        all_results: List[ConflictMoveResult] = []

        # 按 store_id 分組，每個 store 建立一個 Duplicates_Conflict 資料夾
        store_tasks: Dict[str, List[ConflictMoveTask]] = {}
        for task in self._tasks:
            store_tasks.setdefault(task.store_id, []).append(task)

        total_mails = sum(len(t.move_items) for t in self._tasks)
        completed = 0

        try:
            for store_id, tasks in store_tasks.items():
                if self._is_cancelled():
                    break

                self._pause_event.wait()
                if self._is_cancelled():
                    break

                store = self._find_store(namespace, store_id)
                if store is None:
                    store_name = tasks[0].store_display_name if tasks else store_id[:20]
                    self.log_message.emit(f"[ERROR] 找不到帳號: {store_name}")
                    for task in tasks:
                        for item in task.move_items:
                            r = ConflictMoveResult(item["entry_id"], task.dedup_key, False, "Store not found")
                            all_results.append(r)
                            self.move_result.emit(r)
                    continue

                store_name = store.DisplayName
                ts = datetime.now().strftime("%Y%m%d %H%M%S")
                dup_folder_name = f"Duplicates_Conflict {ts}"

                try:
                    root_folder = store.GetRootFolder()
                    store_root_path = root_folder.FolderPath
                    dup_root = root_folder.Folders.Add(dup_folder_name)
                    self.log_message.emit(f"[INFO] 建立衝突處理資料夾: {dup_folder_name}")
                except Exception as exc:
                    self.log_message.emit(f"[ERROR] 無法建立資料夾: {exc}")
                    for task in tasks:
                        for item in task.move_items:
                            r = ConflictMoveResult(item["entry_id"], task.dedup_key, False, str(exc))
                            all_results.append(r)
                            self.move_result.emit(r)
                    continue

                consecutive_rpc_errors = 0
                rpc_aborted = False

                for task in tasks:
                    if self._is_cancelled() or rpc_aborted:
                        break

                    self._check_pause()
                    if self._is_cancelled() or rpc_aborted:
                        break

                    subject_clean = " ".join((task.subject or "").split())[:50]

                    for item in task.move_items:
                        if self._is_cancelled() or rpc_aborted:
                            break

                        self._check_pause()
                        if self._is_cancelled() or rpc_aborted:
                            break

                        eid = item["entry_id"]
                        folder_path = item.get("folder", "")

                        try:
                            mail_item = namespace.GetItemFromID(eid, store_id)

                            # 依原信件匣結構建立子資料夾
                            relative = _extract_relative_folder_path(folder_path, store_root_path)
                            if relative:
                                target_folder = _get_or_create_subfolder(dup_root, relative)
                            else:
                                target_folder = dup_root

                            mail_item.Move(target_folder)

                            r = ConflictMoveResult(eid, task.dedup_key, True)
                            all_results.append(r)
                            self.move_result.emit(r)
                            consecutive_rpc_errors = 0

                            self.log_message.emit(
                                f"[MOVE] 衝突處理: {subject_clean} → {dup_folder_name}/{relative}"
                            )

                            time.sleep(_MOVE_THROTTLE_SEC)

                        except Exception as exc:
                            # "An object cannot be found" 表示原件已不存在（可能已搬移），視為成功
                            if _is_object_not_found(exc):
                                r = ConflictMoveResult(eid, task.dedup_key, True)
                                all_results.append(r)
                                self.move_result.emit(r)
                                consecutive_rpc_errors = 0
                                self.log_message.emit(
                                    f"[MOVE] 衝突處理(原件已移除): {subject_clean}"
                                )
                            else:
                                r = ConflictMoveResult(eid, task.dedup_key, False, str(exc))
                                all_results.append(r)
                                self.move_result.emit(r)

                                is_rpc = _is_rpc_error(exc)
                                if is_rpc:
                                    consecutive_rpc_errors += 1
                                    if consecutive_rpc_errors >= _MAX_CONSECUTIVE_RPC_ERRORS:
                                        self.log_message.emit(
                                            f"[ERROR] COM 連線中斷（連續 {consecutive_rpc_errors} 次 RPC 錯誤），中止處理"
                                        )
                                        rpc_aborted = True
                                        break
                                else:
                                    consecutive_rpc_errors = 0

                                self.log_message.emit(
                                    f"[WARN] 搬移失敗: {subject_clean}: {exc}"
                                )

                        completed += 1
                        self.progress.emit(completed, total_mails)

        finally:
            try:
                namespace.Logoff()
            except Exception:
                pass

        self.log_message.emit(
            f"[INFO] 衝突處理完成: {sum(1 for r in all_results if r.success)} 封成功, "
            f"{sum(1 for r in all_results if not r.success)} 封失敗"
        )
        self.finished_all.emit(all_results)

    def _find_store(self, namespace: Any, store_id: str) -> Any:
        try:
            for i in range(1, namespace.Stores.Count + 1):
                s = namespace.Stores.Item(i)
                if s.StoreID == store_id:
                    return s
        except Exception as exc:
            logger.warning("Error finding store: %s", exc)
        return None

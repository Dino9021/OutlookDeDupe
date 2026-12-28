"""
count_worker.py
在背景 QThread 中查詢已勾選資料夾的郵件數量。
支援暫停/中斷。
"""

import logging
import threading
from typing import Any, Dict, Set

import pythoncom
import win32com.client
from PySide6.QtCore import QThread, Signal

from core.folder_walker import DUPLICATES_PREFIX

logger = logging.getLogger(__name__)


class CountWorker(QThread):
    """
    背景執行緒：查詢勾選資料夾的郵件數量。
    每完成一個資料夾就透過 Signal 回報結果，UI 即時更新 TreeView。
    """

    # Signal(entry_id, count, interrupted)
    folder_counted = Signal(str, int, bool)
    log_message = Signal(str)
    count_finished = Signal()

    def __init__(
        self,
        profile_name: str,
        checked_folders_by_store: Dict[str, Set[str]],
        parent=None,
    ):
        super().__init__(parent)
        self._profile_name = profile_name
        self._checked_folders_by_store = checked_folders_by_store

        self._pause_event = threading.Event()
        self._pause_event.set()
        self._cancel_flag = threading.Event()

    def pause(self) -> None:
        self._pause_event.clear()
        self.log_message.emit("[INFO] 郵件數量查詢已暫停")

    def resume(self) -> None:
        self._pause_event.set()
        self.log_message.emit("[INFO] 郵件數量查詢已繼續")

    def cancel(self) -> None:
        self._cancel_flag.set()
        self._pause_event.set()  # 解除暫停以便退出
        self.log_message.emit("[INFO] 郵件數量查詢已中斷")

    def _is_cancelled(self) -> bool:
        return self._cancel_flag.is_set()

    def run(self) -> None:
        pythoncom.CoInitialize()
        try:
            self._run_impl()
        except Exception as exc:
            logger.exception("CountWorker error")
            self.log_message.emit(f"[ERROR] 查詢郵件數量失敗: {exc}")
        finally:
            pythoncom.CoUninitialize()
            self.count_finished.emit()

    def _run_impl(self) -> None:
        self.log_message.emit("[INFO] 開始查詢郵件數量...")

        outlook = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")
        namespace.Logon(self._profile_name, "", False, False)

        try:
            total_folders = sum(len(ids) for ids in self._checked_folders_by_store.values())
            done = 0

            for store_id, entry_ids in self._checked_folders_by_store.items():
                if self._is_cancelled():
                    # 對尚未查詢的資料夾發出中斷訊號
                    for eid in entry_ids:
                        self.folder_counted.emit(eid, 0, True)
                    break

                store = self._find_store(namespace, store_id)
                if store is None:
                    self.log_message.emit(f"[WARN] 找不到 Store: {store_id[:20]}...")
                    for eid in entry_ids:
                        self.folder_counted.emit(eid, 0, True)
                    continue

                root = store.GetRootFolder()

                # 依資料夾名稱（小→大）遞迴收集勾選資料夾
                ordered_folders: list[Any] = []
                self._collect_checked_folders_sorted(root, entry_ids, ordered_folders)
                processed_eids: Set[str] = set()

                for folder in ordered_folders:
                    if self._is_cancelled():
                        break

                    # 暫停檢查點
                    self._pause_event.wait()

                    try:
                        eid = folder.EntryID
                    except Exception:
                        continue

                    processed_eids.add(eid)

                    try:
                        count = folder.Items.Count
                        folder_name = folder.Name
                        self.log_message.emit(f"[INFO] {folder_name}: {count} 封")
                        self.folder_counted.emit(eid, count, False)
                    except Exception as exc:
                        folder_name = getattr(folder, 'Name', '?')
                        self.log_message.emit(f"[WARN] 無法查詢 {folder_name}: {exc}")
                        self.folder_counted.emit(eid, 0, True)

                    done += 1

                # 標記未處理或找不到的資料夾
                remaining_ids = entry_ids - processed_eids
                if self._is_cancelled():
                    for eid in remaining_ids:
                        self.folder_counted.emit(eid, 0, True)
                else:
                    for eid in remaining_ids:
                        self.log_message.emit(f"[WARN] 找不到資料夾 EntryID: {eid[:20]}...")
                        self.folder_counted.emit(eid, 0, True)

            if self._is_cancelled():
                self.log_message.emit("[INFO] 郵件數量查詢已中斷")
            else:
                self.log_message.emit(f"[INFO] 郵件數量查詢完成 ({done}/{total_folders})")
        finally:
            try:
                namespace.Logoff()
            except Exception:
                pass

    def _find_store(self, namespace: Any, store_id: str) -> Any:
        try:
            for i in range(1, namespace.Stores.Count + 1):
                s = namespace.Stores.Item(i)
                if s.StoreID == store_id:
                    return s
        except Exception:
            pass
        return None

    def _collect_checked_folders_sorted(
        self, folder: Any, target_ids: Set[str], result: list[Any]
    ) -> None:
        """遞迴收集被勾選資料夾，子資料夾依名稱（小→大）排序。"""
        try:
            eid = folder.EntryID
            if eid in target_ids:
                result.append(folder)
        except Exception:
            pass

        try:
            children: list[Any] = []
            for i in range(1, folder.Folders.Count + 1):
                sub = folder.Folders.Item(i)
                if sub.Name.startswith(DUPLICATES_PREFIX):
                    continue
                children.append(sub)

            children.sort(key=lambda f: getattr(f, "Name", "").lower())

            for sub in children:
                self._collect_checked_folders_sorted(sub, target_ids, result)
        except Exception:
            pass

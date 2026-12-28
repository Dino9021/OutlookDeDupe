"""
worker_thread.py
在 QThread 中執行掃描與處理流程。
獨立初始化 COM Session（apartment-threaded 安全）。
支援暫停/取消旗標。
"""

import hashlib
import json
import logging
import os
import shutil
import threading
import time
from datetime import datetime
from typing import Any, Dict, List, Set

import pythoncom
import win32com.client
from PySide6.QtCore import QThread, Signal

from core.action_executor import ExecutionResult, Strategy, execute
from core.duplicate_engine import (
    DuplicateGroup,
    MailRecord,
    MailType,
    extract_mail_record,
    find_duplicates,
    refine_with_content_hash,
)
from core.folder_walker import DUPLICATES_PREFIX

logger = logging.getLogger(__name__)

REPORT_DIR = "reports"


def _sanitize_for_log(text: str) -> str:
    """將換行與多餘空白折疊為單一空白，避免日誌斷行。"""
    return " ".join((text or "").split())

# ── MailRecord 序列化/反序列化 ──

def _record_to_dict(rec: MailRecord) -> dict:
    return {
        "entry_id": rec.entry_id,
        "subject": rec.subject,
        "sender_name": rec.sender_name,
        "sender_email": rec.sender_email,
        "sent_on": rec.sent_on.isoformat() if rec.sent_on else None,
        "received_time": rec.received_time.isoformat() if rec.received_time else None,
        "to_recipients": rec.to_recipients,
        "to_emails": rec.to_emails,
        "cc_recipients": rec.cc_recipients,
        "cc_emails": rec.cc_emails,
        "message_id": rec.message_id,
        "attachment_count": rec.attachment_count,
        "folder_path": rec.folder_path,
        "folder_entry_id": rec.folder_entry_id,
        "store_id": rec.store_id,
        "mail_type": rec.mail_type.value if hasattr(rec.mail_type, 'value') else str(rec.mail_type),
        "body_hash": rec.body_hash,
        "attachment_hash": rec.attachment_hash,
        "size": rec.size,
    }

def _dict_to_record(d: dict) -> MailRecord:
    def _parse_dt(v):
        if v is None:
            return None
        try:
            return datetime.fromisoformat(v)
        except Exception:
            return None
    mt = d.get("mail_type", "RECEIVED")
    try:
        mail_type = MailType(mt)
    except Exception:
        mail_type = MailType.RECEIVED
    return MailRecord(
        entry_id=d["entry_id"],
        subject=d.get("subject", ""),
        sender_name=d.get("sender_name", ""),
        sender_email=d.get("sender_email", ""),
        sent_on=_parse_dt(d.get("sent_on")),
        received_time=_parse_dt(d.get("received_time")),
        to_recipients=d.get("to_recipients", ""),
        to_emails=d.get("to_emails", ""),
        cc_recipients=d.get("cc_recipients", ""),
        cc_emails=d.get("cc_emails", ""),
        message_id=d.get("message_id", ""),
        attachment_count=d.get("attachment_count", 0),
        folder_path=d.get("folder_path", ""),
        folder_entry_id=d.get("folder_entry_id", ""),
        store_id=d.get("store_id", ""),
        mail_type=mail_type,
        body_hash=d.get("body_hash", ""),
        attachment_hash=d.get("attachment_hash", ""),
        size=d.get("size", 0),
    )

def _entry_id_hash(entry_id: str) -> str:
    """Entry ID 太長，用 sha256 前 16 碼作為檔名。"""
    return hashlib.sha256(entry_id.encode("utf-8")).hexdigest()[:16]


class ScanWorker(QThread):
    """
    背景工作執行緒，負責：
    1. 獨立建立 COM Session
    2. 逐帳號讀取郵件、產生 DedupKey、分群比對
    3. 依策略執行移動
    4. 透過 Signal 回報進度

    必須在此執行緒內建立所有 COM 物件，不可從外部傳入。
    """

    # Signals
    progress = Signal(int, str)        # (percent, status_text)
    detail = Signal(str)               # 詳細文字
    log_message = Signal(str)          # 日誌行
    scan_finished = Signal(object)     # 完成結果 dict
    error = Signal(str)                # 錯誤訊息
    stores_processed = Signal(list)    # 已處理的 store_id 列表（用於重新載入樹）
    folder_counted = Signal(str, int, bool)  # (entry_id, count, interrupted) — 更新樹上數量

    def __init__(
        self,
        profile_name: str,
        checked_folders_by_store: Dict[str, Set[str]],
        strategy: str,
        tolerance_sec: int,
        enable_resume: bool = False,
        skip_entry_ids: Set[str] | None = None,
        session_id: str = "",
        parent=None,
    ):
        super().__init__(parent)
        self._profile_name = profile_name
        self._checked_folders_by_store = checked_folders_by_store
        self._strategy = strategy
        self._tolerance_sec = tolerance_sec
        self._enable_resume = enable_resume
        self._skip_entry_ids: Set[str] = skip_entry_ids or set()
        self._session_id = session_id or time.strftime("%Y%m%d_%H%M%S")

        # 動態 resume 目錄（含 session_id）
        self._resume_dir = os.path.join(REPORT_DIR, f"resume_{self._session_id}")
        self._resume_index = os.path.join(self._resume_dir, "index.json")

        # 暫停/取消控制
        self._pause_event = threading.Event()
        self._pause_event.set()  # 初始為未暫停
        self._cancel_flag = threading.Event()

    def pause(self) -> None:
        """暫停執行。"""
        self._pause_event.clear()
        self.log_message.emit("[INFO] 已暫停")

    def resume(self) -> None:
        """恢復執行。"""
        self._pause_event.set()
        self.log_message.emit("[INFO] 已恢復")

    def cancel(self) -> None:
        """取消執行（安全終止）。"""
        self._cancel_flag.set()
        self._pause_event.set()  # 解除暫停以便退出
        self.log_message.emit("[INFO] 正在取消...")

    def _check_pause(self) -> None:
        """暫停檢查點。"""
        self._pause_event.wait()

    def _is_cancelled(self) -> bool:
        return self._cancel_flag.is_set()

    def run(self) -> None:
        """
        QThread 的主要執行方法。
        在此執行緒中獨立建立 COM Session。
        """
        pythoncom.CoInitialize()
        try:
            self._run_impl()
        except Exception as exc:
            logger.exception("Worker thread error")
            self.error.emit(f"執行錯誤: {exc}")
        finally:
            pythoncom.CoUninitialize()

    def _run_impl(self) -> None:
        # 建立獨立的 COM Session
        self.log_message.emit(f"[INFO] 初始化 Outlook COM (Profile: {self._profile_name})")
        self.progress.emit(0, "初始化 COM Session...")

        outlook = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")
        namespace.Logon(self._profile_name, "", False, False)

        try:
            self._process_all_stores(namespace)
        finally:
            try:
                namespace.Logoff()
            except Exception:
                pass

    def _process_all_stores(self, namespace: Any) -> None:
        all_groups: Dict[str, List[DuplicateGroup]] = {}
        all_results: List[ExecutionResult] = []
        store_ids = list(self._checked_folders_by_store.keys())
        total_stores = len(store_ids)

        if total_stores == 0:
            self.log_message.emit("[WARN] 未選取任何資料夾。")
            self.scan_finished.emit({
                "execution_results": [],
                "all_groups": {},
            })
            return

        # ── Phase 1: 預先查詢所有勾選資料夾的郵件數量 ──
        self.log_message.emit("[INFO] ── 預先查詢所有勾選資料夾的郵件數量 ──")
        # before_counts: {entry_id: (folder_name, count)}
        before_counts: Dict[str, tuple] = {}
        for store_id in store_ids:
            if self._is_cancelled():
                break
            entry_ids = self._checked_folders_by_store[store_id]
            store = self._find_store(namespace, store_id)
            if store is None:
                continue
            root = store.GetRootFolder()
            target_folders: List[Any] = []
            self._find_checked_folders(root, entry_ids, target_folders)
            for folder in target_folders:
                if self._is_cancelled():
                    break
                try:
                    eid = folder.EntryID
                    count = folder.Items.Count
                    fname = folder.Name
                    before_counts[eid] = (fname, count)
                    self.log_message.emit(f"[INFO]   {fname}: {count} 封")
                    self.folder_counted.emit(eid, count, False)
                except Exception as exc:
                    fname = getattr(folder, 'Name', '?')
                    self.log_message.emit(f"[WARN]   無法查詢 {fname}: {exc}")

        if self._is_cancelled():
            self.scan_finished.emit({"execution_results": [], "all_groups": {}})
            return

        self.log_message.emit(f"[INFO] 預查完成，共 {len(before_counts)} 個資料夾")
        self.log_message.emit("[INFO] ── 開始去重掃描 ──")

        # 初始化 resume 目錄（若啟用）
        self._init_resume_index()

        # 已完成的 entry_id 集合（含 resume 跳過的 — 只跳完整完成的）
        completed_entry_ids: Set[str] = set()
        if self._skip_entry_ids and self._enable_resume:
            completed_entry_ids = self._get_completed_entry_ids() & self._skip_entry_ids

        # 若有 resume 快取，先載入已完成資料夾的 MailRecord（跨資料夾比對用）
        cached_records: List[MailRecord] = []
        if completed_entry_ids and self._enable_resume:
            self.log_message.emit(
                f"[INFO] 載入 {len(completed_entry_ids)} 個已完成資料夾的快取記錄..."
            )
            cached_records = self._load_cached_records()
            self.log_message.emit(
                f"[INFO] 已載入 {len(cached_records)} 封快取郵件記錄"
            )

        # ── Phase 2: 逐帳號掃描去重 ──
        for store_idx, store_id in enumerate(store_ids):
            if self._is_cancelled():
                break

            checked_entry_ids = self._checked_folders_by_store[store_id]
            # 過濾掉已完成的資料夾
            remaining_ids = checked_entry_ids - completed_entry_ids
            if not remaining_ids:
                self.log_message.emit(f"[INFO] 帳號 {store_id[:20]}... 所有資料夾已處理，跳過")
                continue

            store = self._find_store(namespace, store_id)
            if store is None:
                self.log_message.emit(f"[ERROR] 找不到 Store: {store_id[:20]}...")
                continue

            store_name = store.DisplayName
            self.log_message.emit(f"[INFO] 開始掃描帳號: {store_name}")
            base_percent = int((store_idx / total_stores) * 100)

            records = self._collect_records(
                namespace, store, remaining_ids, base_percent, total_stores
            )

            if self._is_cancelled():
                break

            # 合併快取記錄（跨資料夾重複比對需要）
            # 只合併相同 store_id 的快取記錄
            store_cached = [r for r in cached_records if r.store_id == store.StoreID]
            all_records_for_dedup = records + store_cached

            self.log_message.emit(
                f"[INFO] {store_name}: 共讀取 {len(records)} 封郵件"
                + (f" (加上 {len(store_cached)} 封快取)" if store_cached else "")
            )

            groups = find_duplicates(all_records_for_dedup, self._tolerance_sec)
            self.log_message.emit(
                f"[INFO] {store_name}: 發現 {len(groups)} 組重複 "
                f"({sum(1 for g in groups if g.is_conflict)} 組跨資料夾衝突)"
            )

            refined_groups: List[DuplicateGroup] = []
            for g in groups:
                if self._is_cancelled():
                    break
                try:
                    refined = refine_with_content_hash(g, namespace, store_id)
                    refined_groups.extend(refined)
                except Exception as exc:
                    logger.warning("Content hash refinement error: %s", exc)
                    refined_groups.append(g)

            if self._is_cancelled():
                break

            all_groups[store_id] = refined_groups

            root_folder = store.GetRootFolder()
            exec_result = execute(
                groups=refined_groups,
                strategy=self._strategy,
                namespace=namespace,
                store_id=store_id,
                store_display_name=store_name,
                store_root_folder=root_folder,
                pause_check=self._check_pause,
                cancel_check=self._is_cancelled,
                progress_callback=lambda moved, total: self.detail.emit(
                    f"已移動: {moved} / {total} 封"
                ),
                move_callback=lambda rec, target: self.log_message.emit(
                    f"[MOVE] 將 {rec.folder_path} 中 "
                    f"{rec.received_time or rec.sent_on or '?'} "
                    f"來自 {rec.sender_name} <{rec.sender_email}> "
                    f"寄給 {rec.to_recipients} <{rec.to_emails}> "
                    f"主旨為 {_sanitize_for_log(rec.subject)} 的信件搬移至 {target}"
                ),
            )
            all_results.append(exec_result)

            self.log_message.emit(
                f"[INFO] {store_name}: 完成 — "
                f"移動 {exec_result.mails_moved} 封, "
                f"衝突 {exec_result.conflicts_skipped} 組, "
                f"錯誤 {exec_result.errors} 筆"
            )

            # 標記此帳號的資料夾為已完成
            completed_entry_ids.update(remaining_ids)

        # ── Phase 3: 重新查詢處理後的郵件數量 + 日誌報告 ──
        if all_results and any(r.mails_moved > 0 for r in all_results):
            self.log_message.emit("[INFO] ── 查詢去重後的郵件數量 ──")
            for store_id in store_ids:
                if self._is_cancelled():
                    break
                entry_ids = self._checked_folders_by_store[store_id]
                store = self._find_store(namespace, store_id)
                if store is None:
                    continue
                root = store.GetRootFolder()
                target_folders_after: List[Any] = []
                self._find_checked_folders(root, entry_ids, target_folders_after)
                for folder in target_folders_after:
                    try:
                        eid = folder.EntryID
                        after_count = folder.Items.Count
                        fname = folder.Name
                        before_info = before_counts.get(eid)
                        if before_info:
                            b_name, b_count = before_info
                            self.log_message.emit(
                                f"[INFO]   {fname}: {b_count} 封 → {after_count} 封"
                            )
                        else:
                            self.log_message.emit(
                                f"[INFO]   {fname}: {after_count} 封"
                            )
                        self.folder_counted.emit(eid, after_count, False)
                    except Exception as exc:
                        fname = getattr(folder, 'Name', '?')
                        self.log_message.emit(f"[WARN]   無法查詢 {fname}: {exc}")

        # ── Phase 4: 總報告 ──
        self.log_message.emit("[INFO] ══════════ 總報告 ══════════")
        total_moved = sum(r.mails_moved for r in all_results)
        total_conflicts = sum(r.conflicts_skipped for r in all_results)
        total_errors = sum(r.errors for r in all_results)
        total_groups = sum(r.groups_processed for r in all_results)
        self.log_message.emit(f"[INFO]   帳號數: {len(all_results)}")
        self.log_message.emit(f"[INFO]   重複群組: {total_groups} 組")
        self.log_message.emit(f"[INFO]   移動郵件: {total_moved} 封")
        self.log_message.emit(f"[INFO]   跨資料夾衝突: {total_conflicts} 組")
        self.log_message.emit(f"[INFO]   錯誤: {total_errors} 筆")
        if before_counts:
            total_before = sum(c for _, c in before_counts.values())
            self.log_message.emit(f"[INFO]   處理前信件總數: {total_before} 封")
            self.log_message.emit(f"[INFO]   移動後淨減: {total_moved} 封")
        self.log_message.emit("[INFO] ════════════════════════════")

        status = "已取消" if self._is_cancelled() else "完成"
        self.progress.emit(100 if not self._is_cancelled() else 0, status)

        # resume 目錄保留作為紀錄（不再刪除）

        self.scan_finished.emit({
            "execution_results": all_results,
            "all_groups": all_groups,
        })

        if all_results and any(r.mails_moved > 0 for r in all_results):
            processed_ids = [r.store_id for r in all_results if r.mails_moved > 0]
            self.stores_processed.emit(processed_ids)

    def _find_store(self, namespace: Any, store_id: str) -> Any:
        """從 Namespace.Stores 中找到指定 StoreID 的 Store。"""
        try:
            for i in range(1, namespace.Stores.Count + 1):
                s = namespace.Stores.Item(i)
                if s.StoreID == store_id:
                    return s
        except Exception as exc:
            logger.warning("Error finding store: %s", exc)
        return None

    def _collect_records(
        self,
        namespace: Any,
        store: Any,
        checked_entry_ids: Set[str],
        base_percent: int,
        total_stores: int,
    ) -> List[MailRecord]:
        """遞迴收集一個 Store 下所有被勾選資料夾的郵件記錄。"""
        records: List[MailRecord] = []
        store_id = store.StoreID
        root = store.GetRootFolder()

        # 收集所有需處理的資料夾（扁平化）
        target_folders: List[Any] = []
        self._find_checked_folders(root, checked_entry_ids, target_folders)

        total_folders = len(target_folders)
        for folder_idx, folder in enumerate(target_folders):
            if self._is_cancelled():
                break

            folder_name = folder.Name
            # 再次確認跳過 Duplicates（防禦性）
            if folder_name.startswith(DUPLICATES_PREFIX):
                self.log_message.emit(f"[WARN] 跳過: {folder_name}")
                continue

            try:
                items = folder.Items
                item_count = items.Count
            except Exception as exc:
                self.log_message.emit(f"[WARN] 無法讀取 {folder_name}: {exc}")
                continue

            self.log_message.emit(f"[INFO] {folder_name}: {item_count} 封郵件")

            try:
                folder_eid = folder.EntryID
            except Exception:
                folder_eid = ""

            # 排序：由最舊到最新（ReceivedTime 升冪）
            try:
                items.Sort("[ReceivedTime]", False)  # False = ascending
                self.log_message.emit(f"[INFO]   {folder_name}: 已依時間排序（舊→新）")
            except Exception as exc:
                logger.debug("Cannot sort items in %s: %s", folder_name, exc)

            # 續掃：取得此資料夾的最後儲存時間，跳過已掃描的郵件
            resume_cutoff = self._get_folder_resume_cutoff(folder_eid)
            if resume_cutoff:
                self.log_message.emit(
                    f"[INFO]   {folder_name}: 續掃模式，跳過 {resume_cutoff} 之前的郵件"
                )

            # 增量寫入：按月份分檔，每 100 封 flush
            FLUSH_SIZE = 100
            month_buffers: Dict[str, List[MailRecord]] = {}  # "YYYYMM" → records
            folder_scanned = 0
            skipped_count = 0

            last_pct = -1
            folder_records: List[MailRecord] = []

            for item_idx in range(1, item_count + 1):
                if self._is_cancelled():
                    break
                self._check_pause()

                try:
                    mail_item = items.Item(item_idx)
                except Exception as exc:
                    logger.debug("Cannot access item %d in %s: %s", item_idx, folder_name, exc)
                    folder_scanned = item_idx
                    continue

                # 續掃：跳過已儲存的郵件
                if resume_cutoff:
                    try:
                        rt = mail_item.ReceivedTime
                        if rt is not None:
                            item_dt = datetime(rt.year, rt.month, rt.day,
                                               rt.hour, rt.minute, rt.second)
                            if item_dt <= resume_cutoff:
                                skipped_count += 1
                                folder_scanned = item_idx
                                # 每 1% 仍然更新進度
                                pct = int((item_idx / item_count) * 100)
                                if pct > last_pct:
                                    last_pct = pct
                                    self.log_message.emit(
                                        f"[INFO]   {folder_name}: {item_idx}/{item_count} ({pct}%) [跳過已掃描]"
                                    )
                                continue
                    except Exception:
                        pass  # 無法取得時間的郵件仍需掃描

                try:
                    record = extract_mail_record(mail_item, folder, store_id)
                    if record is not None:
                        folder_records.append(record)

                        # 按月份分桶
                        month_key = self._get_month_key(record)
                        month_buffers.setdefault(month_key, []).append(record)

                        # 每個月份累積 FLUSH_SIZE 筆就寫入
                        if len(month_buffers[month_key]) >= FLUSH_SIZE:
                            self._flush_month_buffer(
                                folder_eid, folder_name, month_key,
                                month_buffers[month_key], record,
                            )
                            month_buffers[month_key] = []
                except Exception as exc:
                    logger.debug("Error reading item %d in %s: %s", item_idx, folder_name, exc)

                folder_scanned = item_idx

                # 每 1% 顯示進度
                pct = int((item_idx / item_count) * 100)
                if pct > last_pct:
                    last_pct = pct
                    self.log_message.emit(
                        f"[INFO]   {folder_name}: {item_idx}/{item_count} ({pct}%)"
                    )

            # 寫入所有月份的剩餘記錄
            for mk, buf in month_buffers.items():
                if buf:
                    last_rec = buf[-1] if buf else None
                    self._flush_month_buffer(folder_eid, folder_name, mk, buf, last_rec)

            if skipped_count > 0:
                self.log_message.emit(
                    f"[INFO]   {folder_name}: 跳過 {skipped_count} 封已掃描郵件"
                )

            # 標記此資料夾掃描完成
            if not self._is_cancelled():
                self._mark_folder_complete(folder_eid)

            records.extend(folder_records)

        return records

    def _find_checked_folders(
        self, folder: Any, checked_entry_ids: Set[str], result: List[Any]
    ) -> None:
        """遞迴找出所有被勾選的資料夾 COM 物件（子資料夾名稱小→大）。"""
        try:
            entry_id = folder.EntryID
            if entry_id in checked_entry_ids:
                result.append(folder)
        except Exception:
            pass

        try:
            children: List[Any] = []
            for i in range(1, folder.Folders.Count + 1):
                sub = folder.Folders.Item(i)
                if sub.Name.startswith(DUPLICATES_PREFIX):
                    continue
                children.append(sub)

            children.sort(key=lambda f: getattr(f, "Name", "").lower())

            for sub in children:
                self._find_checked_folders(sub, checked_entry_ids, result)
        except Exception:
            pass

    # ──────────────────────── 中斷續掃（按月份增量寫入） ──────────────────────

    @staticmethod
    def _get_month_key(rec: MailRecord) -> str:
        """從 MailRecord 取得月份 key (YYYYMM)。"""
        dt = rec.received_time or rec.sent_on
        if dt:
            return dt.strftime("%Y%m")
        return "000000"  # 無日期的郵件

    def _flush_month_buffer(self, folder_entry_id: str, folder_name: str,
                            month_key: str, records: List[MailRecord],
                            last_record: MailRecord | None) -> None:
        """將一個月份的 MailRecord 追加寫入對應的月份檔案（原子寫入）。"""
        if not self._enable_resume or not records:
            return
        try:
            os.makedirs(self._resume_dir, exist_ok=True)
            fhash = _entry_id_hash(folder_entry_id)
            fname = f"{fhash}_{month_key}.json"
            fpath = os.path.join(self._resume_dir, fname)

            # 讀取已有的月份檔（追加模式）
            existing: List[dict] = []
            if os.path.exists(fpath):
                try:
                    with open(fpath, "r", encoding="utf-8") as f:
                        existing = json.load(f)
                except Exception:
                    existing = []

            # 追加新記錄
            existing.extend([_record_to_dict(r) for r in records])

            # 原子寫入
            tmp_path = fpath + ".tmp"
            with open(tmp_path, "w", encoding="utf-8") as f:
                json.dump(existing, f, ensure_ascii=False)
            if os.path.exists(fpath):
                os.remove(fpath)
            os.rename(tmp_path, fpath)

            # 更新 index
            self._update_folder_index(
                folder_entry_id, folder_name, fname, len(existing),
                last_record,
            )
        except Exception as exc:
            logger.warning("Failed to flush month %s for %s: %s",
                           month_key, folder_name, exc)

    def _update_folder_index(self, folder_entry_id: str, folder_name: str,
                             fname: str, month_record_count: int,
                             last_record: MailRecord | None) -> None:
        """更新 index.json 中的資料夾資訊。"""
        try:
            index = self._load_resume_index_raw()
            folder_info = index.setdefault("folders", {}).setdefault(folder_entry_id, {
                "name": folder_name,
                "files": [],
                "record_count": 0,
                "complete": False,
                "last_saved_time": None,
            })
            folder_info["name"] = folder_name
            if fname not in folder_info.get("files", []):
                folder_info.setdefault("files", []).append(fname)
            # 累計記錄數
            folder_info["record_count"] = folder_info.get("record_count", 0) + month_record_count - (
                # 已有的該月紀錄已在 month_record_count 中，但我們只追加了差異
                # 這裡直接重新計算所有檔案的總數更準確
                0
            )
            # 更準確的做法：直接記錄最後存檔時間
            if last_record:
                dt = last_record.received_time or last_record.sent_on
                if dt:
                    folder_info["last_saved_time"] = dt.isoformat()
            folder_info["timestamp"] = time.strftime("%Y-%m-%d %H:%M:%S")
            index["timestamp"] = time.strftime("%Y-%m-%d %H:%M:%S")

            self._atomic_write_index(index)
        except Exception as exc:
            logger.warning("Failed to update folder index: %s", exc)

    def _atomic_write_index(self, index: dict) -> None:
        """原子寫入 index.json。"""
        tmp_idx = self._resume_index + ".tmp"
        with open(tmp_idx, "w", encoding="utf-8") as f:
            json.dump(index, f, ensure_ascii=False, indent=2)
        if os.path.exists(self._resume_index):
            os.remove(self._resume_index)
        os.rename(tmp_idx, self._resume_index)

    def _mark_folder_complete(self, folder_entry_id: str) -> None:
        """標記資料夾掃描完成。"""
        if not self._enable_resume:
            return
        try:
            index = self._load_resume_index_raw()
            if folder_entry_id in index.get("folders", {}):
                index["folders"][folder_entry_id]["complete"] = True
                index["folders"][folder_entry_id]["timestamp"] = time.strftime("%Y-%m-%d %H:%M:%S")
                self._atomic_write_index(index)
        except Exception as exc:
            logger.warning("Failed to mark folder complete: %s", exc)

    def _init_resume_index(self) -> None:
        """掃描開始時初始化 index.json（如果是全新掃描）。"""
        if not self._enable_resume:
            return
        try:
            os.makedirs(self._resume_dir, exist_ok=True)
            if not self._skip_entry_ids:
                # 全新掃描 — 清空舊的 resume 目錄
                if os.path.isdir(self._resume_dir):
                    shutil.rmtree(self._resume_dir)
                os.makedirs(self._resume_dir, exist_ok=True)
            if not os.path.exists(self._resume_index):
                index = {
                    "profile": self._profile_name,
                    "strategy": self._strategy,
                    "tolerance_sec": self._tolerance_sec,
                    "session_id": self._session_id,
                    "folders": {},
                    "timestamp": time.strftime("%Y-%m-%d %H:%M:%S"),
                }
                self._atomic_write_index(index)
        except Exception as exc:
            logger.warning("Failed to init resume index: %s", exc)

    def _load_resume_index_raw(self) -> dict:
        try:
            if os.path.exists(self._resume_index):
                with open(self._resume_index, "r", encoding="utf-8") as f:
                    return json.load(f)
        except Exception:
            pass
        return {
            "profile": self._profile_name,
            "strategy": self._strategy,
            "tolerance_sec": self._tolerance_sec,
            "folders": {},
            "timestamp": "",
        }

    def _get_folder_resume_cutoff(self, folder_entry_id: str) -> datetime | None:
        """取得此資料夾上次掃描到的最後時間點，用於續掃跳過。"""
        if not self._enable_resume or not folder_entry_id:
            return None
        try:
            index = self._load_resume_index_raw()
            folder_info = index.get("folders", {}).get(folder_entry_id)
            if not folder_info:
                return None
            if folder_info.get("complete"):
                return None  # 已完成的資料夾由 skip_entry_ids 處理
            last_time = folder_info.get("last_saved_time")
            if last_time:
                return datetime.fromisoformat(last_time)
        except Exception:
            pass
        return None

    def _load_cached_records(self) -> List[MailRecord]:
        """讀取已快取的所有資料夾 MailRecord（完整+部分），用於跨資料夾比對。"""
        records: List[MailRecord] = []
        try:
            index = self._load_resume_index_raw()
            for eid, info in index.get("folders", {}).items():
                loaded = 0
                for fname in info.get("files", []):
                    fpath = os.path.join(self._resume_dir, fname)
                    if not os.path.exists(fpath):
                        continue
                    try:
                        with open(fpath, "r", encoding="utf-8") as f:
                            batch = json.load(f)
                        for d in batch:
                            try:
                                records.append(_dict_to_record(d))
                                loaded += 1
                            except Exception:
                                pass
                    except Exception:
                        pass
                complete = "完成" if info.get('complete') else "部分"
                last_t = info.get('last_saved_time', '?')
                self.log_message.emit(
                    f"[INFO]   已載入快取: {info.get('name', '?')} "
                    f"({loaded} 封, {complete}, 最後: {last_t})"
                )
        except Exception as exc:
            logger.warning("Failed to load cached records: %s", exc)
        return records

    def _get_completed_entry_ids(self) -> Set[str]:
        """從 index 取得所有已完成（complete=True）的資料夾 entry_id。"""
        result: Set[str] = set()
        try:
            index = self._load_resume_index_raw()
            for eid, info in index.get("folders", {}).items():
                if info.get("complete"):
                    result.add(eid)
        except Exception:
            pass
        return result

    def _cleanup_resume_dir(self) -> None:
        """掃描正常完成 — 保留 resume 目錄作為紀錄（不再刪除）。"""
        pass

    @staticmethod
    def _find_latest_resume_dir() -> str | None:
        """掃描 reports/ 下最新的 resume_* 目錄。"""
        try:
            if not os.path.isdir(REPORT_DIR):
                return None
            dirs = [
                d for d in os.listdir(REPORT_DIR)
                if d.startswith("resume_") and os.path.isdir(os.path.join(REPORT_DIR, d))
            ]
            if not dirs:
                return None
            dirs.sort(reverse=True)  # 最新的排前面
            return os.path.join(REPORT_DIR, dirs[0])
        except Exception:
            return None

    @staticmethod
    def load_resume_state() -> dict | None:
        """讀取最新的 resume index，不存在或無效時回傳 None。"""
        try:
            resume_dir = ScanWorker._find_latest_resume_dir()
            if not resume_dir:
                return None
            index_path = os.path.join(resume_dir, "index.json")
            if not os.path.exists(index_path):
                return None
            with open(index_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if not data.get("folders"):
                return None
            # 附加 resume_dir 供後續使用
            data["_resume_dir"] = resume_dir
            return data
        except Exception:
            return None

    @staticmethod
    def remove_resume_files() -> None:
        """外部呼叫：刪除最新的 resume 目錄。"""
        try:
            resume_dir = ScanWorker._find_latest_resume_dir()
            if resume_dir and os.path.isdir(resume_dir):
                shutil.rmtree(resume_dir)
        except Exception:
            pass

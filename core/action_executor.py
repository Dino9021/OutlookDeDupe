"""
action_executor.py
負責建立 Duplicates 資料夾並將重複郵件安全移入。
禁止任何形式的永久刪除。
"""

import logging
import time
from dataclasses import dataclass, field
from datetime import datetime
from typing import Any, Dict, List

from core.duplicate_engine import DuplicateGroup, MailRecord

logger = logging.getLogger(__name__)

# RPC 錯誤碼（Outlook COM Session 斷線）
_RPC_ERROR_CODES = {-2147023170, -2147023174}  # RPC call failed, RPC server unavailable
_MAX_CONSECUTIVE_RPC_ERRORS = 5
_MOVE_THROTTLE_SEC = 0.05  # 每次 Move 後延遲 50ms


def _is_rpc_error(exc: Exception) -> bool:
    """檢查是否為 Outlook COM RPC 斷線錯誤。"""
    if hasattr(exc, 'hresult'):
        return exc.hresult in _RPC_ERROR_CODES
    # pywintypes.com_error: (hresult, msg, ...)
    args = getattr(exc, 'args', ())
    if args and isinstance(args[0], int):
        return args[0] in _RPC_ERROR_CODES
    return False


def _sanitize_subject_for_log(subject: str, max_len: int = 50) -> str:
    """清理主旨中的換行與多餘空白，避免日誌被撐開。"""
    clean = " ".join((subject or "").split())
    return clean[:max_len]


class Strategy:
    DRY_RUN = "dry_run"
    KEEP_OLDEST = "keep_oldest"
    KEEP_NEWEST = "keep_newest"


@dataclass
class MoveResult:
    """單封郵件的移動結果。"""
    entry_id: str
    subject: str
    original_folder: str
    target_folder: str
    success: bool
    error: str = ""


@dataclass
class ExecutionResult:
    """單一帳號的執行結果。"""
    store_display_name: str
    store_id: str
    strategy: str
    duplicates_folder_name: str = ""
    groups_processed: int = 0
    mails_moved: int = 0
    conflicts_skipped: int = 0
    errors: int = 0
    move_results: List[MoveResult] = field(default_factory=list)
    conflict_groups: List[DuplicateGroup] = field(default_factory=list)


def select_keeper(group: DuplicateGroup, strategy: str) -> MailRecord:
    """
    從重複群組中選出要保留的那封郵件。
    keep_oldest: 以 ReceivedTime 或 SentOn 最早者
    keep_newest: 以 ReceivedTime 或 SentOn 最晚者
    """
    def sort_key(rec: MailRecord) -> datetime:
        dt = rec.received_time or rec.sent_on
        if dt is None:
            return datetime.min if strategy == Strategy.KEEP_NEWEST else datetime.max
        return dt

    if strategy == Strategy.KEEP_OLDEST:
        return min(group.mails, key=sort_key)
    else:
        return max(group.mails, key=sort_key)


def _get_or_create_subfolder(parent_folder: Any, relative_path: str) -> Any:
    """
    在 parent_folder 下依照相對路徑建立（若不存在）子資料夾鏈。
    relative_path 例如: "Inbox" 或 "Projects\\2026"
    """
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
            try:
                current = current.Folders.Add(part)
                logger.debug("Created subfolder: %s", part)
            except Exception as exc:
                logger.error("Failed to create subfolder '%s': %s", part, exc)
                raise
    return current


def _extract_relative_folder_path(folder_path: str, store_root_path: str) -> str:
    """
    從完整的 folder_path 擷取相對於 Store 根目錄的路徑。
    例如: "\\\\user@company.com\\Inbox" → "Inbox"
    """
    # 移除 Store 根目錄前綴
    fp = folder_path.replace("/", "\\")
    rp = store_root_path.replace("/", "\\")
    if fp.startswith(rp):
        rel = fp[len(rp):]
    else:
        # fallback: 取最後一段
        rel = fp.rsplit("\\", 1)[-1] if "\\" in fp else fp

    return rel.strip("\\")


def execute(
    groups: List[DuplicateGroup],
    strategy: str,
    namespace: Any,
    store_id: str,
    store_display_name: str,
    store_root_folder: Any,
    pause_check: Any = None,
    cancel_check: Any = None,
    progress_callback: Any = None,
    move_callback: Any = None,
) -> ExecutionResult:
    """
    對一個帳號（Store）的重複群組執行指定策略。

    pause_check: callable，回傳後表示可繼續（用於暫停等待）
    cancel_check: callable，回傳 True 表示需取消
    progress_callback: callable(moved_count, total_to_move)
    move_callback: callable(rec, target_folder_path) — 每移動一封信時呼叫
    """
    timestamp = datetime.now().strftime("%Y%m%d %H%M%S")
    dup_folder_name = f"Duplicates {timestamp}"

    result = ExecutionResult(
        store_display_name=store_display_name,
        store_id=store_id,
        strategy=strategy,
        duplicates_folder_name=dup_folder_name,
    )

    # 收集衝突群組
    conflict_groups = [g for g in groups if g.is_conflict]
    actionable_groups = [g for g in groups if not g.is_conflict]
    result.conflict_groups = conflict_groups
    result.conflicts_skipped = len(conflict_groups)

    if strategy == Strategy.DRY_RUN:
        result.groups_processed = len(groups)
        logger.info("Dry run: %d groups found, %d conflicts.", len(groups), len(conflict_groups))
        return result

    # 計算需移動的郵件總數
    total_to_move = sum(len(g.mails) - 1 for g in actionable_groups)
    if total_to_move == 0:
        logger.info("No mails to move for store '%s'.", store_display_name)
        result.groups_processed = len(groups)
        return result

    # 建立 Duplicates 根資料夾
    try:
        store_root_path = store_root_folder.FolderPath
        dup_root = store_root_folder.Folders.Add(dup_folder_name)
        logger.info("Created duplicates folder: %s", dup_folder_name)
    except Exception as exc:
        logger.error("Failed to create Duplicates folder: %s", exc)
        result.errors = 1
        return result

    moved_count = 0
    consecutive_rpc_errors = 0
    rpc_aborted = False

    for group in actionable_groups:
        if cancel_check and cancel_check():
            logger.info("Execution cancelled by user.")
            break
        if rpc_aborted:
            break

        keeper = select_keeper(group, strategy)
        to_move = [m for m in group.mails if m.entry_id != keeper.entry_id]

        for rec in to_move:
            if cancel_check and cancel_check():
                break
            if rpc_aborted:
                break

            if pause_check:
                pause_check()  # 阻塞直到恢復

            try:
                # 透過 EntryID 取得 COM 物件
                mail_item = namespace.GetItemFromID(rec.entry_id, store_id)

                # 建立鏡像子資料夾
                relative_path = _extract_relative_folder_path(
                    rec.folder_path, store_root_path
                )
                target_folder = _get_or_create_subfolder(dup_root, relative_path)

                # 執行 Move
                mail_item.Move(target_folder)

                move_result = MoveResult(
                    entry_id=rec.entry_id,
                    subject=rec.subject,
                    original_folder=rec.folder_path,
                    target_folder=target_folder.FolderPath,
                    success=True,
                )
                result.move_results.append(move_result)
                result.mails_moved += 1
                moved_count += 1
                consecutive_rpc_errors = 0  # 成功則重置

                if move_callback:
                    move_callback(rec, target_folder.FolderPath)

                subject_for_log = _sanitize_subject_for_log(rec.subject)
                logger.debug(
                    "Moved: '%s' from %s", subject_for_log, rec.folder_path,
                )

                # 節流：避免大量連續操作導致 Outlook COM 崩潰
                time.sleep(_MOVE_THROTTLE_SEC)

            except Exception as exc:
                move_result = MoveResult(
                    entry_id=rec.entry_id,
                    subject=rec.subject,
                    original_folder=rec.folder_path,
                    target_folder="",
                    success=False,
                    error=str(exc),
                )
                result.move_results.append(move_result)
                result.errors += 1

                # 偵測 RPC 錯誤（Outlook COM Session 斷線）
                is_rpc = _is_rpc_error(exc)
                if is_rpc:
                    consecutive_rpc_errors += 1
                    if consecutive_rpc_errors >= _MAX_CONSECUTIVE_RPC_ERRORS:
                        logger.error(
                            "Outlook COM 連線已中斷（連續 %d 次 RPC 錯誤），"
                            "中止此帳號的處理。已移動 %d 封。",
                            consecutive_rpc_errors, moved_count,
                        )
                        rpc_aborted = True
                        break
                else:
                    consecutive_rpc_errors = 0

                subject_for_log = _sanitize_subject_for_log(rec.subject)
                logger.warning(
                    "Failed to move mail '%s': %s", subject_for_log, exc,
                )

            if progress_callback:
                progress_callback(moved_count, total_to_move)

    result.groups_processed = len(groups)
    logger.info(
        "Store '%s': %d moved, %d errors, %d conflicts skipped.",
        store_display_name, result.mails_moved, result.errors, result.conflicts_skipped,
    )
    return result

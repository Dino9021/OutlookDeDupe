"""
report_writer.py
輸出 JSON 報告（必要）、CSV（可選）、Console log。
不執行任何 Outlook 操作。
"""

import csv
import json
import logging
import os
from datetime import datetime
from typing import Any, Dict, List, Optional

from core.action_executor import ExecutionResult
from core.duplicate_engine import DuplicateGroup, MailRecord

logger = logging.getLogger(__name__)


def _mail_to_dict(rec: MailRecord, action: str = "") -> Dict[str, Any]:
    """將 MailRecord 轉為可 JSON 序列化的 dict。"""
    return {
        "entry_id": rec.entry_id,
        "subject": rec.subject,
        "from_name": rec.sender_name,
        "from_email": rec.sender_email,
        "to_name": rec.to_recipients,
        "to_email": rec.to_emails,
        "cc_name": rec.cc_recipients,
        "cc_email": rec.cc_emails,
        "sent_on": rec.sent_on.isoformat() if rec.sent_on else None,
        "received_time": rec.received_time.isoformat() if rec.received_time else None,
        "folder": rec.folder_path,
        "attachment_count": rec.attachment_count,
        "message_id": rec.message_id,
        "mail_type": rec.mail_type.value,
        "size": rec.size,
        "action": action,
    }


def _group_to_dict(group: DuplicateGroup) -> Dict[str, Any]:
    """將 DuplicateGroup 轉為 dict。"""
    return {
        "dedup_key": group.dedup_key,
        "match_level": group.match_level.value,
        "is_conflict": group.is_conflict,
        "conflict_folders": group.conflict_folders,
        "mail_count": len(group.mails),
        "mails": [_mail_to_dict(m) for m in group.mails],
    }


def build_json_report(
    profile_name: str,
    strategy: str,
    tolerance_sec: int,
    execution_results: List[ExecutionResult],
    all_groups: Dict[str, List[DuplicateGroup]],
    session_id: str = "",
) -> Dict[str, Any]:
    """
    組建完整 JSON 報告結構。

    all_groups: {store_id: [DuplicateGroup, ...]}
    """
    run_id = session_id or datetime.now().strftime("%Y%m%d_%H%M%S")
    accounts = []

    for exec_result in execution_results:
        sid = exec_result.store_id
        groups = all_groups.get(sid, [])

        dup_groups = [_group_to_dict(g) for g in groups if not g.is_conflict]
        conflicts = [_group_to_dict(g) for g in groups if g.is_conflict]

        # 移動結果中的成功/失敗
        move_errors = [
            {
                "entry_id": mr.entry_id,
                "subject": mr.subject,
                "original_folder": mr.original_folder,
                "error": mr.error,
            }
            for mr in exec_result.move_results
            if not mr.success
        ]

        account_data = {
            "store_id": exec_result.store_id,
            "display_name": exec_result.store_display_name,
            "duplicates_folder": exec_result.duplicates_folder_name,
            "duplicate_groups": dup_groups,
            "conflicts": conflicts,
            "errors": move_errors,
            "summary": {
                "groups_found": exec_result.groups_processed,
                "mails_moved": exec_result.mails_moved,
                "conflicts": exec_result.conflicts_skipped,
                "errors": exec_result.errors,
            },
        }
        accounts.append(account_data)

    return {
        "run_id": run_id,
        "profile": profile_name,
        "strategy": strategy,
        "time_tolerance_sec": tolerance_sec,
        "accounts": accounts,
    }


def write_json_report(
    report: Dict[str, Any],
    output_dir: str = ".",
) -> str:
    """將報告寫入 JSON 檔案，回傳檔案路徑。"""
    os.makedirs(output_dir, exist_ok=True)
    filename = f"{report['run_id']}_dedupe_report.json"
    filepath = os.path.join(output_dir, filename)

    with open(filepath, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)

    logger.info("JSON report written to: %s", filepath)
    return filepath


def write_csv_report(
    report: Dict[str, Any],
    output_dir: str = ".",
) -> Optional[str]:
    """將報告摘要寫入 CSV 檔案，回傳檔案路徑。"""
    os.makedirs(output_dir, exist_ok=True)
    filename = f"{report['run_id']}_dedupe_report.csv"
    filepath = os.path.join(output_dir, filename)

    rows: list[dict[str, Any]] = []
    for account in report.get("accounts", []):
        store_name = account["display_name"]
        for group in account.get("duplicate_groups", []):
            for mail in group.get("mails", []):
                rows.append({
                    "account": store_name,
                    "dedup_key": group["dedup_key"][:16],
                    "match_level": group["match_level"],
                    "is_conflict": group["is_conflict"],
                    "subject": mail["subject"],
                    "from_name": mail["from_name"],
                    "from_email": mail["from_email"],
                    "to_name": mail["to_name"],
                    "to_email": mail["to_email"],
                    "sent_on": mail["sent_on"],
                    "received_time": mail["received_time"],
                    "folder": mail["folder"],
                    "action": mail.get("action", ""),
                })
        # 衝突群組也加入
        for group in account.get("conflicts", []):
            for mail in group.get("mails", []):
                rows.append({
                    "account": store_name,
                    "dedup_key": group["dedup_key"][:16],
                    "match_level": group["match_level"],
                    "is_conflict": True,
                    "subject": mail["subject"],
                    "from_name": mail["from_name"],
                    "from_email": mail["from_email"],
                    "to_name": mail["to_name"],
                    "to_email": mail["to_email"],
                    "sent_on": mail["sent_on"],
                    "received_time": mail["received_time"],
                    "folder": mail["folder"],
                    "action": "conflict — no action",
                })

    if not rows:
        logger.info("No data for CSV report.")
        return None

    fieldnames = [
        "account", "dedup_key", "match_level", "is_conflict",
        "subject", "from_name", "from_email", "to_name", "to_email",
        "sent_on", "received_time", "folder", "action",
    ]
    with open(filepath, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)

    logger.info("CSV report written to: %s", filepath)
    return filepath


def format_dry_run_preview(
    all_groups: Dict[str, List[DuplicateGroup]], max_items: int = 100
) -> str:
    """
    產生 Dry Run 模式的文字預覽（最多 max_items 筆）。
    """
    lines: list[str] = []
    count = 0
    for store_id, groups in all_groups.items():
        for group in groups:
            if count >= max_items:
                lines.append(f"\n... (已達 {max_items} 筆上限，完整結果請參閱 JSON 報告)")
                return "\n".join(lines)

            tag = "[CONFLICT]" if group.is_conflict else "[DUPLICATE]"
            lines.append(
                f"\n{tag} Group: {group.dedup_key[:12]}... "
                f"(Level: {group.match_level.value}, {len(group.mails)} mails)"
            )
            for mail in group.mails:
                if count >= max_items:
                    break
                dt = mail.sent_on or mail.received_time
                dt_str = dt.strftime("%Y-%m-%d %H:%M") if dt else "N/A"
                lines.append(
                    f"  {dt_str} | {mail.sender_name} <{mail.sender_email}> "
                    f"→ {mail.to_recipients} <{mail.to_emails}> | {mail.subject[:60]}"
                )
                count += 1

    if not lines:
        return "未發現重複郵件。"
    return "\n".join(lines)

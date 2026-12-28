"""
duplicate_engine.py
重複信件判斷核心引擎。
負責：信件類型分類、DedupKey 生成、時間差容忍、分群比對、跨資料夾衝突偵測。
"""

import hashlib
import logging
from dataclasses import dataclass, field
from datetime import datetime
from enum import Enum
from typing import Any, Dict, List, Optional

logger = logging.getLogger(__name__)

# Outlook OlObjectClass: olMail = 43
OL_MAIL_CLASS = 43
# Outlook OlDefaultFolders: olFolderSentMail = 5
OL_FOLDER_SENT_MAIL = 5


class MailType(Enum):
    RECEIVED = "received"
    SENT = "sent"


class MatchLevel(Enum):
    MESSAGE_ID = "message_id"
    FIELD_COMBO = "field_combo"
    CONTENT_HASH = "content_hash"


@dataclass
class MailRecord:
    """從 COM MailItem 擷取的純資料記錄，脫離 COM 參照。"""
    entry_id: str
    subject: str
    sender_name: str
    sender_email: str
    sent_on: Optional[datetime]
    received_time: Optional[datetime]
    to_recipients: str       # 收件者顯示名稱 (;分隔)
    to_emails: str           # 收件者 email (;分隔)
    cc_recipients: str       # 副本顯示名稱 (;分隔)
    cc_emails: str           # 副本 email (;分隔)
    message_id: str
    attachment_count: int
    folder_path: str
    folder_entry_id: str
    store_id: str
    mail_type: MailType
    body_hash: str = ""
    attachment_hash: str = ""
    size: int = 0


@dataclass
class DuplicateGroup:
    """一組被判定為重複的郵件。"""
    dedup_key: str
    match_level: MatchLevel
    mails: List[MailRecord] = field(default_factory=list)
    is_conflict: bool = False  # 跨資料夾衝突
    conflict_folders: List[str] = field(default_factory=list)


def _safe_dt(val: Any) -> Optional[datetime]:
    """安全地將 COM 日期轉為 Python datetime。"""
    if val is None:
        return None
    try:
        if isinstance(val, datetime):
            return val
        # pywintypes.datetime → Python datetime
        return datetime(val.year, val.month, val.day,
                        val.hour, val.minute, val.second)
    except Exception:
        return None


def _safe_str(val: Any, default: str = "") -> str:
    """安全地將 COM 屬性轉為字串。"""
    if val is None:
        return default
    try:
        return str(val)
    except Exception:
        return default


def _normalize_subject(subject: str) -> str:
    """移除常見前綴（RE: FW: 等）並正規化空白。"""
    s = subject.strip()
    for prefix in ("RE:", "Re:", "re:", "FW:", "Fw:", "fw:", "FWD:", "Fwd:", "fwd:"):
        while s.upper().startswith(prefix.upper()):
            s = s[len(prefix):].strip()
    return " ".join(s.split())


def _get_message_id(mail_item: Any) -> str:
    """嘗試透過 PropertyAccessor 取得 Message-ID。"""
    try:
        pr_internet_message_id = "http://schemas.microsoft.com/mapi/proptag/0x1035001F"
        msg_id = mail_item.PropertyAccessor.GetProperty(pr_internet_message_id)
        if msg_id:
            return str(msg_id).strip()
    except Exception:
        pass
    return ""


def _recipients_str(mail_item: Any, field_name: str) -> str:
    """安全取得收件人/副本顯示名稱字串。"""
    try:
        val = getattr(mail_item, field_name, "")
        return _safe_str(val)
    except Exception:
        return ""


def _recipients_emails(mail_item: Any, recipient_type: int) -> str:
    """
    從 Recipients 集合取得指定類型的 email 地址（;分隔）。
    recipient_type: 1=To, 2=CC, 3=BCC
    """
    try:
        recipients = mail_item.Recipients
        emails = []
        for i in range(1, recipients.Count + 1):
            r = recipients.Item(i)
            if r.Type == recipient_type:
                # 優先取 SMTP 地址
                addr = ""
                try:
                    addr = r.PropertyAccessor.GetProperty(
                        "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"
                    )
                except Exception:
                    addr = _safe_str(getattr(r, "Address", ""))
                if addr:
                    emails.append(addr)
        return ";".join(emails)
    except Exception:
        return ""


def _detect_mail_type(mail_item: Any, folder: Any) -> MailType:
    """判斷郵件是收件還是寄件備份。"""
    try:
        # 檢查資料夾的預設項目類型
        folder_type = folder.DefaultItemType  # noqa: F841
        # 常見寄件匣名稱
        name = folder.Name.lower()
        if name in ("sent items", "已傳送的郵件", "sent", "寄件備份",
                     "sent mail", "已發送邮件"):
            return MailType.SENT
    except Exception:
        pass
    return MailType.RECEIVED


def truncate_to_tolerance(dt: Optional[datetime], tolerance_sec: int) -> Optional[str]:
    """
    將時間截斷至 tolerance 的整數倍區間，回傳字串。
    tolerance=0 → 精確比對（ISO 格式）
    """
    if dt is None:
        return None
    if tolerance_sec <= 0:
        return dt.isoformat()
    epoch = dt.timestamp()
    truncated = int(epoch // tolerance_sec) * tolerance_sec
    return datetime.fromtimestamp(truncated).isoformat()


def _compute_body_hash(mail_item: Any) -> str:
    """計算郵件 Body 的 SHA-256。"""
    try:
        body = _safe_str(mail_item.Body)
        return hashlib.sha256(body.encode("utf-8", errors="replace")).hexdigest()
    except Exception:
        return ""


def _compute_attachment_hash(mail_item: Any) -> str:
    """計算附件的組合 SHA-256（名稱+大小）。"""
    try:
        parts: list[str] = []
        for i in range(1, mail_item.Attachments.Count + 1):
            att = mail_item.Attachments.Item(i)
            parts.append(f"{att.FileName}:{att.Size}")
        combined = "|".join(sorted(parts))
        return hashlib.sha256(combined.encode("utf-8")).hexdigest()
    except Exception:
        return ""


def extract_mail_record(
    mail_item: Any, folder: Any, store_id: str, compute_content_hash: bool = False
) -> Optional[MailRecord]:
    """
    從 COM MailItem 擷取所有需要的屬性，產生 MailRecord。
    compute_content_hash=True 時會額外計算 Body/附件 hash（較慢）。
    """
    try:
        if mail_item.Class != OL_MAIL_CLASS:
            return None
    except Exception:
        return None

    try:
        mail_type = _detect_mail_type(mail_item, folder)
        msg_id = _get_message_id(mail_item)

        record = MailRecord(
            entry_id=_safe_str(mail_item.EntryID),
            subject=_safe_str(mail_item.Subject),
            sender_name=_safe_str(getattr(mail_item, "SenderName", "")),
            sender_email=_safe_str(getattr(mail_item, "SenderEmailAddress", "")),
            sent_on=_safe_dt(getattr(mail_item, "SentOn", None)),
            received_time=_safe_dt(getattr(mail_item, "ReceivedTime", None)),
            to_recipients=_recipients_str(mail_item, "To"),
            to_emails=_recipients_emails(mail_item, 1),
            cc_recipients=_recipients_str(mail_item, "CC"),
            cc_emails=_recipients_emails(mail_item, 2),
            message_id=msg_id,
            attachment_count=getattr(mail_item, "Attachments", None)
            and mail_item.Attachments.Count or 0,
            folder_path=_safe_str(folder.FolderPath),
            folder_entry_id=_safe_str(folder.EntryID),
            store_id=store_id,
            mail_type=mail_type,
            size=getattr(mail_item, "Size", 0) or 0,
        )

        if compute_content_hash:
            record.body_hash = _compute_body_hash(mail_item)
            record.attachment_hash = _compute_attachment_hash(mail_item)

        return record
    except Exception as exc:
        # 安全地收集郵件資訊用於詳細錯誤日誌
        try:
            folder_path = _safe_str(getattr(folder, "FolderPath", ""))
        except Exception:
            folder_path = "?"
        try:
            received_time = _safe_str(getattr(mail_item, "ReceivedTime", ""))
        except Exception:
            received_time = "?"
        try:
            sender_name = _safe_str(getattr(mail_item, "SenderName", ""))
        except Exception:
            sender_name = "?"
        try:
            sender_email = _safe_str(getattr(mail_item, "SenderEmailAddress", ""))
        except Exception:
            sender_email = "?"
        try:
            to_recipients = _safe_str(getattr(mail_item, "To", ""))
        except Exception:
            to_recipients = "?"
        try:
            subject = _safe_str(getattr(mail_item, "Subject", ""))
        except Exception:
            subject = "?"

        logger.warning(
            "Error extracting mail record: %s | "
            "信件匣: %s | 收件日期: %s | 發信人: %s <%s> | 收信人: %s | 主旨: %s",
            exc,
            folder_path,
            received_time,
            sender_name,
            sender_email,
            to_recipients,
            subject,
        )
        return None


def _generate_dedup_key_received(record: MailRecord, tolerance_sec: int) -> str:
    """為收件郵件產生 DedupKey。"""
    # Level 1: Message-ID
    if record.message_id:
        raw = f"msgid:{record.message_id}"
        return hashlib.sha256(raw.encode("utf-8")).hexdigest()

    # Level 2: 欄位組合
    parts = [
        _normalize_subject(record.subject),
        record.sender_email.lower(),
        ",".join(sorted((record.to_emails or record.to_recipients).lower().split(";"))),
        ",".join(sorted((record.cc_emails or record.cc_recipients).lower().split(";"))),
        str(record.attachment_count),
        truncate_to_tolerance(record.sent_on, tolerance_sec) or "",
        truncate_to_tolerance(record.received_time, tolerance_sec) or "",
    ]
    raw = "|".join(parts)
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()


def _generate_dedup_key_sent(record: MailRecord, tolerance_sec: int) -> str:
    """為寄件備份產生 DedupKey（容忍缺少 Message-ID 與 ReceivedTime）。"""
    parts = [
        _normalize_subject(record.subject),
        ",".join(sorted((record.to_emails or record.to_recipients).lower().split(";"))),
        ",".join(sorted((record.cc_emails or record.cc_recipients).lower().split(";"))),
        str(record.attachment_count),
        truncate_to_tolerance(record.sent_on, tolerance_sec) or "",
    ]
    raw = "|".join(parts)
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()


def generate_dedup_key(record: MailRecord, tolerance_sec: int) -> str:
    """根據 MailType 選擇對應的 Key 生成策略。"""
    if record.mail_type == MailType.SENT:
        return _generate_dedup_key_sent(record, tolerance_sec)
    return _generate_dedup_key_received(record, tolerance_sec)


def find_duplicates(
    records: List[MailRecord], tolerance_sec: int
) -> List[DuplicateGroup]:
    """
    對一組 MailRecord 進行分群，找出重複群組。
    回傳所有重複群組（含跨資料夾衝突標記）。
    """
    # 按 DedupKey 分群
    groups: Dict[str, List[MailRecord]] = {}
    for rec in records:
        key = generate_dedup_key(rec, tolerance_sec)
        groups.setdefault(key, []).append(rec)

    result: List[DuplicateGroup] = []
    for key, mails in groups.items():
        if len(mails) < 2:
            continue

        # 判斷 match_level
        if mails[0].message_id:
            level = MatchLevel.MESSAGE_ID
        else:
            level = MatchLevel.FIELD_COMBO

        # 偵測跨資料夾衝突
        unique_folders = set(m.folder_entry_id for m in mails)
        is_conflict = len(unique_folders) > 1

        group = DuplicateGroup(
            dedup_key=key,
            match_level=level,
            mails=mails,
            is_conflict=is_conflict,
            conflict_folders=list(set(m.folder_path for m in mails))
            if is_conflict else [],
        )
        result.append(group)

    logger.info(
        "Found %d duplicate groups (%d conflicts) from %d records.",
        len(result),
        sum(1 for g in result if g.is_conflict),
        len(records),
    )
    return result


def refine_with_content_hash(
    group: DuplicateGroup,
    namespace: Any,
    store_id: str,
) -> List[DuplicateGroup]:
    """
    對 FIELD_COMBO 等級的群組，進一步用 Body/附件 Hash 細分。
    需要重新透過 EntryID 取得 COM 物件計算 hash。
    回傳可能拆分後的子群組清單。
    """
    if group.match_level == MatchLevel.MESSAGE_ID:
        # Message-ID 完全一致，不需要進一步確認
        return [group]

    # 為每封郵件計算 content hash
    hash_groups: Dict[str, List[MailRecord]] = {}
    for rec in group.mails:
        try:
            mail_item = namespace.GetItemFromID(rec.entry_id, store_id)
            rec.body_hash = _compute_body_hash(mail_item)
            rec.attachment_hash = _compute_attachment_hash(mail_item)
        except Exception as exc:
            logger.warning("Cannot retrieve mail %s for hash: %s", rec.entry_id, exc)
            rec.body_hash = "error"
            rec.attachment_hash = "error"

        content_key = f"{rec.body_hash}|{rec.attachment_hash}"
        hash_groups.setdefault(content_key, []).append(rec)

    result: List[DuplicateGroup] = []
    for sub_mails in hash_groups.values():
        if len(sub_mails) < 2:
            continue
        unique_folders = set(m.folder_entry_id for m in sub_mails)
        is_conflict = len(unique_folders) > 1
        sub_group = DuplicateGroup(
            dedup_key=group.dedup_key,
            match_level=MatchLevel.CONTENT_HASH,
            mails=sub_mails,
            is_conflict=is_conflict,
            conflict_folders=list(set(m.folder_path for m in sub_mails))
            if is_conflict else [],
        )
        result.append(sub_group)

    return result

"""
folder_walker.py
遍歷 Outlook MAPI Namespace 中的所有 Store/Folder 結構，
自動跳過名稱以 "Duplicates" 開頭的資料夾（Idempotent 保證）。
回傳可供 GUI TreeView 渲染的樹狀資料結構。
"""

import logging
from dataclasses import dataclass, field
from typing import Any, List

logger = logging.getLogger(__name__)

DUPLICATES_PREFIX = "Duplicates"

# Outlook OlItemType values for folder filtering
OL_MAIL_ITEM = 0        # olMailItem — 信件資料夾
# OL_APPOINTMENT_ITEM = 1  # Calendar
# OL_CONTACT_ITEM = 2      # Contacts
# OL_TASK_ITEM = 3          # Tasks
# OL_JOURNAL_ITEM = 4       # Journal
# OL_NOTE_ITEM = 5          # Notes
# OL_POST_ITEM = 6          # Post

# 排除的 DefaultItemType（非信件資料夾）
_NON_MAIL_TYPES = {1, 2, 3, 4, 5, 6}


@dataclass
class FolderNode:
    """代表一個 Outlook 資料夾節點。"""
    display_name: str
    folder_path: str
    entry_id: str
    store_id: str
    item_count: int = 0
    children: List["FolderNode"] = field(default_factory=list)


@dataclass
class StoreNode:
    """代表一個 Outlook Store（帳號）節點。"""
    display_name: str
    store_id: str
    root_folder_entry_id: str
    children: List[FolderNode] = field(default_factory=list)


def walk_stores(namespace: Any) -> List[StoreNode]:
    """
    遍歷 Namespace.Stores，為每個 Store 建立 StoreNode 與其下的 FolderNode 樹。
    自動跳過名稱以 "Duplicates" 開頭的資料夾。
    """
    stores: List[StoreNode] = []

    # 先收集所有 Store，避免遍歷中途 COM 集合失效
    raw_stores: List[Any] = []
    try:
        store_count = namespace.Stores.Count
        logger.info("Namespace.Stores.Count = %d", store_count)
        for i in range(1, store_count + 1):
            try:
                raw_stores.append(namespace.Stores.Item(i))
            except Exception as exc:
                logger.warning("Cannot access store index %d: %s", i, exc)
    except Exception as exc:
        logger.error("Failed to access Namespace.Stores: %s", exc)
        return stores

    for store in raw_stores:
        store_id = ""
        display_name = ""
        try:
            store_id = store.StoreID
            display_name = store.DisplayName
            logger.info("Processing store: '%s'", display_name)

            root_folder = store.GetRootFolder()

            store_node = StoreNode(
                display_name=display_name,
                store_id=store_id,
                root_folder_entry_id=root_folder.EntryID,
            )
            store_node.children = _walk_folder(root_folder, store_id)
            stores.append(store_node)
            logger.info(
                "Store '%s': %d top-level folders loaded.",
                display_name, len(store_node.children),
            )
        except Exception as exc:
            logger.warning(
                "Error processing store '%s' (id=%s): %s",
                display_name, store_id[:20] if store_id else "?", exc,
            )
            continue

    return stores


def _walk_folder(folder: Any, store_id: str, depth: int = 0) -> List[FolderNode]:
    """
    遞迴遍歷子資料夾，跳過 Duplicates* 資料夾。
    不在遍歷階段存取 Items.Count（避免觸發大資料夾的同步載入導致阻塞/失敗）。
    """
    if depth > 50:
        logger.warning("Max folder depth reached, stopping recursion.")
        return []

    nodes: List[FolderNode] = []

    # 先收集所有子資料夾參照，避免邊遍歷邊存取 COM 集合的問題
    sub_folders: List[Any] = []
    try:
        sub_count = folder.Folders.Count
        for i in range(1, sub_count + 1):
            try:
                sub_folders.append(folder.Folders.Item(i))
            except Exception as exc:
                logger.debug("Cannot access subfolder index %d: %s", i, exc)
    except Exception:
        return nodes

    for sub in sub_folders:
        try:
            name = sub.Name

            # Idempotent 關鍵：跳過所有以 Duplicates 開頭的資料夾
            if name.startswith(DUPLICATES_PREFIX):
                logger.debug("Skipping folder: %s", name)
                continue

            # 跳過非信件資料夾（Calendar, Contacts, Tasks, Journal, Notes 等）
            try:
                default_type = sub.DefaultItemType
                if default_type in _NON_MAIL_TYPES:
                    logger.debug("Skipping non-mail folder: %s (type=%d)", name, default_type)
                    continue
            except Exception:
                pass

            # 跳過 Outlook 隱藏資料夾（如 Conversation Action Settings, Quick Step Settings）
            try:
                is_hidden = sub.PropertyAccessor.GetProperty(
                    "http://schemas.microsoft.com/mapi/proptag/0x10F4000B"
                )
                if is_hidden:
                    logger.debug("Skipping hidden folder: %s", name)
                    continue
            except Exception:
                pass

            # 遍歷階段不查詢 Items.Count，一律設為 -1（未查詢）
            node = FolderNode(
                display_name=name,
                folder_path=sub.FolderPath,
                entry_id=sub.EntryID,
                store_id=store_id,
                item_count=-1,
            )
            node.children = _walk_folder(sub, store_id, depth + 1)
            nodes.append(node)
        except Exception as exc:
            logger.warning("Error walking subfolder '%s': %s", getattr(sub, 'Name', '?'), exc)
            continue

    # 每一層都依名稱排序
    nodes.sort(key=lambda n: n.display_name.lower())
    return nodes


def count_all_items(nodes: List[FolderNode]) -> int:
    """遞迴計算所有 FolderNode 的 item_count 總和。"""
    total = 0
    for node in nodes:
        total += node.item_count
        total += count_all_items(node.children)
    return total


def count_sub_folders(nodes: List[FolderNode]) -> int:
    """遞迴計算所有子資料夾的總數（不含傳入的 nodes 本身）。"""
    total = 0
    for node in nodes:
        total += len(node.children)
        total += count_sub_folders(node.children)
    return total


def collect_checked_folders(
    nodes: List[FolderNode], checked_entry_ids: set[str]
) -> List[FolderNode]:
    """
    從樹狀結構中收集所有 entry_id 在 checked_entry_ids 中的葉/節點，
    回傳扁平清單。
    """
    result: List[FolderNode] = []
    for node in nodes:
        if node.entry_id in checked_entry_ids:
            result.append(node)
        result.extend(collect_checked_folders(node.children, checked_entry_ids))
    return result

"""
folder_tree_model.py
帳號/資料夾 TreeView 模型，支援三態 Checkbox 勾選。
- 勾選帳號 → 全選子資料夾
- 取消子資料夾 → 父節點自動 PartiallyChecked
- 全選/取消全選按鈕
"""

from typing import List, Set

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QStandardItem, QStandardItemModel
from PySide6.QtWidgets import (
    QAbstractItemView,
    QTreeView,
    QVBoxLayout,
    QWidget,
)

from core.folder_walker import FolderNode, StoreNode

# Custom data roles
ROLE_ENTRY_ID = Qt.ItemDataRole.UserRole + 1
ROLE_STORE_ID = Qt.ItemDataRole.UserRole + 2
ROLE_FOLDER_PATH = Qt.ItemDataRole.UserRole + 3
ROLE_NODE_TYPE = Qt.ItemDataRole.UserRole + 4  # "store" or "folder"
ROLE_FOLDER_NAME = Qt.ItemDataRole.UserRole + 5  # 原始資料夾名稱（不含計數）


class FolderTreeModel(QStandardItemModel):
    """包含三態 checkbox 邏輯的 TreeView Model。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._updating = False  # 防遞迴更新

    def load_stores(self, stores: List[StoreNode]) -> None:
        """從 StoreNode 清單建立樹。"""
        self.clear()
        self.setHorizontalHeaderLabels(["帳號 / 資料夾"])
        for store in stores:
            store_item = QStandardItem(store.display_name)
            store_item.setCheckable(True)
            store_item.setCheckState(Qt.CheckState.Unchecked)
            store_item.setData("store", ROLE_NODE_TYPE)
            store_item.setData(store.store_id, ROLE_STORE_ID)
            store_item.setData(store.root_folder_entry_id, ROLE_ENTRY_ID)
            self._add_folder_children(store_item, store.children, store.store_id)
            self.appendRow(store_item)

    def _add_folder_children(
        self, parent_item: QStandardItem, folders: List[FolderNode], store_id: str
    ) -> None:
        for folder in folders:
            label = f"{folder.display_name} (--)"
            item = QStandardItem(label)
            item.setCheckable(True)
            item.setCheckState(Qt.CheckState.Unchecked)
            item.setData("folder", ROLE_NODE_TYPE)
            item.setData(folder.entry_id, ROLE_ENTRY_ID)
            item.setData(store_id, ROLE_STORE_ID)
            item.setData(folder.folder_path, ROLE_FOLDER_PATH)
            item.setData(folder.display_name, ROLE_FOLDER_NAME)
            self._add_folder_children(item, folder.children, store_id)
            parent_item.appendRow(item)

    def handle_item_changed(self, item: QStandardItem) -> None:
        """處理 checkbox 變更的三態邏輯。"""
        if self._updating:
            return
        self._updating = True
        try:
            state = item.checkState()
            # 如果勾選或取消，向下遞迴設定所有子項
            if state != Qt.CheckState.PartiallyChecked:
                self._set_children_check_state(item, state)
            # 向上更新父項狀態
            self._update_parent_check_state(item)
        finally:
            self._updating = False

    def _set_children_check_state(
        self, parent: QStandardItem, state: Qt.CheckState
    ) -> None:
        for row in range(parent.rowCount()):
            child = parent.child(row)
            if child is not None:
                child.setCheckState(state)
                self._set_children_check_state(child, state)

    def _update_parent_check_state(self, item: QStandardItem) -> None:
        parent = item.parent()
        if parent is None:
            return

        checked_count = 0
        partial_count = 0
        total = parent.rowCount()

        for row in range(total):
            child = parent.child(row)
            if child is None:
                continue
            cs = child.checkState()
            if cs == Qt.CheckState.Checked:
                checked_count += 1
            elif cs == Qt.CheckState.PartiallyChecked:
                partial_count += 1

        if checked_count == total:
            parent.setCheckState(Qt.CheckState.Checked)
        elif checked_count == 0 and partial_count == 0:
            parent.setCheckState(Qt.CheckState.Unchecked)
        else:
            parent.setCheckState(Qt.CheckState.PartiallyChecked)

        # 繼續向上
        self._update_parent_check_state(parent)

    def set_all_check_state(self, state: Qt.CheckState) -> None:
        """全選或取消全選。"""
        self._updating = True
        try:
            for row in range(self.rowCount()):
                item = self.item(row)
                if item is not None:
                    item.setCheckState(state)
                    self._set_children_check_state(item, state)
        finally:
            self._updating = False

    def get_checked_folders_by_store(self) -> dict[str, Set[str]]:
        """
        回傳 {store_id: set(entry_id, ...)} 只包含被勾選的資料夾節點。
        """
        result: dict[str, Set[str]] = {}
        for row in range(self.rowCount()):
            store_item = self.item(row)
            if store_item is None:
                continue
            store_id = store_item.data(ROLE_STORE_ID)
            checked = set()
            self._collect_checked(store_item, checked)
            if checked:
                result[store_id] = checked
        return result

    def _collect_checked(self, parent: QStandardItem, result: Set[str]) -> None:
        for row in range(parent.rowCount()):
            child = parent.child(row)
            if child is None:
                continue
            node_type = child.data(ROLE_NODE_TYPE)
            if node_type == "folder" and child.checkState() == Qt.CheckState.Checked:
                entry_id = child.data(ROLE_ENTRY_ID)
                if entry_id:
                    result.add(entry_id)
            # 也遞迴檢查子項（即使父項 PartiallyChecked，子項可能是 Checked）
            self._collect_checked(child, result)

    def update_folder_count(self, entry_id: str, count: int, interrupted: bool = False) -> None:
        """
        更新指定 entry_id 資料夾節點的郵件數量顯示。
        count: 郵件數量（0 表示查詢結果為 0 或中斷前得到的值）
        interrupted: 若 True 且 count>0，在數量後顯示紅色驚嘆號
                     若 True 且 count==0，還原為 (--)
        """
        item = self._find_item_by_entry_id(self.invisibleRootItem(), entry_id)
        if item is None:
            return
        folder_name = item.data(ROLE_FOLDER_NAME) or "?"
        if interrupted:
            if count == 0:
                label = f"{folder_name} (--)"
            else:
                label = f"{folder_name} ({count}!)"
        else:
            label = f"{folder_name} ({count})"
        self._updating = True
        item.setText(label)
        self._updating = False

    def _find_item_by_entry_id(self, parent: QStandardItem, entry_id: str) -> QStandardItem | None:
        """遞迴搜尋具有指定 entry_id 的 QStandardItem。"""
        for row in range(parent.rowCount()):
            child = parent.child(row)
            if child is None:
                continue
            if child.data(ROLE_ENTRY_ID) == entry_id:
                return child
            found = self._find_item_by_entry_id(child, entry_id)
            if found is not None:
                return found
        return None


class FolderTreeWidget(QWidget):
    """封裝 TreeView + 全選/取消全選按鈕的元件。"""

    selection_changed = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)

        self._model = FolderTreeModel()
        self._tree = QTreeView()
        self._tree.setModel(self._model)
        self._tree.setHeaderHidden(False)
        self._tree.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        layout.addWidget(self._tree)

        # 連線 Signal
        self._model.itemChanged.connect(self._on_item_changed)

    def load_stores(self, stores: List[StoreNode]) -> None:
        self._model.load_stores(stores)
        self._tree.expandAll()

    def _on_item_changed(self, item: QStandardItem) -> None:
        self._model.handle_item_changed(item)
        self.selection_changed.emit()

    def get_checked_folders_by_store(self) -> dict[str, Set[str]]:
        return self._model.get_checked_folders_by_store()

    def set_enabled(self, enabled: bool) -> None:
        self._tree.setEnabled(enabled)

    def update_folder_count(self, entry_id: str, count: int, interrupted: bool = False) -> None:
        """代理到 model 的 update_folder_count。"""
        self._model.update_folder_count(entry_id, count, interrupted)

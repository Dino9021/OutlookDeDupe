"""
conflict_report_dialog.py
第一層 Modal Dialog：讓使用者選擇一個 dedupe_report JSON 檔案。
"""

import os

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QDialog,
    QDialogButtonBox,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QVBoxLayout,
)

REPORT_DIR = "reports"


class ConflictReportDialog(QDialog):
    """列出所有 dedupe_report JSON 檔案，讓使用者選擇一個。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("選擇要處理的 Dedupe Report")
        self.setMinimumSize(480, 320)
        self.setModal(True)

        self._selected_path: str = ""

        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("請選擇要處理衝突的 dedupe_report："))

        self._list = QListWidget()
        self._list.setAlternatingRowColors(True)
        self._list.itemDoubleClicked.connect(self.accept)
        layout.addWidget(self._list)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok
            | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

        self._load_reports()

    def _load_reports(self) -> None:
        if not os.path.isdir(REPORT_DIR):
            return
        files = sorted(
            [f for f in os.listdir(REPORT_DIR) if f.endswith("_dedupe_report.json") or f.startswith("dedupe_report_")],
            reverse=True,
        )
        for fname in files:
            fpath = os.path.join(REPORT_DIR, fname)
            size_kb = os.path.getsize(fpath) / 1024
            item = QListWidgetItem(f"{fname}  ({size_kb:.0f} KB)")
            item.setData(Qt.ItemDataRole.UserRole, fpath)
            self._list.addItem(item)

        if self._list.count() > 0:
            self._list.setCurrentRow(0)

    def accept(self) -> None:
        item = self._list.currentItem()
        if item:
            self._selected_path = item.data(Qt.ItemDataRole.UserRole)
        super().accept()

    def selected_report_path(self) -> str:
        return self._selected_path

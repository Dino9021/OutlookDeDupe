"""
progress_panel.py
日誌顯示面板，同時寫入 log 檔案到 reports 目錄。
"""

import logging
import os
from datetime import datetime

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QGroupBox,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

logger = logging.getLogger(__name__)

REPORT_DIR = "reports"


class ProgressPanel(QWidget):
    """日誌面板 — 黑底白字，同時寫入 log 檔。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)

        log_group = QGroupBox("日誌")
        log_layout = QVBoxLayout(log_group)
        log_layout.setContentsMargins(4, 2, 4, 2)

        self._log_text = QTextEdit()
        self._log_text.setReadOnly(True)
        self._log_text.setMinimumHeight(90)
        self._log_text.setStyleSheet(
            "QTextEdit {"
            "  font-family: Consolas, 'Courier New', monospace;"
            "  font-size: 9pt;"
            "  background-color: #1e1e1e;"
            "  color: #d4d4d4;"
            "}"
        )
        self._log_text.setTextInteractionFlags(
            Qt.TextInteractionFlag.TextSelectableByMouse
            | Qt.TextInteractionFlag.TextSelectableByKeyboard
        )
        log_layout.addWidget(self._log_text)
        layout.addWidget(log_group)

        # 初始化 log 檔案
        self._log_file = None
        self._init_log_file()

    def _init_log_file(self) -> None:
        """初始化預設 session log（程式啟動時）。"""
        self._start_session_log(datetime.now().strftime("%Y%m%d_%H%M%S"))

    def start_scan_session(self, session_id: str) -> None:
        """掃描開始時，關閉舊 log 並建立以 session_id 命名的 log。"""
        self.close_log_file()
        self._start_session_log(session_id)

    def _start_session_log(self, session_id: str) -> None:
        try:
            os.makedirs(REPORT_DIR, exist_ok=True)
            path = os.path.join(REPORT_DIR, f"{session_id}_session.log")
            self._log_file = open(path, "a", encoding="utf-8")
            logger.info("Session log file: %s", path)
        except Exception as exc:
            logger.warning("Failed to create session log file: %s", exc)

    def append_log(self, message: str) -> None:
        """追加一行日誌到面板與 log 檔。"""
        now = datetime.now()
        ts = now.strftime("%Y-%m-%d %H:%M:%S")
        ms = now.microsecond // 1000
        line = f"[{ts},{ms:03d}] {message}"
        self._log_text.append(line)
        scrollbar = self._log_text.verticalScrollBar()
        scrollbar.setValue(scrollbar.maximum())

        if self._log_file:
            try:
                self._log_file.write(line + "\n")
                self._log_file.flush()
            except Exception:
                pass

    def close_log_file(self) -> None:
        if self._log_file:
            try:
                self._log_file.close()
            except Exception:
                pass
            self._log_file = None

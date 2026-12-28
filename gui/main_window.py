"""
main_window.py
主視窗：整合所有 GUI 元件，管理掃描生命週期。
程式啟動後先列舉 Profile，使用者按下「載入 Profile」後才載入帳號。
"""

import json
import logging
import os
import sys
from typing import Any, Dict, List

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QApplication,
    QHBoxLayout,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from core.action_executor import ExecutionResult, Strategy
from core.folder_walker import StoreNode
from core.outlook_profile import enumerate_profiles, get_default_profile
from core.report_writer import (
    build_json_report,
    format_dry_run_preview,
    write_csv_report,
    write_json_report,
)
from gui.count_worker import CountWorker
from gui.folder_tree_model import FolderTreeWidget
from gui.options_panel import OptionsPanel
from gui.profile_loader import ProfileLoaderThread
from gui.profile_selector import ProfileSelector
from gui.progress_panel import ProgressPanel
from gui.markdown_viewer import MarkdownViewerDialog
from gui.worker_thread import ScanWorker

logger = logging.getLogger(__name__)

CONFIG_FILE = "config.json"
REPORT_DIR = "reports"

# ──────────────────────── 配色主題 ────────────────────────
STYLE_SHEET = """
QMainWindow {
    background-color: #f0f4f8;
}
QGroupBox {
    font-weight: bold;
    border: 1px solid #b0c4de;
    border-radius: 6px;
    margin-top: 4px;
    padding-top: 12px;
    background-color: #ffffff;
}
QGroupBox::title {
    subcontrol-origin: margin;
    left: 10px;
    padding: 0 6px;
    color: #2c5282;
}
QPushButton {
    background-color: #4299e1;
    color: white;
    border: none;
    border-radius: 4px;
    padding: 6px 16px;
    font-weight: bold;
    min-height: 20px;
}
QPushButton:hover {
    background-color: #3182ce;
}
QPushButton:pressed {
    background-color: #2b6cb0;
}
QPushButton:disabled {
    background-color: rgba(160, 174, 192, 0.4);
    color: rgba(226, 232, 240, 0.6);
}
QPushButton#btn_start {
    background-color: #48bb78;
}
QPushButton#btn_start:hover {
    background-color: #38a169;
}
QPushButton#btn_cancel {
    background-color: #fc8181;
}
QPushButton#btn_cancel:hover {
    background-color: #f56565;
}
QPushButton#btn_pause {
    background-color: #ed8936;
}
QPushButton#btn_pause:hover {
    background-color: #dd6b20;
}
QTreeView {
    background-color: #ffffff;
    alternate-background-color: #f7fafc;
    border: 1px solid #cbd5e0;
    border-radius: 4px;
}
QTreeView::item:selected {
    background-color: #bee3f8;
    color: #2d3748;
}
QComboBox {
    border: 1px solid #cbd5e0;
    border-radius: 4px;
    padding: 4px 8px;
    background-color: white;
    color: #2d3748;
}
QComboBox QAbstractItemView {
    background-color: white;
    color: #2d3748;
    selection-background-color: #bee3f8;
    selection-color: #2d3748;
}
QRadioButton {
    spacing: 6px;
}
QSpinBox {
    border: 1px solid #cbd5e0;
    border-radius: 4px;
    padding: 2px 6px;
    background-color: white;
}
QLabel#title_label {
    font-size: 14pt;
    font-weight: bold;
    color: #2c5282;
}
"""


class MainWindow(QMainWindow):
    """Outlook DeDupe Tool 主視窗。"""

    def __init__(self) -> None:
        super().__init__()
        from main import APP_VERSION
        self.setWindowTitle(f"Outlook Mail Deduplicator v{APP_VERSION}")
        self.setMinimumSize(680, 520)

        # 設定視窗圖示
        from PySide6.QtGui import QIcon
        icon_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), "img", "icon_256.png")
        if os.path.exists(icon_path):
            self.setWindowIcon(QIcon(icon_path))

        self._worker: ScanWorker | None = None
        self._loader: ProfileLoaderThread | None = None
        self._count_worker: CountWorker | None = None
        self._stores: List[StoreNode] = []
        self._current_profile: str | None = None

        self._apply_theme()
        self._init_ui()
        self._load_config()
        self._enumerate_profiles()

    def _apply_theme(self) -> None:
        self.setStyleSheet(STYLE_SHEET)

    # ──────────────────────── UI 初始化 ────────────────────────

    def _init_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        main_layout = QVBoxLayout(central)
        main_layout.setSpacing(6)

        # --- 頂部：Profile 選擇 + 載入按鈕 ---
        top_layout = QHBoxLayout()
        self._profile_selector = ProfileSelector([], parent=self)
        top_layout.addWidget(self._profile_selector)

        self._btn_connect = QPushButton("載入 Profile")
        self._btn_connect.setFixedWidth(120)
        self._btn_connect.clicked.connect(self._on_connect)
        top_layout.addWidget(self._btn_connect)

        self._btn_conflict = QPushButton("衝突處理")
        self._btn_conflict.setFixedWidth(100)
        self._btn_conflict.clicked.connect(self._on_conflict)
        top_layout.addWidget(self._btn_conflict)

        self._btn_help = QPushButton("說明")
        self._btn_help.setFixedWidth(80)
        self._btn_help.clicked.connect(self._on_help)
        top_layout.addWidget(self._btn_help)

        top_layout.addStretch()
        main_layout.addLayout(top_layout)

        # --- 主要內容區 ---
        content_layout = QHBoxLayout()

        # 左側：資料夾樹
        self._folder_tree = FolderTreeWidget()
        # self._folder_tree.setMaximumWidth(360)
        content_layout.addWidget(self._folder_tree, stretch=3)

        # 右側：選項面板 + 按鈕（垂直排列）
        right_widget = QWidget()
        # right_widget.setMaximumWidth(280)
        right_layout = QVBoxLayout(right_widget)
        right_layout.setContentsMargins(4, 0, 0, 0)

        self._options_panel = OptionsPanel()
        right_layout.addWidget(self._options_panel)

        # 功能按鈕（垂直排列）
        self._btn_count = QPushButton("顯示郵件數量")
        self._btn_count.setEnabled(False)
        self._btn_count.clicked.connect(self._on_count)
        right_layout.addWidget(self._btn_count)

        self._btn_start = QPushButton("▶ 開始掃描")
        self._btn_start.setObjectName("btn_start")
        self._btn_start.setEnabled(False)
        self._btn_start.clicked.connect(self._on_start)
        right_layout.addWidget(self._btn_start)

        self._btn_pause = QPushButton("⏸ 暫停")
        self._btn_pause.setObjectName("btn_pause")
        self._btn_pause.setEnabled(False)
        self._btn_pause.clicked.connect(self._on_pause)
        right_layout.addWidget(self._btn_pause)

        self._btn_cancel = QPushButton("✕ 取消")
        self._btn_cancel.setObjectName("btn_cancel")
        self._btn_cancel.setEnabled(False)
        self._btn_cancel.clicked.connect(self._on_cancel)
        right_layout.addWidget(self._btn_cancel)

        right_layout.addStretch()
        content_layout.addWidget(right_widget, stretch=2)

        main_layout.addLayout(content_layout, stretch=3)

        # --- 底部：日誌面板 ---
        self._progress_panel = ProgressPanel()
        main_layout.addWidget(self._progress_panel, stretch=2)

        self._log("[INFO] 程式已啟動。")

    def _log(self, message: str) -> None:
        """統一日誌輸出。"""
        self._progress_panel.append_log(message)

    # ──────────────────────── Profile 列舉與連線 ────────────────────────

    def _enumerate_profiles(self) -> None:
        """啟動時列舉 Profile，但不連線。"""
        profiles = enumerate_profiles()
        default_profile = get_default_profile()

        if not profiles:
            self._log("[WARN] 未偵測到任何 Outlook Profile。")
            self._btn_connect.setEnabled(False)
            return

        old = self._profile_selector
        top_layout = self.centralWidget().layout().itemAt(0).layout()
        self._profile_selector = ProfileSelector(profiles, default_profile, parent=self)
        self._profile_selector.profile_changed.connect(self._on_profile_changed)
        top_layout.insertWidget(0, self._profile_selector)
        old.setParent(None)
        old.deleteLater()

        self._log(f"[INFO] 偵測到 {len(profiles)} 個 Profile: {', '.join(profiles)}")
        self._log("[INFO] 請按「載入 Profile」載入帳號資料。")

    def _on_connect(self) -> None:
        """按下「載入 Profile」— 載入選取的 Profile。"""
        selected = self._profile_selector.selected_profile()
        if not selected:
            QMessageBox.warning(self, "提示", "未偵測到可用的 Outlook Profile。")
            return
        self._load_profile(selected)

    def _on_help(self) -> None:
        """開啟說明文件。"""
        # 嘗試多個可能的路徑（開發環境 vs PyInstaller 打包版）
        possible_paths = [
            os.path.join(os.path.dirname(__file__), "..", "docs", "USER_GUIDE.md"),
            os.path.join(os.path.dirname(__file__), "docs", "USER_GUIDE.md"),
            os.path.join(getattr(sys, "_MEIPASS", ""), "docs", "USER_GUIDE.md"),
        ]
        
        doc_path = None
        for path in possible_paths:
            normalized = os.path.normpath(path)
            if os.path.exists(normalized):
                doc_path = normalized
                break
        
        if not doc_path:
            tried_paths = "\n".join([os.path.normpath(p) for p in possible_paths])
            QMessageBox.warning(self, "提示", f"說明文件不存在。\n\n已嘗試:\n{tried_paths}")
            return
        
        help_dlg = MarkdownViewerDialog(
            title="Outlook Mail Deduplicator - 使用說明",
            markdown_path=doc_path,
            parent=self,
        )
        help_dlg.exec()

    def _on_conflict(self) -> None:
        """按下「衝突處理」— 開啟衝突處理流程。"""
        import json
        from gui.conflict_report_dialog import ConflictReportDialog
        from gui.conflict_dialog import ConflictDialog

        # 第一層：選擇 report
        dlg = ConflictReportDialog(self)
        if dlg.exec() != ConflictReportDialog.DialogCode.Accepted:
            return

        report_path = dlg.selected_report_path()
        if not report_path:
            return

        # 讀取 JSON 中的 profile 名稱
        try:
            with open(report_path, "r", encoding="utf-8") as f:
                report_data = json.load(f)
            required_profile = report_data.get("profile", "")
        except Exception as exc:
            QMessageBox.critical(self, "錯誤", f"無法讀取報告: {exc}")
            return

        if not required_profile:
            QMessageBox.warning(self, "錯誤", "報告檔案不含 Profile 資訊。")
            return

        current_profile = self._current_profile or ""

        # 情況 1: 尚未載入任何 profile —— 自動載入報告指定的 profile
        if not current_profile:
            self._log(f"[INFO] 檢查 Profile: {required_profile}")
            # 檢查 profile 是否存在
            if not self._profile_selector.profile_exists(required_profile):
                QMessageBox.warning(
                    self, "提示",
                    f"Profile '{required_profile}' 不存在。\n"
                    f"請先確保該 Profile 在 Outlook 中已設定。"
                )
                return
            self._log(f"[INFO] 自動載入 Profile: {required_profile}")
            self._load_profile(required_profile)
            # 等待 profile 載入完成
            import time
            for _ in range(50):  # 最多等 5 秒
                if self._current_profile == required_profile:
                    break
                time.sleep(0.1)

        # 情況 2: 已載入 profile —— 檢查是否一致
        if self._current_profile != required_profile:
            reply = QMessageBox.question(
                self, "切換 Profile",
                f"報告適用於 Profile: {required_profile}\n"
                f"目前已載入: {self._current_profile}\n\n"
                f"是否切換？",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            )
            if reply != QMessageBox.StandardButton.Yes:
                return

            self._log(f"[INFO] 切換至 Profile: {required_profile}")
            self._load_profile(required_profile)
            # 等待 profile 載入完成
            import time
            for _ in range(50):
                if self._current_profile == required_profile:
                    break
                time.sleep(0.1)

        # 第二層：衝突處理
        conflict_dlg = ConflictDialog(report_path, self._current_profile, self)
        conflict_dlg.exec()

    def _on_profile_changed(self, profile_name: str) -> None:
        """使用者切換 Profile 時，確認清除目前帳號/資料夾資料。"""
        if self._stores:
            reply = QMessageBox.question(
                self, "切換 Profile",
                "切換 Profile 將清除目前顯示的帳號與信件匣結構，是否繼續？",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            )
            if reply != QMessageBox.StandardButton.Yes:
                # 還原選取
                if self._current_profile:
                    self._profile_selector.blockSignals(True)
                    self._profile_selector._combo.setCurrentText(self._current_profile)
                    self._profile_selector.blockSignals(False)
                return

        self._log(f"[INFO] ──── 變更 Profile 為 {profile_name} ────")
        self._folder_tree.load_stores([])  # 清除樹
        self._stores = []
        self._btn_start.setEnabled(False)
        self._btn_count.setEnabled(False)

    def _load_profile(self, profile_name: str) -> None:
        if self._loader is not None and self._loader.isRunning():
            self._loader.wait(3000)
            self._loader = None

        self._current_profile = profile_name
        self._log(f"[INFO] 正在連線 Profile: {profile_name}")
        self._btn_connect.setEnabled(False)
        self._btn_conflict.setEnabled(False)
        self._btn_start.setEnabled(False)
        self._btn_count.setEnabled(False)
        self._options_panel.setEnabled(False)
        self._profile_selector.set_enabled(False)

        self._loader = ProfileLoaderThread(profile_name, parent=self)
        self._loader.log_message.connect(self._log)
        self._loader.finished_loading.connect(self._on_profile_loaded)
        self._loader.start()

    def _on_profile_loaded(self, stores: list, error: str) -> None:
        self._profile_selector.set_enabled(True)
        self._btn_connect.setEnabled(True)
        self._loader = None

        if error:
            self._log(f"[ERROR] {error}")
            QMessageBox.critical(self, "錯誤", f"無法載入 Profile:\n{error}")
            self._options_panel.setEnabled(True)
            return

        self._stores = stores
        self._folder_tree.load_stores(self._stores)
        self._btn_start.setEnabled(True)
        self._btn_count.setEnabled(True)
        self._btn_conflict.setEnabled(True)
        self._options_panel.setEnabled(True)

    # ──────────────────────── 顯示郵件數量 ────────────────────────

    def _on_count(self) -> None:
        if not self._current_profile:
            QMessageBox.warning(self, "提示", "請先載入 Profile。")
            return

        checked = self._folder_tree.get_checked_folders_by_store()
        if not checked:
            QMessageBox.warning(self, "提示", "請至少勾選一個資料夾。")
            return

        total = sum(len(ids) for ids in checked.values())
        self._log(f"[INFO] 開始查詢 {total} 個資料夾的郵件數量...")
        self._set_counting_ui(True)

        self._count_worker = CountWorker(
            profile_name=self._current_profile,
            checked_folders_by_store=checked,
        )
        self._count_worker.folder_counted.connect(self._on_folder_counted)
        self._count_worker.log_message.connect(self._log)
        self._count_worker.count_finished.connect(self._on_count_finished)
        self._count_worker.start()

    def _on_folder_counted(self, entry_id: str, count: int, interrupted: bool) -> None:
        self._folder_tree.update_folder_count(entry_id, count, interrupted)

    def _on_count_finished(self) -> None:
        self._set_counting_ui(False)
        self._count_worker = None
        self._log("[INFO] 郵件數量查詢結束。")

    def _set_counting_ui(self, counting: bool) -> None:
        self._btn_count.setEnabled(not counting)
        self._btn_start.setEnabled(not counting)
        self._btn_connect.setEnabled(not counting)
        self._btn_pause.setEnabled(counting)
        self._btn_cancel.setEnabled(counting)
        self._btn_pause.setText("⏸ 暫停")
        self._folder_tree.set_enabled(not counting)

    # ──────────────────────── 開始掃描 ────────────────────────

    def _on_start(self) -> None:
        if not self._current_profile:
            QMessageBox.warning(self, "提示", "請先載入 Profile。")
            return

        checked = self._folder_tree.get_checked_folders_by_store()
        if not checked:
            QMessageBox.warning(self, "提示", "請至少勾選一個資料夾。")
            return

        strategy = self._options_panel.selected_strategy()
        tolerance = self._options_panel.tolerance_seconds()

        # 檢查是否有中斷續掃檔（僅在啟用中斷續行時）
        enable_resume = self._options_panel.resume_enabled()
        skip_entry_ids: set[str] = set()
        resume_session_id: str = ""
        if enable_resume:
            resume_state = ScanWorker.load_resume_state()
            if resume_state:
                folders = resume_state.get("folders", {})
                n_complete = sum(1 for f in folders.values() if f.get("complete"))
                n_partial = len(folders) - n_complete
                ts = resume_state.get("timestamp", "?")
                prev_sid = resume_state.get("session_id", "?")
                reply = QMessageBox.question(
                    self, "偵測到上次中斷的掃描",
                    f"上次掃描 Session {prev_sid} 於 {ts} 中斷。\n"
                    f"已完成 {n_complete} 個資料夾，部分掃描 {n_partial} 個資料夾。\n"
                    f"是否從上次中斷處繼續？\n\n"
                    f"選「是」= 從中斷處繼續掃描\n"
                    f"選「否」= 忽略並重新開始",
                    QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                )
                if reply == QMessageBox.StandardButton.Yes:
                    skip_entry_ids = set(folders.keys())
                    # 取得原 session_id 以重用相同 resume 目錄
                    resume_session_id = resume_state.get("session_id", "")
                    self._log(
                        f"[INFO] 續掃模式 (Session {prev_sid})：{n_complete} 個已完成資料夾將跳過，"
                        f"{n_partial} 個部分掃描資料夾將從中斷處繼續"
                    )
                else:
                    ScanWorker.remove_resume_files()

        if strategy != Strategy.DRY_RUN:
            strategy_label = "保留最早" if strategy == Strategy.KEEP_OLDEST else "保留最新"
            reply = QMessageBox.question(
                self, "確認",
                f"即將以「{strategy_label}」策略處理重複郵件。\n"
                f"重複郵件將被移至 Duplicates 資料夾。\n\n確定執行？",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            )
            if reply != QMessageBox.StandardButton.Yes:
                return

        self._save_config()
        self._set_scanning_ui(True)

        # 產生掃描 session ID（所有檔案共用此時間戳記）
        from datetime import datetime as _dt
        if resume_session_id:
            self._session_id = resume_session_id  # 續掃：沿用原 session_id
        else:
            self._session_id = _dt.now().strftime("%Y%m%d_%H%M%S")
        self._progress_panel.start_scan_session(self._session_id)
        self._log(f"[INFO] 開始掃描 (Session: {self._session_id}, 策略: {strategy}, 時間差: {tolerance}s)")

        self._worker = ScanWorker(
            profile_name=self._current_profile,
            checked_folders_by_store=checked,
            strategy=strategy,
            tolerance_sec=tolerance,
            enable_resume=enable_resume,
            skip_entry_ids=skip_entry_ids,
            session_id=self._session_id,
        )
        self._worker.log_message.connect(self._log)
        self._worker.scan_finished.connect(self._on_worker_finished)
        self._worker.error.connect(self._on_worker_error)
        self._worker.stores_processed.connect(self._on_stores_processed)
        self._worker.folder_counted.connect(self._on_folder_counted)
        self._worker.finished.connect(self._on_worker_thread_done)
        self._worker.start()

    # ──────────────────────── 暫停 / 取消 ────────────────────────

    def _on_pause(self) -> None:
        worker = self._count_worker if (
            self._count_worker and self._count_worker.isRunning()
        ) else self._worker
        if worker is None:
            return
        if self._btn_pause.text() == "⏸ 暫停":
            worker.pause()
            self._btn_pause.setText("▶ 繼續")
        else:
            worker.resume()
            self._btn_pause.setText("⏸ 暫停")

    def _on_cancel(self) -> None:
        worker = self._count_worker if (
            self._count_worker and self._count_worker.isRunning()
        ) else self._worker
        if worker is None:
            return

        if self._worker is not None and self._worker.isRunning():
            reply = QMessageBox.question(
                self, "確認取消",
                "確定要取消？已移動的郵件將保留在 Duplicates 資料夾中。",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            )
            if reply != QMessageBox.StandardButton.Yes:
                return

        worker.cancel()

    # ──────────────────────── Worker Signals ────────────────────────

    def _on_worker_finished(self, result: Dict[str, Any]) -> None:
        execution_results: List[ExecutionResult] = result.get("execution_results", [])
        all_groups = result.get("all_groups", {})

        profile = self._current_profile or ""
        strategy = self._options_panel.selected_strategy()
        tolerance = self._options_panel.tolerance_seconds()

        try:
            report = build_json_report(
                profile_name=profile,
                strategy=strategy,
                tolerance_sec=tolerance,
                execution_results=execution_results,
                all_groups=all_groups,
                session_id=getattr(self, '_session_id', ''),
            )
            json_path = write_json_report(report, REPORT_DIR)
            self._log(f"[INFO] JSON 報告: {json_path}")

            csv_path = write_csv_report(report, REPORT_DIR)
            if csv_path:
                self._log(f"[INFO] CSV 報告: {csv_path}")
        except Exception as exc:
            self._log(f"[ERROR] 報告輸出失敗: {exc}")

        if strategy == Strategy.DRY_RUN:
            preview = format_dry_run_preview(all_groups)
            self._log("--- Dry Run 預覽 ---")
            self._log(preview)

        total_moved = sum(r.mails_moved for r in execution_results)
        total_conflicts = sum(r.conflicts_skipped for r in execution_results)
        total_errors = sum(r.errors for r in execution_results)
        self._log(
            f"[INFO] 掃描完成 — 移動: {total_moved} 封 | "
            f"衝突: {total_conflicts} 組 | 錯誤: {total_errors} 筆"
        )

    def _on_worker_error(self, message: str) -> None:
        self._log(f"[ERROR] {message}")
        QMessageBox.critical(self, "執行錯誤", message)

    def _on_worker_thread_done(self) -> None:
        self._set_scanning_ui(False)
        self._worker = None

    def _on_stores_processed(self, store_ids: list) -> None:
        """掃描完成且有實際移動時，更新已勾選資料夾的郵件數量。"""
        if not self._current_profile or not store_ids:
            return
        checked = self._folder_tree.get_checked_folders_by_store()
        if not checked:
            return
        self._log("[INFO] 正在更新已處理資料夾的郵件數量...")
        self._count_worker = CountWorker(
            profile_name=self._current_profile,
            checked_folders_by_store=checked,
        )
        self._count_worker.folder_counted.connect(self._on_folder_counted)
        self._count_worker.log_message.connect(self._log)
        self._count_worker.count_finished.connect(self._on_count_finished)
        self._count_worker.start()

    def _set_scanning_ui(self, scanning: bool) -> None:
        self._btn_start.setEnabled(not scanning)
        self._btn_count.setEnabled(not scanning)
        self._btn_connect.setEnabled(not scanning)
        self._btn_pause.setEnabled(scanning)
        self._btn_cancel.setEnabled(scanning)
        self._btn_pause.setText("⏸ 暫停")
        self._profile_selector.set_enabled(not scanning)
        self._folder_tree.set_enabled(not scanning)
        self._options_panel.set_enabled(not scanning)

    # ──────────────────────── 設定 ────────────────────────

    def _save_config(self) -> None:
        config = {
            "strategy": self._options_panel.selected_strategy(),
            "tolerance_sec": self._options_panel.tolerance_seconds(),
            "last_profile": self._current_profile or "",
        }
        try:
            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump(config, f, ensure_ascii=False, indent=2)
        except Exception as exc:
            logger.warning("Failed to save config: %s", exc)

    def _load_config(self) -> None:
        if not os.path.exists(CONFIG_FILE):
            return
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                config = json.load(f)
            self._options_panel.load_config(
                config.get("strategy", Strategy.DRY_RUN),
                config.get("tolerance_sec", 0),
            )
        except Exception as exc:
            logger.warning("Failed to load config: %s", exc)

    def closeEvent(self, event: Any) -> None:
        if self._worker is not None and self._worker.isRunning():
            reply = QMessageBox.question(
                self, "確認關閉",
                "掃描仍在執行中，確定要關閉？",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            )
            if reply != QMessageBox.StandardButton.Yes:
                event.ignore()
                return
            self._worker.cancel()
            self._worker.wait(5000)

        if self._count_worker is not None and self._count_worker.isRunning():
            self._count_worker.cancel()
            self._count_worker.wait(3000)

        if self._loader is not None and self._loader.isRunning():
            self._loader.wait(5000)

        self._progress_panel.close_log_file()
        self._save_config()
        event.accept()

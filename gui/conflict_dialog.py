"""
conflict_dialog.py
第二層 Modal Dialog：顯示衝突清單，讓使用者手動選擇要保留的郵件並執行搬移。
"""

import json
import logging
import os
from datetime import datetime, timezone
from typing import Any, Dict, List, Optional

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QButtonGroup,
    QComboBox,
    QDialog,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QRadioButton,
    QTextEdit,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)

REPORT_DIR = "reports"

from gui.conflict_worker import ConflictMoveResult, ConflictMoveTask, ConflictWorker

logger = logging.getLogger(__name__)


class _LimitedPopupComboBox(QComboBox):
    """下拉選單最多顯示指定行數，超過則顯示 scrollbar。"""

    def __init__(self, max_rows: int = 10, parent=None):
        super().__init__(parent)
        self._max_rows = max_rows
        # 移除上下箭頭，改用 scrollbar 代替
        self.setStyleSheet(
            "QComboBox QAbstractItemView { "
            "  border: 1px solid #ccc; "
            "  selection-background-color: #0078d4; "
            "} "
        )

    def showPopup(self) -> None:
        super().showPopup()

        view = self.view()
        popup = view.parent()
        if popup is None:
            return
        item_h = self.view().sizeHintForRow(0)
        if item_h <= 0:
            item_h = 22
        desired_h = item_h * self._max_rows + 8  # +8 for borders

        popup_geom = popup.geometry()
        popup_w = popup_geom.width()
        popup_h = min(popup_geom.height(), desired_h)

        # 以下拉按鈕下方為清單最下方，向上展開
        combo_rect = self.rect()
        combo_bottom_left = self.mapToGlobal(combo_rect.bottomLeft())
        x = combo_bottom_left.x()
        bottom_y = combo_bottom_left.y()
        y = bottom_y - popup_h

        # 限制在目前 GUI 視窗範圍內
        win = self.window()
        if win is not None:
            win_geo = win.frameGeometry()
            # 左右邊界
            if x + popup_w > win_geo.right():
                x = max(win_geo.left(), win_geo.right() - popup_w)
            if x < win_geo.left():
                x = win_geo.left()

            # 上邊界（若向上超出，貼齊視窗上緣）
            if y < win_geo.top():
                y = win_geo.top()

            # 下邊界（理論上以 combo bottom 對齊不會超出，但仍做防護）
            if y + popup_h > win_geo.bottom():
                y = max(win_geo.top(), win_geo.bottom() - popup_h)

        popup.setGeometry(x, y, popup_w, popup_h)

        # 明確啟用 scrollbar
        view.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        view.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)


def _sanitize(text: str) -> str:
    """清理換行與多餘空白。"""
    return " ".join((text or "").split())


def _format_time(iso_str: str | None) -> str:
    """將 ISO 時間字串轉為本地時區 24h 格式 yyyy-MM-dd HH:mm:ss。"""
    if not iso_str:
        return ""
    try:
        dt = datetime.fromisoformat(iso_str)
        # 如果有 tzinfo，轉為本地時間
        if dt.tzinfo is not None:
            dt = dt.astimezone()
        return dt.strftime("%Y-%m-%d %H:%M:%S")
    except Exception:
        return iso_str


def _sort_mails(mails: List[dict]) -> List[dict]:
    """
    依 received_time 升冪排序（最舊排前）。
    None 排最後；相同時間以 folder 長度較短者優先。
    """
    def _key(m: dict):
        rt = m.get("received_time")
        if rt is None:
            dt = datetime.max
        else:
            try:
                dt = datetime.fromisoformat(rt)
            except Exception:
                dt = datetime.max
        folder = m.get("folder", "")
        return (dt, len(folder), folder)

    return sorted(mails, key=_key)


class ConflictDialog(QDialog):
    """衝突處理主對話方塊。"""

    PAGE_SIZE_OPTIONS = [10, 15, 20, 25, 30, 35, 40, 45, 50]

    def __init__(self, report_path: str, profile_name: str, parent=None):
        super().__init__(parent)
        self.setWindowTitle("衝突處理")
        self.setMinimumSize(900, 640)
        self.setModal(True)
        # 設定視窗按鈕：允許最大化，允許關閉，但最小化灰顯
        flags = (
            self.windowFlags()
            | Qt.WindowType.WindowMaximizeButtonHint
            | Qt.WindowType.WindowCloseButtonHint
        )
        self.setWindowFlags(flags)

        self._report_path = report_path
        self._profile_name = profile_name
        self._worker: Optional[ConflictWorker] = None

        # 狀態
        self._report_data: dict = {}
        self._accounts: List[dict] = []
        self._current_account_idx: int = 0
        self._pending_conflicts: List[dict] = []
        self._selected_map: Dict[int, str] = {}  # conflict_idx → keeper entry_id
        self._button_groups: Dict[int, QButtonGroup] = {}

        # 分頁
        self._rows_per_page: int = 20
        self._pages: List[List[int]] = []
        self._current_page: int = 0
        self._processing_paused: bool = False
        self._runtime_results: Dict[str, ConflictMoveResult] = {}
        self._active_keeper_by_dedup: Dict[str, str] = {}
        self._last_flush_percent: int = -1

        # 日誌檔案
        self._log_file = None

        self._init_ui()
        self._init_log_file()
        self._load_report()

    # ──────────────────────── UI ────────────────────────

    def _init_ui(self) -> None:
        layout = QVBoxLayout(self)

        # 標題 + 帳號篩選
        top = QHBoxLayout()
        self._lbl_title = QLabel()
        self._lbl_title.setStyleSheet("font-weight: bold; font-size: 11pt;")
        top.addWidget(self._lbl_title)
        top.addStretch()

        top.addWidget(QLabel("帳號:"))
        self._cmb_account = QComboBox()
        self._cmb_account.setMinimumWidth(200)
        self._cmb_account.currentIndexChanged.connect(self._on_account_changed)
        top.addWidget(self._cmb_account)
        layout.addLayout(top)

        # 樹狀清單 — 3 欄：選擇保留 | 資訊 | 時間
        self._tree = QTreeWidget()
        self._tree.setHeaderLabels(["選擇保留", "資訊", "時間"])
        self._tree.setColumnWidth(0, 53)
        self._tree.setColumnWidth(1, 630)
        self._tree.setColumnWidth(2, 160)
        self._tree.setIndentation(16)
        self._tree.setRootIsDecorated(True)
        self._tree.setAlternatingRowColors(True)
        self._tree.setWordWrap(True)
        layout.addWidget(self._tree, stretch=4)

        # 分頁控制
        pager = QHBoxLayout()
        pager.addWidget(QLabel("每頁行數:"))
        self._cmb_page_size = QComboBox()
        for s in self.PAGE_SIZE_OPTIONS:
            self._cmb_page_size.addItem(str(s), s)
        self._cmb_page_size.setCurrentText("20")
        self._cmb_page_size.currentIndexChanged.connect(self._on_page_size_changed)
        pager.addWidget(self._cmb_page_size)

        pager.addSpacing(10)

        self._btn_first = QPushButton("⏮ 首頁")
        self._btn_first.clicked.connect(self._go_first)
        pager.addWidget(self._btn_first)

        self._btn_prev = QPushButton("◀ 上一頁")
        self._btn_prev.clicked.connect(self._go_prev)
        pager.addWidget(self._btn_prev)

        # 跳頁下拉（取代原本的靜態頁碼標籤）
        self._cmb_jump = _LimitedPopupComboBox(max_rows=10)
        self._cmb_jump.setMinimumWidth(140)
        self._cmb_jump.activated.connect(self._on_page_jump)
        pager.addWidget(self._cmb_jump)

        self._btn_next = QPushButton("下一頁 ▶")
        self._btn_next.clicked.connect(self._go_next)
        pager.addWidget(self._btn_next)

        self._btn_last = QPushButton("末頁 ⏭")
        self._btn_last.clicked.connect(self._go_last)
        pager.addWidget(self._btn_last)

        pager.addSpacing(10)
        self._lbl_page = QLabel()
        pager.addWidget(self._lbl_page)

        pager.addStretch()
        layout.addLayout(pager)

        # 動作按鈕
        actions = QHBoxLayout()
        self._btn_default = QPushButton("預設選擇")
        self._btn_default.setToolTip("將所有衝突設為保留最舊的那封")
        self._btn_default.clicked.connect(self._on_set_default)
        actions.addWidget(self._btn_default)

        self._btn_clear = QPushButton("清除選擇")
        self._btn_clear.setToolTip("清除所有勾選專案")
        self._btn_clear.clicked.connect(self._on_clear_selection)
        actions.addWidget(self._btn_clear)

        self._btn_process = QPushButton("處理衝突")
        self._btn_process.setToolTip("處理所有勾選的衝突")
        self._btn_process.setStyleSheet(
            "QPushButton { background-color: #48bb78; color: white; font-weight: bold; }"
        )
        self._btn_process.clicked.connect(self._on_process)
        actions.addWidget(self._btn_process)

        self._btn_pause = QPushButton("暫停")
        self._btn_pause.setToolTip("暫停/繼續衝突處理")
        self._btn_pause.setEnabled(False)
        self._btn_pause.clicked.connect(self._on_pause_processing)
        actions.addWidget(self._btn_pause)

        self._btn_cancel_processing = QPushButton("取消")
        self._btn_cancel_processing.setToolTip("取消目前衝突處理")
        self._btn_cancel_processing.setEnabled(False)
        self._btn_cancel_processing.clicked.connect(self._on_cancel_processing)
        actions.addWidget(self._btn_cancel_processing)

        self._btn_close = QPushButton("關閉")
        self._btn_close.setToolTip("關閉衝突處理視窗")
        self._btn_close.clicked.connect(self.reject)
        actions.addWidget(self._btn_close)

        layout.addLayout(actions)

        # 日誌
        log_group = QGroupBox("日誌")
        log_layout = QVBoxLayout(log_group)
        log_layout.setContentsMargins(4, 2, 4, 2)
        self._log_text = QTextEdit()
        self._log_text.setReadOnly(True)
        self._log_text.setMaximumHeight(150)
        self._log_text.setStyleSheet(
            "QTextEdit {"
            "  font-family: Consolas, 'Courier New', monospace;"
            "  font-size: 9pt;"
            "  background-color: #1e1e1e;"
            "  color: #d4d4d4;"
            "}"
        )
        log_layout.addWidget(self._log_text)
        layout.addWidget(log_group, stretch=1)

    def _init_log_file(self) -> None:
        """建立衝突處理日誌檔案。"""
        try:
            os.makedirs(REPORT_DIR, exist_ok=True)
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            path = os.path.join(REPORT_DIR, f"{ts}_conflicts_session.log")
            self._log_file = open(path, "a", encoding="utf-8")
            logger.info("Conflict session log: %s", path)
        except Exception as exc:
            logger.warning("Failed to create conflict log file: %s", exc)

    def _log(self, message: str) -> None:
        now = datetime.now()
        ts = now.strftime("%Y-%m-%d %H:%M:%S")
        ms = now.microsecond // 1000
        line = f"[{ts},{ms:03d}] {message}"
        self._log_text.append(line)
        sb = self._log_text.verticalScrollBar()
        sb.setValue(sb.maximum())

        if self._log_file:
            try:
                self._log_file.write(line + "\n")
                self._log_file.flush()
            except Exception:
                pass

    # ──────────────────────── 資料載入 ────────────────────────

    def _load_report(self) -> None:
        try:
            with open(self._report_path, "r", encoding="utf-8") as f:
                self._report_data = json.load(f)
        except Exception as exc:
            self._log(f"[ERROR] 無法讀取報告: {exc}")
            return

        fname = os.path.basename(self._report_path)
        self._lbl_title.setText(f"衝突處理 — {fname}")

        self._accounts = self._report_data.get("accounts", [])

        # 帳號下拉
        self._cmb_account.blockSignals(True)
        self._cmb_account.clear()
        for i, acc in enumerate(self._accounts):
            n_conflicts = len([g for g in acc.get("conflicts", []) if not self._is_processed(g)])
            name = acc.get("display_name", f"Account {i}")
            self._cmb_account.addItem(f"{name} ({n_conflicts} 組衝突)", i)
        self._cmb_account.blockSignals(False)

        if self._accounts:
            self._current_account_idx = 0
            self._refresh_conflicts()

        self._log(f"[INFO] 已載入: {fname}")
        total = sum(
            len([g for g in acc.get("conflicts", []) if not self._is_processed(g)])
            for acc in self._accounts
        )
        self._log(f"[INFO] 共 {len(self._accounts)} 個帳號, {total} 組未處理衝突")

    def _is_processed(self, group: dict) -> bool:
        """判斷衝突群組是否已處理（所有 mail 都有 action）。"""
        mails = group.get("mails", [])
        return all(m.get("action", "") != "" for m in mails)

    def _refresh_conflicts(self) -> None:
        """重新篩選未處理的衝突並重建分頁。"""
        if not self._accounts:
            self._pending_conflicts = []
        else:
            acc = self._accounts[self._current_account_idx]
            self._pending_conflicts = [
                g for g in acc.get("conflicts", [])
                if not self._is_processed(g)
            ]

        # 排序每組 mails
        for g in self._pending_conflicts:
            g["mails"] = _sort_mails(g["mails"])

        self._selected_map.clear()
        self._button_groups.clear()
        self._paginate()
        self._current_page = 0
        self._render_page()

    # ──────────────────────── 分頁 ────────────────────────

    def _paginate(self) -> None:
        """計算分頁 — 每組衝突不可跨頁。
        每組佔用行數 = 2（資訊行 + 主旨行）+ N（子節點/信件匣數）
        """
        self._pages = []
        current_page: List[int] = []
        used_rows = 0

        for i, group in enumerate(self._pending_conflicts):
            group_rows = 2 + len(group.get("mails", []))

            if used_rows + group_rows > self._rows_per_page and current_page:
                self._pages.append(current_page)
                current_page = []
                used_rows = 0

            current_page.append(i)
            used_rows += group_rows

        if current_page:
            self._pages.append(current_page)

        # 更新跳頁下拉選單
        total = len(self._pages)
        self._cmb_jump.blockSignals(True)
        self._cmb_jump.clear()
        for p in range(total):
            self._cmb_jump.addItem(f"第 {p + 1}/{total} 頁", p)
        self._cmb_jump.blockSignals(False)

    def _render_page(self) -> None:
        """渲染當前頁面的衝突清單。"""
        self._tree.clear()
        # 只清除當前頁的 button_groups（非全部，因為 selected_map 跨頁保留）
        for ci, bg in list(self._button_groups.items()):
            bg.deleteLater()
        self._button_groups.clear()

        if not self._pages:
            self._lbl_page.setText("無待處理衝突")
            self._btn_first.setEnabled(False)
            self._btn_prev.setEnabled(False)
            self._btn_next.setEnabled(False)
            self._btn_last.setEnabled(False)
            return

        page_idx = min(self._current_page, len(self._pages) - 1)
        self._current_page = page_idx
        conflict_indices = self._pages[page_idx]

        for ci in conflict_indices:
            group = self._pending_conflicts[ci]
            mails = group.get("mails", [])
            if not mails:
                continue

            first = mails[0]

            # ─── Parent 第一行：寄件時間 | 寄件者 → 收件者 ───
            parent = QTreeWidgetItem()
            sender = f"{first.get('from_name', '')} <{first.get('from_email', '')}>"
            recipient = f"{first.get('to_name', '')} <{first.get('to_email', '')}>"
            parent.setText(1, f"{sender}  →  {recipient}")
            parent.setText(2, _format_time(first.get("sent_on")))
            parent.setFlags(parent.flags() & ~Qt.ItemFlag.ItemIsSelectable)
            # 粗體標示群組標頭
            font = parent.font(1)
            font.setBold(True)
            parent.setFont(1, font)
            self._tree.addTopLevelItem(parent)

            # ─── Parent 第二行（子節點）：主旨描述行 ───
            subject_item = QTreeWidgetItem(parent)
            subject_item.setText(1, f"主旨: {_sanitize(first.get('subject', ''))}")
            subject_item.setFlags(subject_item.flags() & ~Qt.ItemFlag.ItemIsSelectable)
            # 粗體 #002e6e
            sfont = subject_item.font(1)
            sfont.setBold(True)
            subject_item.setFont(1, sfont)
            subject_item.setForeground(1, QColor("#002e6e"))

            # ─── Child 節點：每一封實體郵件（radio + folder + received_time）───
            btn_group = QButtonGroup(self)
            btn_group.setExclusive(True)
            self._button_groups[ci] = btn_group

            for mail_idx, mail in enumerate(mails):
                child = QTreeWidgetItem(parent)
                child.setText(1, mail.get("folder", ""))
                child.setText(2, _format_time(mail.get("received_time")))

                # Radio — 在容器中左對其，確保可見
                rb = QRadioButton()
                rb.setProperty("conflict_idx", ci)
                rb.setProperty("entry_id", mail.get("entry_id", ""))
                rb.clicked.connect(self._on_radio_clicked)
                btn_group.addButton(rb, mail_idx)
                
                container = QWidget()
                h = QHBoxLayout(container)
                h.setContentsMargins(0, 0, 0, 0)
                h.setAlignment(Qt.AlignmentFlag.AlignLeft)
                h.addWidget(rb)
                h.addStretch()
                self._tree.setItemWidget(child, 0, container)

                # 從 selected_map 恢復選取狀態
                if self._selected_map.get(ci) == mail.get("entry_id"):
                    rb.setChecked(True)

            parent.setExpanded(True)

        # 更新按鈕狀態
        total_pages = len(self._pages)
        self._btn_first.setEnabled(page_idx > 0)
        self._btn_prev.setEnabled(page_idx > 0)
        self._btn_next.setEnabled(page_idx < total_pages - 1)
        self._btn_last.setEnabled(page_idx < total_pages - 1)

        # 同步跳頁下拉
        self._cmb_jump.blockSignals(True)
        self._cmb_jump.setCurrentIndex(page_idx)
        self._cmb_jump.blockSignals(False)

        self._update_page_label()

    def _update_page_label(self) -> None:
        """更新分頁狀態文字（頁碼 + 已選組數）。"""
        total_pages = max(len(self._pages), 1)
        total_conflicts = len(self._pending_conflicts)
        n_selected = len(self._selected_map)
        self._lbl_page.setText(
            f"共 {total_conflicts} 組衝突, 已選 {n_selected} 組"
        )

    def _on_radio_clicked(self) -> None:
        """Radio 點選：已選的再點一次取消選取，否則選取。"""
        rb = self.sender()
        if rb is None:
            return
        ci = rb.property("conflict_idx")
        eid = rb.property("entry_id")
        if ci is None:
            return

        if self._selected_map.get(ci) == eid:
            # 已選 → 取消
            self._selected_map.pop(ci, None)
            bg = self._button_groups.get(ci)
            if bg:
                bg.setExclusive(False)
                rb.setChecked(False)
                bg.setExclusive(True)
        else:
            # 選取
            self._selected_map[ci] = eid
            rb.setChecked(True)

        self._update_page_label()

    # ──────────────────────── 分頁導航 ────────────────────────

    def _on_page_size_changed(self) -> None:
        self._rows_per_page = self._cmb_page_size.currentData() or 20
        self._paginate()
        self._current_page = 0
        self._render_page()

    def _go_first(self) -> None:
        if self._current_page > 0:
            self._current_page = 0
            self._render_page()

    def _go_prev(self) -> None:
        if self._current_page > 0:
            self._current_page -= 1
            self._render_page()

    def _go_next(self) -> None:
        if self._current_page < len(self._pages) - 1:
            self._current_page += 1
            self._render_page()

    def _go_last(self) -> None:
        if self._pages and self._current_page < len(self._pages) - 1:
            self._current_page = len(self._pages) - 1
            self._render_page()

    def _on_page_jump(self, index: int) -> None:
        page = self._cmb_jump.itemData(index)
        if page is not None and page != self._current_page:
            self._current_page = page
            self._render_page()

    def _on_account_changed(self, index: int) -> None:
        if 0 <= index < len(self._accounts):
            self._current_account_idx = index
            self._refresh_conflicts()

    # ──────────────────────── 動作按鈕 ────────────────────────

    def _on_set_default(self) -> None:
        """將所有衝突設為保留最舊（排序後第一封）。"""
        for ci, group in enumerate(self._pending_conflicts):
            mails = group.get("mails", [])
            if mails:
                self._selected_map[ci] = mails[0].get("entry_id", "")

        self._render_page()
        self._log(f"[INFO] 已設定所有 {len(self._pending_conflicts)} 組衝突為保留最舊")

    def _on_clear_selection(self) -> None:
        """清除所有選擇 — 暫時關閉 exclusive 以允許全部取消。"""
        self._selected_map.clear()
        # 暫時關閉 exclusive 才能取消所有 radio
        for bg in self._button_groups.values():
            bg.setExclusive(False)
            for btn in bg.buttons():
                btn.setChecked(False)
            bg.setExclusive(True)
        self._render_page()
        self._log("[INFO] 已清除所有選擇")

    def _on_process(self) -> None:
        """處理所有已選擇的衝突。"""
        n_groups = len(self._selected_map)
        if n_groups == 0:
            QMessageBox.information(
                self, "提示", "尚未選擇任何要保留的信件，請先勾選。"
            )
            return

        # 計算搬移數量
        n_move = 0
        for ci in self._selected_map:
            if ci < len(self._pending_conflicts):
                group = self._pending_conflicts[ci]
                n_move += len(group.get("mails", [])) - 1

        reply = QMessageBox.question(
            self,
            "確認處理",
            f"即將處理 {n_groups} 組衝突。\n"
            f"保留 {n_groups} 封，移動 {n_move} 封至 Duplicates_Conflict 資料夾。\n\n"
            f"確定執行？",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        )
        if reply != QMessageBox.StandardButton.Yes:
            return

        # 建構搬移任務
        acc = self._accounts[self._current_account_idx]
        store_id = acc.get("store_id", "")
        store_name = acc.get("display_name", "")

        tasks: List[ConflictMoveTask] = []
        for ci, keeper_eid in self._selected_map.items():
            group = self._pending_conflicts[ci]
            mails = group.get("mails", [])
            move_items = [
                {"entry_id": m["entry_id"], "folder": m.get("folder", "")}
                for m in mails
                if m["entry_id"] != keeper_eid
                and m.get("action", "") not in ("moved", "keeper")
            ]
            if move_items:
                tasks.append(ConflictMoveTask(
                    dedup_key=group.get("dedup_key", ""),
                    keeper_entry_id=keeper_eid,
                    move_items=move_items,
                    store_id=store_id,
                    store_display_name=store_name,
                    subject=_sanitize(mails[0].get("subject", "")),
                ))

        if not tasks:
            self._log("[INFO] 無需搬移的郵件")
            return

        total_move = sum(len(t.move_items) for t in tasks)
        self._log(f"[INFO] 開始處理 {len(tasks)} 組衝突, 共 {total_move} 封郵件待搬移")

        # 停用按鈕
        self._set_processing(True)
        self._processing_paused = False
        self._btn_pause.setText("暫停")
        self._runtime_results = {}
        self._active_keeper_by_dedup = {}
        self._last_flush_percent = -1

        # 預先建立 dedup_key -> keeper 對照，供增量回寫 action 使用
        for ci, keeper_eid in self._selected_map.items():
            if ci < len(self._pending_conflicts):
                dk = self._pending_conflicts[ci].get("dedup_key", "")
                if dk:
                    self._active_keeper_by_dedup[dk] = keeper_eid

        self._worker = ConflictWorker(
            profile_name=self._profile_name,
            tasks=tasks,
        )
        self._worker.log_message.connect(self._log)
        self._worker.move_result.connect(self._on_worker_move_result)
        self._worker.progress.connect(self._on_worker_progress)
        self._worker.paused.connect(self._on_worker_paused)
        self._worker.finished_all.connect(self._on_worker_done)
        self._worker.start()

    def _set_processing(self, processing: bool) -> None:
        self._btn_default.setEnabled(not processing)
        self._btn_clear.setEnabled(not processing)
        self._btn_process.setEnabled(not processing)
        self._btn_pause.setEnabled(processing)
        self._btn_cancel_processing.setEnabled(processing)
        self._btn_close.setEnabled(not processing)
        self._cmb_account.setEnabled(not processing)
        self._btn_first.setEnabled(not processing)
        self._btn_prev.setEnabled(not processing)
        self._btn_next.setEnabled(not processing)
        self._btn_last.setEnabled(not processing)
        self._cmb_jump.setEnabled(not processing)
        self._cmb_page_size.setEnabled(not processing)
        self._tree.setEnabled(not processing)

    def _on_pause_processing(self) -> None:
        """暫停/繼續衝突處理。"""
        if not self._worker or not self._worker.isRunning():
            return

        if not self._processing_paused:
            self._worker.pause()
            self._processing_paused = True
            self._btn_pause.setText("繼續")
            self._btn_pause.setEnabled(False)  # 等待確認暫停後才允許操作
            self._log("[INFO] 正在等待處理暫停...")
        else:
            self._worker.resume()
            self._processing_paused = False
            self._btn_pause.setText("暫停")
            self._log("[INFO] 衝突處理已繼續")

    def _on_worker_paused(self) -> None:
        """工作執行緒確認已暫停的回呼。"""
        self._flush_partial_actions("暫停")
        self._log("[INFO] 衝突處理已暫停")
        self._btn_pause.setEnabled(True)

    def _on_cancel_processing(self) -> None:
        """取消目前衝突處理。"""
        if not self._worker or not self._worker.isRunning():
            return

        reply = QMessageBox.question(
            self,
            "確認取消",
            "確定要取消目前衝突處理？",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        )
        if reply != QMessageBox.StandardButton.Yes:
            return

        self._worker.cancel()
        self._flush_partial_actions("取消")
        self._btn_pause.setEnabled(False)
        self._btn_cancel_processing.setEnabled(False)
        self._log("[INFO] 已送出取消請求，請稍候...")

    def _on_worker_move_result(self, result: ConflictMoveResult) -> None:
        """即時接收單封郵件處理結果。"""
        self._runtime_results[result.entry_id] = result

    def _on_worker_progress(self, completed: int, total: int) -> None:
        """每 1% 進度增量回寫 action。"""
        if total <= 0:
            return
        pct = int((completed / total) * 100)
        if pct > self._last_flush_percent:
            self._last_flush_percent = pct
            self._flush_partial_actions(f"進度 {pct}%")

    def _flush_partial_actions(self, reason: str) -> None:
        """將目前已知結果增量回寫到 report JSON。"""
        if not self._active_keeper_by_dedup:
            return
        if not self._accounts:
            return

        try:
            acc = self._accounts[self._current_account_idx]
            for group in acc.get("conflicts", []):
                dk = group.get("dedup_key", "")
                if dk not in self._active_keeper_by_dedup:
                    continue

                keeper_eid = self._active_keeper_by_dedup[dk]
                for mail in group.get("mails", []):
                    eid = mail.get("entry_id", "")
                    if eid == keeper_eid:
                        mail["action"] = "keeper"
                    elif eid in self._runtime_results:
                        r = self._runtime_results[eid]
                        mail["action"] = "moved" if r.success else "move_failed"

            self._save_report()
            self._log(f"[INFO] 已更新衝突紀錄 ({reason})")
        except Exception as exc:
            self._log(f"[WARN] 增量更新衝突紀錄失敗 ({reason}): {exc}")

    def _on_worker_done(self, results: List[ConflictMoveResult]) -> None:
        """Worker 完成後回寫 JSON 並重新載入。"""
        # 以最終結果覆蓋 runtime 結果並做一次最終回寫
        for r in results:
            self._runtime_results[r.entry_id] = r
        self._flush_partial_actions("完成")

        success = sum(1 for r in results if r.success)
        failed = sum(1 for r in results if not r.success)
        self._log(f"[INFO] 處理結果: {success} 封搬移成功, {failed} 封失敗")
        self._log("[INFO] 已更新報告 JSON")

        # 重新載入
        self._processing_paused = False
        self._btn_pause.setText("暫停")
        self._set_processing(False)
        self._reload_after_process()

    def _save_report(self) -> None:
        """原子寫入更新後的 report JSON。"""
        try:
            tmp = self._report_path + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(self._report_data, f, ensure_ascii=False, indent=2)
            if os.path.exists(self._report_path):
                os.remove(self._report_path)
            os.rename(tmp, self._report_path)
        except Exception as exc:
            self._log(f"[ERROR] 無法儲存報告: {exc}")

    def _reload_after_process(self) -> None:
        """處理完成後重新載入 JSON 並重新整理顯示。"""
        try:
            with open(self._report_path, "r", encoding="utf-8") as f:
                self._report_data = json.load(f)
        except Exception as exc:
            self._log(f"[ERROR] 無法重新載入報告: {exc}")
            return

        self._accounts = self._report_data.get("accounts", [])

        # 更新帳號下拉
        self._cmb_account.blockSignals(True)
        for i, acc in enumerate(self._accounts):
            n = len([g for g in acc.get("conflicts", []) if not self._is_processed(g)])
            name = acc.get("display_name", f"Account {i}")
            self._cmb_account.setItemText(i, f"{name} ({n} 組衝突)")
        self._cmb_account.blockSignals(False)

        self._refresh_conflicts()

        remaining = len(self._pending_conflicts)
        if remaining == 0:
            self._log("[INFO] 此帳號所有衝突已處理完成！")
        else:
            self._log(f"[INFO] 尚有 {remaining} 組衝突待處理")

    # ──────────────────────── 關閉 ────────────────────────

    def reject(self) -> None:
        if self._worker and self._worker.isRunning():
            reply = QMessageBox.question(
                self, "確認",
                "正在處理中，確定要取消？",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            )
            if reply != QMessageBox.StandardButton.Yes:
                return
            self._worker.cancel()
            self._worker.wait(5000)
            self._flush_partial_actions("關閉視窗取消")
        self._close_log_file()
        super().reject()

    def _close_log_file(self) -> None:
        if self._log_file:
            try:
                self._log_file.close()
            except Exception:
                pass
            self._log_file = None

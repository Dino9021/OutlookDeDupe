"""
options_panel.py
策略選擇（Dry Run / Keep Oldest / Keep Newest）與時間差容忍設定。
"""

from PySide6.QtCore import Signal
from PySide6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QRadioButton,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)

from core.action_executor import Strategy


class OptionsPanel(QWidget):
    """策略與引數設定面板。"""

    options_changed = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)

        # --- 策略選擇 ---
        strategy_group = QGroupBox("處理策略")
        strategy_layout = QVBoxLayout(strategy_group)
        strategy_layout.setSpacing(4)
        strategy_layout.setContentsMargins(8, 4, 8, 4)

        self._btn_group = QButtonGroup(self)
        self._rb_dry_run = QRadioButton("Dry Run（僅預覽，不移動郵件）")
        self._rb_keep_oldest = QRadioButton("保留最早的一封")
        self._rb_keep_newest = QRadioButton("保留最新的一封")

        self._rb_keep_oldest.setChecked(True)

        self._btn_group.addButton(self._rb_dry_run, 0)
        self._btn_group.addButton(self._rb_keep_oldest, 1)
        self._btn_group.addButton(self._rb_keep_newest, 2)

        strategy_layout.addWidget(self._rb_dry_run)
        strategy_layout.addWidget(self._rb_keep_oldest)
        strategy_layout.addWidget(self._rb_keep_newest)

        # 中斷續行選項
        self._cb_resume = QCheckBox("中斷續行（將產生大量紀錄檔）")
        self._cb_resume.setChecked(True)
        self._cb_resume.setStyleSheet("QCheckBox { color: #c05621; font-weight: bold; }")
        self._cb_resume.setToolTip(
            "啟用後，掃描過程中會將每個資料夾的郵件記錄儲存至磁碟。\n"
            "若掃描中斷，下次可從中斷處繼續，不需重新掃描已完成的資料夾。"
        )
        strategy_layout.addWidget(self._cb_resume)

        layout.addWidget(strategy_group)

        # --- 時間差容忍 ---
        tolerance_group = QGroupBox("時間差容忍")
        tolerance_layout = QHBoxLayout(tolerance_group)
        tolerance_layout.addWidget(QLabel("秒數:"))
        self._spin_tolerance = QSpinBox()
        self._spin_tolerance.setRange(0, 1800)
        self._spin_tolerance.setValue(0)
        self._spin_tolerance.setSuffix(" 秒")
        self._spin_tolerance.setMinimumWidth(100)
        self._spin_tolerance.setMinimumHeight(28)
        self._spin_tolerance.setButtonSymbols(QSpinBox.ButtonSymbols.UpDownArrows)
        self._spin_tolerance.setStyleSheet(
            "QSpinBox { padding-right: 24px; }"
            "QSpinBox::up-button { width: 24px; subcontrol-position: top right; }"
            "QSpinBox::down-button { width: 24px; subcontrol-position: bottom right; }"
            "QSpinBox::up-arrow { width: 12px; height: 12px; }"
            "QSpinBox::down-arrow { width: 12px; height: 12px; }"
        )
        self._spin_tolerance.setToolTip("0 = 精確比對；最大 1800 秒（30 分鐘）")
        tolerance_layout.addWidget(self._spin_tolerance)
        tolerance_layout.addStretch()
        layout.addWidget(tolerance_group)

        layout.addStretch()

        # Signal 連線
        self._btn_group.buttonClicked.connect(lambda _: self.options_changed.emit())
        self._spin_tolerance.valueChanged.connect(lambda _: self.options_changed.emit())

    def selected_strategy(self) -> str:
        """回傳使用者選取的策略字串。"""
        if self._rb_keep_oldest.isChecked():
            return Strategy.KEEP_OLDEST
        elif self._rb_keep_newest.isChecked():
            return Strategy.KEEP_NEWEST
        return Strategy.DRY_RUN

    def tolerance_seconds(self) -> int:
        """回傳時間差容忍秒數。"""
        return self._spin_tolerance.value()

    def set_enabled(self, enabled: bool) -> None:
        self._rb_dry_run.setEnabled(enabled)
        self._rb_keep_oldest.setEnabled(enabled)
        self._rb_keep_newest.setEnabled(enabled)
        self._spin_tolerance.setEnabled(enabled)
        self._cb_resume.setEnabled(enabled)

    def resume_enabled(self) -> bool:
        """回傳是否啟用中斷續行。"""
        return self._cb_resume.isChecked()

    def load_config(self, strategy: str, tolerance: int) -> None:
        """從 config 載入設定。"""
        if strategy == Strategy.KEEP_OLDEST:
            self._rb_keep_oldest.setChecked(True)
        elif strategy == Strategy.KEEP_NEWEST:
            self._rb_keep_newest.setChecked(True)
        else:
            self._rb_dry_run.setChecked(True)
        self._spin_tolerance.setValue(max(0, min(1800, tolerance)))

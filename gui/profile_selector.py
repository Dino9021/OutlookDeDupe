"""
profile_selector.py
Profile 選擇 UI：若只有一個 Profile 自動選用，多個時顯示下拉選單。
"""

from PySide6.QtCore import Signal
from PySide6.QtWidgets import (
    QComboBox,
    QHBoxLayout,
    QLabel,
    QSizePolicy,
    QWidget,
)


class ProfileSelector(QWidget):
    """Outlook Profile 選擇元件。"""

    profile_changed = Signal(str)

    def __init__(self, profiles: list[str], default_profile: str | None = None, parent=None):
        super().__init__(parent)
        self._profiles = profiles

        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)

        label = QLabel("Profile:")
        layout.addWidget(label)

        self._combo = QComboBox()
        self._combo.setSizePolicy(QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Fixed)
        self._combo.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToContents)

        if not profiles:
            self._combo.addItem("(未偵測到 Outlook Profile)")
            self._combo.setEnabled(False)
        elif len(profiles) == 1:
            self._combo.addItem(profiles[0])
            self._combo.setEnabled(False)
        else:
            self._combo.addItems(profiles)
            if default_profile and default_profile in profiles:
                self._combo.setCurrentText(default_profile)

        self._combo.currentTextChanged.connect(self._on_changed)
        layout.addWidget(self._combo)

    def _on_changed(self, text: str) -> None:
        if text and not text.startswith("("):
            self.profile_changed.emit(text)

    def selected_profile(self) -> str | None:
        """回傳目前選取的 Profile 名稱，無可用時回傳 None。"""
        if not self._profiles:
            return None
        return self._combo.currentText()

    def set_enabled(self, enabled: bool) -> None:
        """掃描期間停用切換。"""
        if len(self._profiles) > 1:
            self._combo.setEnabled(enabled)

    def profile_exists(self, profile_name: str) -> bool:
        """檢查指定的 Profile 是否存在。"""
        return profile_name in self._profiles

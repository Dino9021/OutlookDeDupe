"""
Outlook Mail Deduplicator
安全偵測並處理 Microsoft Outlook 桌面版中的重複郵件。

啟動方式:
    python main.py
"""

import logging
import os
import sys
from datetime import datetime

try:
    from build_version import APP_VERSION
except Exception:
    # 本地直接執行時 fallback；Build.bat 會在編譯前覆蓋 build_version.py
    APP_VERSION = f"1.0.{datetime.now().strftime('%y.%m.%d.%H.%M')}"

from PySide6.QtCore import Qt, QElapsedTimer
from PySide6.QtGui import QFont, QIcon, QPixmap
from PySide6.QtWidgets import QApplication, QLabel, QVBoxLayout, QWidget


def setup_logging() -> None:
    """設定 Console + File logging。"""
    root_logger = logging.getLogger()
    root_logger.setLevel(logging.DEBUG)

    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setLevel(logging.INFO)
    console_fmt = logging.Formatter(
        "[%(asctime)s,%(msecs)03d] %(levelname)-5s %(name)s: %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )
    console_handler.setFormatter(console_fmt)
    root_logger.addHandler(console_handler)

    try:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        log_dir = "reports"
        os.makedirs(log_dir, exist_ok=True)
        file_handler = logging.FileHandler(
            os.path.join(log_dir, f"{ts}_outlook_dedupe.log"),
            encoding="utf-8", mode="a"
        )
        file_handler.setLevel(logging.DEBUG)
        file_fmt = logging.Formatter(
            "[%(asctime)s,%(msecs)03d] %(levelname)-5s %(name)s (%(filename)s:%(lineno)d): %(message)s",
            datefmt="%Y-%m-%d %H:%M:%S",
        )
        file_handler.setFormatter(file_fmt)
        root_logger.addHandler(file_handler)
    except Exception:
        pass


def _find_img(name: str) -> str:
    """尋找 img 資源檔路徑（支援開發環境與 PyInstaller 打包後）。"""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, "img", name)


def show_splash(app: QApplication) -> QWidget:
    """顯示啟動畫面，回傳 splash widget。"""
    splash = QWidget()
    splash.setWindowFlags(
        Qt.WindowType.FramelessWindowHint
        | Qt.WindowType.WindowStaysOnTopHint
        | Qt.WindowType.SplashScreen
    )
    splash.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)

    layout = QVBoxLayout(splash)
    layout.setContentsMargins(0, 0, 0, 0)
    layout.setAlignment(Qt.AlignmentFlag.AlignCenter)

    splash_path = _find_img("icon_256.png")
    pixmap = QPixmap(splash_path)

    img_label = QLabel()
    img_label.setPixmap(pixmap)
    img_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
    layout.addWidget(img_label)

    text_label = QLabel(f"Outlook Mail Deduplicator v{APP_VERSION} Loading...")
    text_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
    text_label.setFont(QFont("Segoe UI", 14, QFont.Weight.Bold))
    text_label.setStyleSheet("color: #2c5282; margin-top: 12px;")
    layout.addWidget(text_label)

    splash.adjustSize()
    # 置中螢幕
    screen = app.primaryScreen().geometry()
    splash.move(
        (screen.width() - splash.width()) // 2,
        (screen.height() - splash.height()) // 2,
    )
    splash.show()
    app.processEvents()
    return splash


def main() -> None:
    setup_logging()
    logger = logging.getLogger(__name__)
    logger.info("=== Outlook Mail Deduplicator v%s 啟動 ===", APP_VERSION)

    app = QApplication(sys.argv)
    app.setApplicationName(f"Outlook Mail Deduplicator v{APP_VERSION}")
    app.setStyle("Fusion")

    # 設定應用程式圖示
    icon_path = _find_img("icon_256.png")
    if os.path.exists(icon_path):
        app.setWindowIcon(QIcon(icon_path))

    # 顯示啟動畫面（至少顯示 5 秒）
    splash = show_splash(app)
    timer = QElapsedTimer()
    timer.start()

    # 載入主視窗（此處耗時：匯入模組 + 列舉 Profile）
    from gui.main_window import MainWindow
    window = MainWindow()

    # 等待至少 5 秒
    SPLASH_MIN_MS = 5000
    while timer.elapsed() < SPLASH_MIN_MS:
        app.processEvents()

    # 關閉啟動畫面，顯示主視窗
    splash.close()
    window.show()

    exit_code = app.exec()
    logger.info("=== Outlook Mail Deduplicator v%s 結束 (code=%d) ===", APP_VERSION, exit_code)
    sys.exit(exit_code)


if __name__ == "__main__":
    main()

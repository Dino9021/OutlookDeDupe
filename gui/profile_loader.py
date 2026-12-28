"""
profile_loader.py
在背景 QThread 中初始化 Outlook COM Session 並載入資料夾結構，
避免在 UI 執行緒中阻塞。每完成一個 Store 即時回報進度。
"""

import logging
import time
from typing import Any, List

import pythoncom
import win32com.client
from PySide6.QtCore import QThread, Signal

from core.folder_walker import StoreNode, walk_stores, count_sub_folders, DUPLICATES_PREFIX

logger = logging.getLogger(__name__)


class ProfileLoaderThread(QThread):
    """
    背景執行緒：以指定 Profile 初始化 COM，逐一載入 Store/Folder 結構。
    每完成一個 Store 就透過 Signal 即時回報。
    """

    finished_loading = Signal(list, str)
    log_message = Signal(str)

    def __init__(self, profile_name: str, parent=None):
        super().__init__(parent)
        self._profile_name = profile_name

    def run(self) -> None:
        pythoncom.CoInitialize()
        try:
            self._run_impl()
        except Exception as exc:
            logger.exception("ProfileLoaderThread error")
            self.finished_loading.emit([], f"COM 初始化失敗: {exc}")
        finally:
            pythoncom.CoUninitialize()

    def _run_impl(self) -> None:
        t0 = time.perf_counter()
        self.log_message.emit(f"[INFO] 正在載入 Profile (Profile: {self._profile_name})...")

        outlook = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")
        namespace.Logon(self._profile_name, "", False, False)

        elapsed = time.perf_counter() - t0
        self.log_message.emit(f"[INFO] COM 連線成功 ({elapsed:.1f}s)，正在列舉帳號...")

        try:
            store_count = namespace.Stores.Count
            self.log_message.emit(f"[INFO] 偵測到 {store_count} 個帳號/Store")

            raw_stores: list[Any] = []
            for i in range(1, store_count + 1):
                try:
                    raw_stores.append(namespace.Stores.Item(i))
                except Exception as exc:
                    self.log_message.emit(f"[WARN] 無法存取 Store #{i}: {exc}")

            stores: List[StoreNode] = []
            for idx, store in enumerate(raw_stores):
                ts = time.perf_counter()
                store_name = ""
                try:
                    store_name = store.DisplayName
                    self.log_message.emit(f"[INFO] 載入帳號 ({idx+1}/{len(raw_stores)}): {store_name}...")

                    store_id = store.StoreID
                    root_folder = store.GetRootFolder()
                    from core.folder_walker import _walk_folder
                    children = _walk_folder(root_folder, store_id)

                    store_node = StoreNode(
                        display_name=store_name,
                        store_id=store_id,
                        root_folder_entry_id=root_folder.EntryID,
                        children=children,
                    )
                    stores.append(store_node)

                    root_count = len(children)
                    sub_count = count_sub_folders(children)
                    te = time.perf_counter() - ts
                    self.log_message.emit(
                        f"[INFO]   {store_name}: {root_count} 個根資料夾, "
                        f"{sub_count} 個子資料夾 ({te:.1f}s)"
                    )
                except Exception as exc:
                    te = time.perf_counter() - ts
                    self.log_message.emit(
                        f"[WARN] 帳號 '{store_name}' 載入失敗 ({te:.1f}s): {exc}"
                    )

            total_elapsed = time.perf_counter() - t0
            self.log_message.emit(
                f"[INFO] 全部載入完成: {len(stores)} 個帳號 (總計 {total_elapsed:.1f}s)"
            )
            self.finished_loading.emit(stores, "")
        except Exception as exc:
            logger.exception("Error walking stores")
            self.finished_loading.emit([], f"載入資料夾失敗: {exc}")
        finally:
            try:
                namespace.Logoff()
            except Exception:
                pass

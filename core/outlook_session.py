"""
outlook_session.py
管理 Outlook COM Session 的生命週期。
負責以指定 Profile 初始化 MAPI Namespace，以及安全登出。
"""

import logging
from typing import Any

import pythoncom
import win32com.client

logger = logging.getLogger(__name__)


class OutlookSession:
    """
    封裝 Outlook COM Application 與 MAPI Namespace 的生命週期。

    使用方式::

        session = OutlookSession()
        session.logon("MyProfile")
        ns = session.namespace   # MAPI Namespace
        ...
        session.logoff()

    每個執行緒必須建立自己的 OutlookSession（COM apartment-threaded 限制）。
    """

    def __init__(self) -> None:
        self._app: Any | None = None
        self._namespace: Any | None = None
        self._logged_on = False

    def logon(self, profile_name: str) -> None:
        """
        以指定 Profile 建立 COM Session 並登入 MAPI。
        必須在目標執行緒中呼叫（該執行緒需先 CoInitialize）。
        """
        if self._logged_on:
            raise RuntimeError("Session already logged on. Call logoff() first.")

        pythoncom.CoInitialize()
        try:
            self._app = win32com.client.Dispatch("Outlook.Application")
            self._namespace = self._app.GetNamespace("MAPI")
            # Logon 參數: Profile, Password, ShowDialog, NewSession
            self._namespace.Logon(profile_name, "", False, False)
            self._logged_on = True
            logger.info("Outlook COM session logged on with profile: %s", profile_name)
        except Exception:
            self._cleanup()
            raise

    @property
    def namespace(self) -> Any:
        """回傳 MAPI Namespace COM 物件。"""
        if not self._logged_on or self._namespace is None:
            raise RuntimeError("Not logged on. Call logon() first.")
        return self._namespace

    @property
    def application(self) -> Any:
        """回傳 Outlook.Application COM 物件。"""
        if self._app is None:
            raise RuntimeError("Not logged on. Call logon() first.")
        return self._app

    def logoff(self) -> None:
        """安全登出並釋放所有 COM 參照。"""
        if self._logged_on and self._namespace is not None:
            try:
                self._namespace.Logoff()
                logger.info("Outlook COM session logged off.")
            except Exception as exc:
                logger.warning("Error during Logoff: %s", exc)
        self._cleanup()

    def _cleanup(self) -> None:
        """釋放 COM 參照與反初始化。"""
        self._namespace = None
        self._app = None
        self._logged_on = False
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass

    def __enter__(self) -> "OutlookSession":
        return self

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> None:
        self.logoff()

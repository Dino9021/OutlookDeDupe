"""
outlook_profile.py
列舉本機 Windows Registry 中的 Outlook Profile 名稱。
不依賴 COM，可在 Outlook Session 初始化前使用。
"""

import winreg
import logging
from typing import List

logger = logging.getLogger(__name__)

# Office 版本號由新到舊搜尋
_OFFICE_VERSIONS = ["16.0", "15.0", "14.0"]
_REG_PATH_TEMPLATE = r"Software\Microsoft\Office\{version}\Outlook\Profiles"


def enumerate_profiles() -> List[str]:
    """
    從 HKCU Registry 列舉所有 Outlook Profile 名稱。
    回傳名稱清單（可能為空）。
    """
    for version in _OFFICE_VERSIONS:
        reg_path = _REG_PATH_TEMPLATE.format(version=version)
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, reg_path) as key:
                profiles: List[str] = []
                index = 0
                while True:
                    try:
                        name = winreg.EnumKey(key, index)
                        profiles.append(name)
                        index += 1
                    except OSError:
                        break
                if profiles:
                    logger.info(
                        "Found %d profile(s) under Office %s: %s",
                        len(profiles), version, profiles,
                    )
                    return profiles
        except FileNotFoundError:
            logger.debug("Registry path not found for Office %s", version)
            continue
        except OSError as exc:
            logger.warning("Registry access error for Office %s: %s", version, exc)
            continue

    logger.warning("No Outlook profiles found in any Office version registry key.")
    return []


def get_default_profile() -> str | None:
    """
    嘗試從 Registry 讀取預設 Profile 名稱。
    回傳預設 Profile 名稱或 None。
    """
    for version in _OFFICE_VERSIONS:
        reg_path = rf"Software\Microsoft\Office\{version}\Outlook"
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, reg_path) as key:
                value, _ = winreg.QueryValueEx(key, "DefaultProfile")
                if value:
                    logger.info("Default profile for Office %s: %s", version, value)
                    return value
        except (FileNotFoundError, OSError):
            continue
    return None

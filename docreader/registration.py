"""Register / unregister Doc Reader as a handler for Word file types.

Everything is written under HKEY_CURRENT_USER (no admin rights needed) and is
purely additive: existing associations are not overwritten.  Windows 10/11
protects the "default app" choice, so the final "Always use this app" step is
done by the user (Open with... or Settings > Default apps).
"""

from __future__ import annotations

import ctypes
import os
import sys
import winreg

from . import APP_ID, APP_NAME, EXE_NAME
from .loaders import WORD_EXTENSIONS

PROGID = f"{APP_ID}.Document"
CAPABILITIES_PATH = rf"Software\{APP_ID}\Capabilities"
CLASSES = r"Software\Classes"

_HKCU = winreg.HKEY_CURRENT_USER


def _exe_path() -> str:
    return os.path.abspath(sys.executable)


def _set(path: str, name: str | None, value: str) -> None:
    with winreg.CreateKeyEx(_HKCU, path, 0, winreg.KEY_WRITE) as key:
        winreg.SetValueEx(key, name, 0, winreg.REG_SZ, value)


def _delete_tree(path: str) -> None:
    try:
        with winreg.OpenKey(_HKCU, path, 0, winreg.KEY_ALL_ACCESS) as key:
            while True:
                try:
                    child = winreg.EnumKey(key, 0)
                except OSError:
                    break
                _delete_tree(rf"{path}\{child}")
        winreg.DeleteKey(_HKCU, path)
    except FileNotFoundError:
        pass


def _delete_value(path: str, name: str) -> None:
    try:
        with winreg.OpenKey(_HKCU, path, 0, winreg.KEY_SET_VALUE) as key:
            winreg.DeleteValue(key, name)
    except FileNotFoundError:
        pass


def _notify_shell() -> None:
    SHCNE_ASSOCCHANGED = 0x08000000
    SHCNF_IDLIST = 0x0000
    ctypes.windll.shell32.SHChangeNotify(SHCNE_ASSOCCHANGED, SHCNF_IDLIST, None, None)


def register(exe: str | None = None) -> None:
    exe = exe or _exe_path()
    command = f'"{exe}" "%1"'
    icon = f'"{exe}",0'

    # 1. Our ProgID: how to open a document.
    _set(rf"{CLASSES}\{PROGID}", None, f"Word Document ({APP_NAME})")
    _set(rf"{CLASSES}\{PROGID}\DefaultIcon", None, icon)
    _set(rf"{CLASSES}\{PROGID}\shell\open\command", None, command)

    # 2. Application entry: makes it show up nicely in "Open with".
    app_key = rf"{CLASSES}\Applications\{EXE_NAME}"
    _set(app_key, "FriendlyAppName", APP_NAME)
    _set(rf"{app_key}\DefaultIcon", None, icon)
    _set(rf"{app_key}\shell\open\command", None, command)

    # 3. Capabilities: makes it show up in Settings > Default apps.
    _set(CAPABILITIES_PATH, "ApplicationName", APP_NAME)
    _set(CAPABILITIES_PATH, "ApplicationDescription", "Simple viewer for Microsoft Word documents")
    _set(CAPABILITIES_PATH, "ApplicationIcon", icon)
    _set(r"Software\RegisteredApplications", APP_NAME, CAPABILITIES_PATH)

    for ext in WORD_EXTENSIONS:
        _set(rf"{app_key}\SupportedTypes", ext, "")
        _set(rf"{CLASSES}\{ext}\OpenWithProgids", PROGID, "")
        _set(rf"{CAPABILITIES_PATH}\FileAssociations", ext, PROGID)

    _notify_shell()


def unregister() -> None:
    for ext in WORD_EXTENSIONS:
        _delete_value(rf"{CLASSES}\{ext}\OpenWithProgids", PROGID)
    _delete_tree(rf"{CLASSES}\{PROGID}")
    _delete_tree(rf"{CLASSES}\Applications\{EXE_NAME}")
    _delete_value(r"Software\RegisteredApplications", APP_NAME)
    _delete_tree(CAPABILITIES_PATH)   # keep Software\DocReader\DocReader (user settings)
    _notify_shell()


def is_registered() -> bool:
    try:
        with winreg.OpenKey(_HKCU, rf"{CLASSES}\{PROGID}\shell\open\command") as key:
            value, _ = winreg.QueryValueEx(key, None)
        return _exe_path().lower() in value.lower()
    except OSError:
        return False


def open_default_apps_settings() -> None:
    """Open Settings on Doc Reader's own 'Default apps' page."""
    from urllib.parse import quote

    os.startfile(f"ms-settings:defaultapps?registeredAppUser={quote(APP_NAME)}")

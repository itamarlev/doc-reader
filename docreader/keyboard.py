"""Keyboard-language button: shows the current Windows keyboard language and
switches to the next installed one (like Alt+Shift), or to one picked from
its list."""

from __future__ import annotations

import ctypes
import sys
from ctypes import wintypes

from PySide6.QtCore import QLocale, QTimer
from PySide6.QtGui import QGuiApplication
from PySide6.QtWidgets import QMenu, QToolButton

from .i18n import tr

HKL = ctypes.c_void_p

if sys.platform == "win32":
    _user32 = ctypes.WinDLL("user32")
    _kernel32 = ctypes.WinDLL("kernel32")
    _user32.GetKeyboardLayoutList.argtypes = [ctypes.c_int, ctypes.POINTER(HKL)]
    _user32.GetKeyboardLayoutList.restype = ctypes.c_int
    _user32.GetKeyboardLayout.argtypes = [wintypes.DWORD]
    _user32.GetKeyboardLayout.restype = HKL
    _user32.ActivateKeyboardLayout.argtypes = [HKL, wintypes.UINT]
    _user32.ActivateKeyboardLayout.restype = HKL
    _kernel32.LCIDToLocaleName.argtypes = [wintypes.DWORD, wintypes.LPWSTR, ctypes.c_int, wintypes.DWORD]
    _kernel32.LCIDToLocaleName.restype = ctypes.c_int
else:  # pragma: no cover - Windows-only feature
    _user32 = _kernel32 = None


def layouts() -> list[int]:
    if _user32 is None:
        return []
    n = _user32.GetKeyboardLayoutList(0, None)
    if n <= 0:
        return []
    arr = (HKL * n)()
    n = _user32.GetKeyboardLayoutList(n, arr)
    return [int(h or 0) for h in arr[:n]]


def current() -> int:
    return int(_user32.GetKeyboardLayout(0) or 0) if _user32 else 0


def activate(hkl: int) -> None:
    if _user32:
        _user32.ActivateKeyboardLayout(HKL(hkl), 0)


def locale_tag(hkl: int) -> str:
    if _kernel32 is None:
        return ""
    buf = ctypes.create_unicode_buffer(85)
    if _kernel32.LCIDToLocaleName(hkl & 0xFFFF, buf, 85, 0):
        return buf.value
    return ""


def language_name(hkl: int) -> str:
    tag = locale_tag(hkl)
    if not tag:
        return f"{hkl & 0xFFFF:04X}"
    loc = QLocale(tag.split("-")[0])
    if loc.language() == QLocale.English:      # Qt says "American English"
        return "English"
    name = loc.nativeLanguageName()
    return (name[:1].upper() + name[1:]) if name else tag


class KeyboardButton(QToolButton):
    """Click: next keyboard language.  Arrow: pick one."""

    def __init__(self, parent=None, after_switch=None):
        super().__init__(parent)
        self._after = after_switch
        self.setPopupMode(QToolButton.MenuButtonPopup)
        self.setAutoRaise(True)
        menu = QMenu(self)
        menu.aboutToShow.connect(self._fill_menu)
        self.setMenu(menu)
        self.clicked.connect(self.next_layout)
        QGuiApplication.inputMethod().localeChanged.connect(self.refresh)
        # Alt+Shift / Win+Space don't always reach Qt as a locale change, so
        # look again now and then while the button is on screen.
        self._timer = QTimer(self)
        self._timer.setInterval(600)
        self._timer.timeout.connect(self.refresh)
        self.refresh()

    @staticmethod
    def usable() -> bool:
        return len(layouts()) > 1

    def showEvent(self, event):
        super().showEvent(event)
        self.refresh()
        self._timer.start()

    def hideEvent(self, event):
        super().hideEvent(event)
        self._timer.stop()

    def refresh(self):
        name = language_name(current())
        if self.text() != name:
            self.setText(name)
            self.setToolTip(tr("Keyboard language: {name}. Click to switch, or pick from the list.",
                               name=name))

    def _switch(self, hkl: int):
        activate(hkl)
        self.refresh()
        if self._after:
            self._after()

    def next_layout(self):
        all_ = layouts()
        if len(all_) < 2:
            return
        cur = current()
        i = all_.index(cur) if cur in all_ else -1
        self._switch(all_[(i + 1) % len(all_)])

    def _fill_menu(self):
        menu = self.menu()
        menu.clear()
        cur = current()
        for hkl in layouts():
            act = menu.addAction(language_name(hkl))
            act.setCheckable(True)
            act.setChecked(hkl == cur)
            act.triggered.connect(lambda _=False, h=hkl: self._switch(h))

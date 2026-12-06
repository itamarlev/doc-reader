"""Spell checking with the Windows spell checker (Hebrew and English).

Windows (8 and later) ships spell checkers for the languages installed on the
computer; this module talks to them through COM.  Each language's checker
flags every word of the other language, so the text is split by script and
each word goes to its own checker.  Results are cached per word.

Everything here is best-effort: if COM or a dictionary is missing,
get_service() returns None (or a service without that language) and the
editor simply shows no squiggles.
"""

from __future__ import annotations

import re
import sys

_WORD = re.compile(r"[^\W\d_](?:[^\W\d_]|[֑-ׇ]|['’\"׳״](?=[^\W\d_]))*")
_CHUNK = re.compile(r"\S+")
_NIQQUD = re.compile(r"[֑-ׇ]")
_SUSPICIOUS = ("@", "://", "www.", "\\", "/")

_service = None
_tried = False


def _script(word: str) -> str | None:
    if any("א" <= ch <= "ת" for ch in word):
        if any(ch.isascii() and ch.isalpha() for ch in word) or _NIQQUD.search(word):
            return None              # mixed, or pointed text: leave it alone
        return "he"
    if all(ch < "ɐ" for ch in word):
        return "en"
    return None


def words(text: str):
    """(start, length, word, lang) for each word worth checking."""
    out = []
    for chunk in _CHUNK.finditer(text):
        c = chunk.group()
        if any(s in c for s in _SUSPICIOUS):          # links, e-mail, paths
            continue
        for m in _WORD.finditer(c):
            w = m.group()
            if len(w) < 2:
                continue
            s, e = m.start(), m.end()
            if (s > 0 and c[s - 1].isdigit()) or (e < len(c) and c[e].isdigit()):
                continue
            lang = _script(w)
            if lang:
                out.append((chunk.start() + s, e - s, w, lang))
    return out


class SpellService:
    def __init__(self, factory, ifaces):
        self._ifaces = ifaces
        self.checkers = {}
        for lang, tags in (("he", ["he-IL"]), ("en", _english_tags())):
            for tag in tags:
                try:
                    if factory.IsSupported(tag):
                        self.checkers[lang] = factory.CreateSpellChecker(tag)
                        break
                except Exception:
                    continue
        self._bad: dict[tuple[str, str], bool] = {}

    @property
    def available(self) -> bool:
        return bool(self.checkers)

    # -- checking ------------------------------------------------------------
    def _check_words(self, lang: str, todo: list[str]) -> None:
        checker = self.checkers.get(lang)
        if checker is None:
            for w in todo:
                self._bad[(lang, w)] = False
            return
        for i in range(0, len(todo), 400):
            chunk = todo[i:i + 400]
            text = " ".join(chunk)
            owner = []
            for n, w in enumerate(chunk):
                owner.extend([n] * len(w))
                owner.append(-1)
            bad = set()
            try:
                errs = checker.Check(text)
                while True:
                    e = errs.Next()
                    if not e:
                        break
                    start = e.get_StartIndex()
                    if 0 <= start < len(owner) and owner[start] >= 0:
                        bad.add(owner[start])
            except Exception:
                pass
            for n, w in enumerate(chunk):
                self._bad[(lang, w)] = n in bad

    def prefetch(self, text: str) -> None:
        """Check every new word of text in a few large batches."""
        todo: dict[str, dict[str, None]] = {"he": {}, "en": {}}
        for _s, _l, w, lang in words(text):
            if (lang, w) not in self._bad:
                todo[lang][w] = None
        for lang, ws in todo.items():
            if ws:
                self._check_words(lang, list(ws))

    def lookup(self, text: str):
        """Known errors in text, plus the (lang, word) pairs not checked yet."""
        found = words(text)
        pending = [(lang, w) for _s, _l, w, lang in found if (lang, w) not in self._bad]
        errs = [(s, ln) for s, ln, w, lang in found if self._bad.get((lang, w))]
        return errs, pending

    def check_pairs(self, pairs) -> None:
        todo: dict[str, list[str]] = {}
        for lang, w in pairs:
            if (lang, w) not in self._bad:
                todo.setdefault(lang, []).append(w)
        for lang, ws in todo.items():
            self._check_words(lang, ws)

    def errors(self, text: str) -> list[tuple[int, int]]:
        found = words(text)
        if any((lang, w) not in self._bad for _s, _l, w, lang in found):
            self.prefetch(text)
        return [(s, ln) for s, ln, w, lang in found if self._bad.get((lang, w))]

    # -- actions -------------------------------------------------------------
    def suggest(self, word: str, limit: int = 6) -> list[str]:
        lang = _script(word)
        checker = self.checkers.get(lang)
        if checker is None:
            return []
        out = []
        try:
            en = checker.Suggest(word)
            while len(out) < limit:
                s, n = en.Next(1)
                if not n:
                    break
                out.append(s)
        except Exception:
            pass
        return out

    def _apply(self, word: str, method: str) -> None:
        lang = _script(word)
        checker = self.checkers.get(lang)
        if checker is None:
            return
        try:
            getattr(checker, method)(word)
        except Exception:
            pass
        self._bad[(lang, word)] = False

    def ignore(self, word: str) -> None:
        self._apply(word, "Ignore")

    def add(self, word: str) -> None:
        self._apply(word, "Add")


def _english_tags() -> list[str]:
    tags = []
    try:
        from PySide6.QtCore import QLocale
        name = QLocale.system().name()            # e.g. en_GB, he_IL
        if name.startswith("en_"):
            tags.append(name.replace("_", "-"))
    except Exception:
        pass
    return tags + ["en-US", "en-GB"]


def get_service() -> SpellService | None:
    """The shared spell checker, created on first use (after QApplication)."""
    global _service, _tried
    if _tried:
        return _service
    _tried = True
    if sys.platform != "win32":
        return None
    try:
        ifaces = _interfaces()
        import comtypes
        factory = comtypes.CoCreateInstance(ifaces["CLSID"], ifaces["ISpellCheckerFactory"],
                                            comtypes.CLSCTX_INPROC_SERVER)
        service = SpellService(factory, ifaces)
        _service = service if service.available else None
    except Exception:
        _service = None
    return _service


def _interfaces() -> dict:
    from ctypes import HRESULT, POINTER, c_int, c_ulong
    from ctypes.wintypes import BOOL, LPCWSTR, LPWSTR

    from comtypes import COMMETHOD, GUID, IUnknown

    class IEnumString(IUnknown):
        _iid_ = GUID("{00000101-0000-0000-C000-000000000046}")

    IEnumString._methods_ = [
        COMMETHOD([], HRESULT, "Next", (["in"], c_ulong, "celt"),
                  (["out"], POINTER(LPWSTR), "rgelt"), (["out"], POINTER(c_ulong), "fetched")),
        COMMETHOD([], HRESULT, "Skip", (["in"], c_ulong)),
        COMMETHOD([], HRESULT, "Reset"),
        COMMETHOD([], HRESULT, "Clone", (["out"], POINTER(POINTER(IEnumString)))),
    ]

    class ISpellingError(IUnknown):
        _iid_ = GUID("{B7C82D61-FBE8-4B47-9B27-6C0D2E0DE0A3}")
        _methods_ = [
            COMMETHOD([], HRESULT, "get_StartIndex", (["out"], POINTER(c_ulong))),
            COMMETHOD([], HRESULT, "get_Length", (["out"], POINTER(c_ulong))),
            COMMETHOD([], HRESULT, "get_CorrectiveAction", (["out"], POINTER(c_int))),
            COMMETHOD([], HRESULT, "get_Replacement", (["out"], POINTER(LPWSTR))),
        ]

    class IEnumSpellingError(IUnknown):
        _iid_ = GUID("{803E3BD4-2828-4410-8290-418D1D73C762}")
        _methods_ = [COMMETHOD([], HRESULT, "Next", (["out"], POINTER(POINTER(ISpellingError))))]

    class ISpellChecker(IUnknown):
        _iid_ = GUID("{B6FD0B71-E2BC-4653-8D05-F197E412770B}")
        _methods_ = [
            COMMETHOD([], HRESULT, "get_LanguageTag", (["out"], POINTER(LPWSTR))),
            COMMETHOD([], HRESULT, "Check", (["in"], LPCWSTR),
                      (["out"], POINTER(POINTER(IEnumSpellingError)))),
            COMMETHOD([], HRESULT, "Suggest", (["in"], LPCWSTR),
                      (["out"], POINTER(POINTER(IEnumString)))),
            COMMETHOD([], HRESULT, "Add", (["in"], LPCWSTR)),
            COMMETHOD([], HRESULT, "Ignore", (["in"], LPCWSTR)),
        ]

    class ISpellCheckerFactory(IUnknown):
        _iid_ = GUID("{8E018A9D-2415-4677-BF08-794EA61F94BB}")
        _methods_ = [
            COMMETHOD([], HRESULT, "get_SupportedLanguages", (["out"], POINTER(POINTER(IEnumString)))),
            COMMETHOD([], HRESULT, "IsSupported", (["in"], LPCWSTR), (["out"], POINTER(BOOL))),
            COMMETHOD([], HRESULT, "CreateSpellChecker", (["in"], LPCWSTR),
                      (["out"], POINTER(POINTER(ISpellChecker)))),
        ]

    return {"CLSID": GUID("{7AB36653-1796-484B-BDFA-E74F1DB7C1DC}"),
            "ISpellCheckerFactory": ISpellCheckerFactory}

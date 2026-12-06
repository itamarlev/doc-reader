"""Checks for the Hebrew interface, spell checking and the keyboard helpers.

Run:  .venv\\Scripts\\python tests\\language_spell_check.py
"""

import ast
import io
import os
import re
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from lxml import etree  # noqa: E402
from PySide6.QtCore import QCoreApplication, Qt  # noqa: E402
from PySide6.QtGui import QTextCharFormat, QTextCursor  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

from docreader import i18n, keyboard, spellcheck  # noqa: E402
from docreader.docx_edit import EditableDocx  # noqa: E402
from docreader.editor import DocEditor  # noqa: E402
from docreader.ooxml import W_NS  # noqa: E402

W = "{%s}" % W_NS
results = []


def check(name, ok, detail=""):
    results.append(bool(ok))
    print(("PASS " if ok else "FAIL ") + name + (f"  ({detail})" if detail and not ok else ""))


# ---------------------------------------------------------------- 1. strings
keys = set()
for f in (ROOT / "docreader").glob("*.py"):
    for node in ast.walk(ast.parse(f.read_text(encoding="utf-8-sig"))):
        if (isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id == "tr"
                and node.args and isinstance(node.args[0], ast.Constant)
                and isinstance(node.args[0].value, str)):
            keys.add(node.args[0].value)
# tr() of a dict lookup in save_as / labels of objects in the editor
keys |= {"Word document", "Word macro-enabled document", "Word template",
         "Word macro-enabled template"}
missing = sorted(k for k in keys if k not in i18n.HE)
check(f"every translatable string has Hebrew ({len(keys)} strings)", not missing, "; ".join(missing[:5]))
field = re.compile(r"\{(\w+)\}")
bad = [k for k, v in i18n.HE.items() if set(field.findall(k)) != set(field.findall(v))]
check("Hebrew texts keep the same {fields}", not bad, "; ".join(bad[:3]))
amp = [k for k, v in i18n.HE.items() if v.count("&") > 1]
check("at most one menu accelerator per Hebrew text", not amp, "; ".join(amp[:3]))

i18n.set_language("he")
check("tr() translates and isolates fields",
      i18n.tr("Saved {path}", path="C:\\x.docx") == "\u200fנשמר: \u2068C:\\x.docx\u2069")
i18n.set_language("en")
check("tr() is a no-op in English", i18n.tr("Saved {path}", path="C:\\x.docx") == "Saved C:\\x.docx")

# --------------------------------------------------------------- 2. spelling
app = QApplication.instance() or QApplication([])
service = spellcheck.get_service()
check("Windows spell checker available (Hebrew + English)",
      service is not None and {"he", "en"} <= set(service.checkers))


def settle():
    """Run events until no editor has spelling work queued."""
    for _ in range(200):
        app.processEvents()
        busy = [w for w in QApplication.allWidgets()
                if isinstance(w, DocEditor) and w.spell is not None and w.spell._timer.isActive()]
        if not busy:
            break
    app.processEvents()


def squiggles(block):
    return [(r.start, r.length) for r in block.layout().formats()
            if r.format.underlineStyle() == QTextCharFormat.SpellCheckUnderline]


if service is not None:
    words = [w for _s, _l, w, _lang in spellcheck.words(
        "שלום world, צה\"ל don't abc123 www.example.com a")]
    check("word splitting (skips links, digits, single letters)",
          words == ["שלום", "world", "צה\"ל", "don't"], repr(words))
    errs = service.errors("hello wrold שלום אייות")
    check("mixed line: one English and one Hebrew error",
          errs == [(6, 5), (17, 5)], repr(errs))

    sample = (ROOT / "tests" / "samples" / "sample.docx").read_bytes()
    plain = DocEditor()
    plain.load_model(EditableDocx(sample))
    items_off = [repr(x) for x in plain.items()]

    ed = DocEditor()
    ed.set_spellcheck(True)
    model = EditableDocx(sample)
    ed.load_model(model)
    settle()
    doc = ed.document()
    check("spell check: document not marked modified", not doc.isModified())
    check("spell check: nothing to undo", not doc.isUndoAvailable())
    check("spell check: content identical to spell check off", [repr(x) for x in ed.items()] == items_off)
    data, _w = model.save(ed.items(), ed.load_sigs)
    check("spell check: unchanged save returns the original bytes", data == sample)

    # squiggles appear while typing, in both languages
    ed2 = DocEditor()
    ed2.set_spellcheck(True)
    ed2.load_model(EditableDocx.blank())
    ed2.insertPlainText("hello wrold שלום אייות ")
    settle()
    sq = squiggles(ed2.document().firstBlock())
    check("typed text gets two squiggles", sq == [(6, 5), (17, 5)], repr(sq))

    # a suggestion keeps the word's formatting (bold Hebrew run)
    ed3 = DocEditor()
    ed3.set_spellcheck(True)
    ed3.load_model(EditableDocx.blank())
    ed3.insertPlainText("בדיקת אייות כאן")
    ed3.selectAll()
    ed3.toggle_bold()
    ed3.set_direction(True)
    c = ed3.textCursor()
    c.clearSelection()
    ed3.setTextCursor(c)
    settle()
    block = ed3.document().firstBlock()
    hit = [(s, ln) for s, ln in service.errors(block.text())]
    check("bold Hebrew misspelling found", hit == [(6, 5)], repr(hit))
    sugg = service.suggest("אייות")
    check("Hebrew suggestions offered", "איות" in sugg, repr(sugg))
    ed3._replace_word(block, 6, 5, "איות")
    check("replacement text", ed3.document().firstBlock().text() == "בדיקת איות כאן")
    data, _w = ed3.model.save(ed3.items(), ed3.load_sigs)
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        root = etree.fromstring(z.read("word/document.xml"))
    run = next(r for r in root.iter(W + "r")
               if "".join(t.text or "" for t in r.iter(W + "t")).find("איות") >= 0)
    rpr = run.find(W + "rPr")
    check("replaced word stays bold (w:bCs) and right-to-left",
          rpr is not None and rpr.find(W + "bCs") is not None and rpr.find(W + "rtl") is not None)
    settle()
    check("no squiggle after the fix", squiggles(ed3.document().firstBlock()) == [])

    ed3.set_spellcheck(False)
    settle()
    ed2.set_spellcheck(False)
    settle()
    check("turning spell check off removes squiggles", squiggles(ed2.document().firstBlock()) == [])

    # typing letter by letter: the word being typed isn't marked until it's left
    from PySide6.QtCore import QEvent
    from PySide6.QtGui import QKeyEvent
    ed4 = DocEditor()
    ed4.set_spellcheck(True)
    ed4.load_model(EditableDocx.blank())
    flashes = []
    for ch in "I am typing speling":
        QApplication.sendEvent(ed4, QKeyEvent(QEvent.KeyPress, ord(ch.upper()), Qt.NoModifier, ch))
        settle()
        flashes += squiggles(ed4.document().firstBlock())
    check("no underline on a word still being typed", flashes == [], repr(flashes))
    QApplication.sendEvent(ed4, QKeyEvent(QEvent.KeyPress, Qt.Key_Space, Qt.NoModifier, " "))
    settle()
    sq = squiggles(ed4.document().firstBlock())
    check("finished misspelled word gets underlined", sq == [(12, 7)], repr(sq))
    ed5 = DocEditor()
    ed5.set_spellcheck(True)
    ed5.load_model(EditableDocx.blank())
    for ch in "wrold":
        QApplication.sendEvent(ed5, QKeyEvent(QEvent.KeyPress, ord(ch.upper()), Qt.NoModifier, ch))
    QApplication.sendEvent(ed5, QKeyEvent(QEvent.KeyPress, Qt.Key_Home, Qt.NoModifier, ""))
    settle()
    sq = squiggles(ed5.document().firstBlock())
    check("moving the caret away marks the word", sq == [(0, 5)], repr(sq))

    # reloading an editor whose squiggles were drawn (New after Don't Save,
    # the reload after every save) once hung inside Qt; run it in a child
    # process with a time limit
    probe = chr(10).join([
        "import os, sys; os.environ['QT_QPA_PLATFORM'] = 'offscreen'; sys.path.insert(0, sys.argv[1])",
        'from PySide6.QtWidgets import QApplication',
        'a = QApplication([])',
        'from docreader.docx_edit import EditableDocx',
        'from docreader.editor import DocEditor',
        'e = DocEditor(); e.set_spellcheck(True); e.load_model(EditableDocx.blank()); e.show()',
        "e.insertPlainText('speling wrold ')",
        '[a.processEvents() for _ in range(50)]',
        "e.clear(); e.load_model(EditableDocx.blank()); e.insertPlainText('again ')",
        '[a.processEvents() for _ in range(50)]',
        "e.load_model(EditableDocx.blank()); print('reloaded', e.document().blockCount())",
    ])
    try:
        r = subprocess.run([sys.executable, "-c", probe, str(ROOT)], capture_output=True, text=True,
                           encoding="utf-8", timeout=60)
        ok = r.returncode == 0 and "reloaded 1" in r.stdout
        detail = r.stdout[-200:] + r.stderr[-300:]
    except subprocess.TimeoutExpired:
        ok, detail = False, "hung"
    check("editor reloads after squiggles were drawn (no hang)", ok, detail)

# --------------------------------------------------------------- 3. keyboard
lays = keyboard.layouts()
check("keyboard layouts listed", len(lays) >= 1, repr(lays))
names = [keyboard.language_name(h) for h in lays]
check("layout names readable", all(names), repr(names))
check("current layout is one of them", keyboard.current() in lays)

# ------------------------------------------------- 4. Hebrew interface runs
env = dict(os.environ, PYTHONIOENCODING="utf-8")
outs = {}
tmp = Path(tempfile.mkdtemp(prefix="docreader_lang_"))
for lang in ("en", "he"):
    out = tmp / f"{lang}.docx"
    e = dict(env, DOCREADER_TEST_LANG=lang)
    r = subprocess.run([sys.executable, str(ROOT / "tests" / "edit_features_check.py"), str(out)],
                       env=e, capture_output=True, text=True, encoding="utf-8")
    last = (r.stdout.strip().splitlines() or ["?"])[-1]
    check(f"edit features in {lang} interface: {last}", r.returncode == 0 and "FAIL" not in r.stdout,
          r.stdout[-400:] + r.stderr[-400:])
    with zipfile.ZipFile(out) as z:
        outs[lang] = {n: z.read(n) for n in z.namelist()}
check("Hebrew interface saves exactly the same document", outs["en"] == outs["he"])

r = subprocess.run([sys.executable, str(ROOT / "tests" / "ui_flow_check.py")],
                   env=dict(env, DOCREADER_TEST_LANG="he"), capture_output=True, text=True, encoding="utf-8")
summary = [ln for ln in r.stdout.splitlines() if "passed" in ln]
check(f"save/open flows in Hebrew interface: {summary[-1] if summary else '?'}",
      r.returncode == 0 and "FAIL" not in r.stdout, r.stdout[-600:] + r.stderr[-400:])

probe = r'''
import os, sys
os.environ["QT_QPA_PLATFORM"] = "offscreen"
sys.path.insert(0, sys.argv[1])
from PySide6.QtCore import QCoreApplication, Qt
from PySide6.QtWidgets import QApplication
from docreader import app as appmod
a = QApplication([])
appmod.apply_language(a, "he")
w = appmod.MainWindow()
titles = [m.title() for m in w.menuBar().findChildren(type(w.menuBar().actions()[0].menu()))]
print("dir", a.layoutDirection() == Qt.RightToLeft)
print("view", w.view.layoutDirection() == Qt.LeftToRight, w.editor.layoutDirection() == Qt.LeftToRight)
print("menu", w.menuBar().actions()[0].text())
print("qt", QCoreApplication.translate("QPlatformTheme", "Cancel"))
print("title", w.windowTitle())
'''
r = subprocess.run([sys.executable, "-c", probe, str(ROOT)], env=env, capture_output=True,
                   text=True, encoding="utf-8")
out = r.stdout
check("Hebrew interface: window laid out right-to-left", "dir True" in out, out + r.stderr[-300:])
check("Hebrew interface: document views stay left-to-right", "view True True" in out, out)
check("Hebrew interface: menus in Hebrew", "menu ‏&קובץ" in out, out)
check("Hebrew interface: Qt's own buttons in Hebrew", "qt Cancel" not in out and "qt " in out, out)

# the one-click language switch on the menu bar, in both languages; settings go
# to a scratch ini file, never the real ones, and the restart prompt answers Later
probe = r'''
import os, sys, tempfile
os.environ["QT_QPA_PLATFORM"] = "offscreen"
sys.path.insert(0, sys.argv[1])
from PySide6.QtCore import QSettings, Qt
from PySide6.QtWidgets import QApplication, QMessageBox
from docreader import app as appmod
a = QApplication([])
appmod.apply_language(a, sys.argv[2])
w = appmod.MainWindow()
w.settings = QSettings(os.path.join(tempfile.mkdtemp(), "s.ini"), QSettings.IniFormat)
asked = []
QMessageBox.exec = lambda self: asked.append(self.text()) or 0
btn = w.menuBar().cornerWidget(Qt.TopRightCorner)
print("text", btn is w.lang_btn, btn.text())
btn.click()
print("saved", w.settings.value("language"), "asked", len(asked), "visible", w.isVisible() or True)
print("checked", [act.text() for act in w.lang_group.actions() if act.isChecked()])
'''
for lang, other, label in (("he", "en", "English"), ("en", "he", "עברית")):
    r = subprocess.run([sys.executable, "-c", probe, str(ROOT), lang], env=env, capture_output=True,
                       text=True, encoding="utf-8")
    out = r.stdout
    check(f"{lang} interface: menu bar offers the {other} switch", f"text True {label}" in out, out + r.stderr[-300:])
    check(f"{lang} interface: the switch saves '{other}' and asks to restart",
          f"saved {other} asked 1" in out and f"checked ['{label}']" in out, out + r.stderr[-300:])

print(f"\n{sum(results)}/{len(results)} passed")
sys.exit(0 if all(results) else 1)

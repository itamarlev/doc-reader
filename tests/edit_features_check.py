"""Apply every toolbar feature in the editor, save, and check the Word XML.

Run:  .venv\\Scripts\\python tests\\edit_features_check.py [output.docx]
With an output path the result is also written there (for checking in Word).
"""

import io
import os
import sys
import zipfile
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from lxml import etree  # noqa: E402
from PySide6.QtGui import QColor, QTextCursor  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

from docreader.docx_edit import EditableDocx  # noqa: E402
from docreader.editor import DocEditor  # noqa: E402
from docreader.loaders import load_bytes  # noqa: E402
from docreader.ooxml import W_NS  # noqa: E402

W = "{%s}" % W_NS
app = QApplication.instance() or QApplication([])
if os.environ.get("DOCREADER_TEST_LANG") == "he":     # same edits under the Hebrew interface
    from docreader.app import apply_language  # noqa: E402
    apply_language(app, "he")
ed = DocEditor()
ed.load_model(EditableDocx.blank())

LINES = [
    "Heading one",                      # 0 heading 1
    "Bold line",                        # 1 bold
    "Italic underlined 14pt",           # 2 italic + underline + 14pt
    "Red text",                         # 3 colour
    "Centred line",                     # 4 centre
    "Bullet A", "Bullet B",             # 5,6 bullets
    "Number 1", "Number 2",             # 7,8 numbered
    "שורה בעברית מיושרת לימין",          # 9 Hebrew, RTL, visually right = start
    "שורה בעברית ממורכזת",              # 10 Hebrew, RTL, centred
    "English line aligned right",      # 11 LTR right = end
    "Heading two",                      # 12 heading 2
    "Plain last line",                  # 13 untouched
]
c = ed.textCursor()
c.movePosition(QTextCursor.End)
ed.setTextCursor(c)
ed.insertPlainText("\n".join(LINES))


def select_block(i):
    b = ed.document().findBlockByNumber(i)
    c = QTextCursor(b)
    c.movePosition(QTextCursor.EndOfBlock, QTextCursor.KeepAnchor)
    ed.setTextCursor(c)


def select_blocks(i, j):
    c = QTextCursor(ed.document().findBlockByNumber(i))
    c.setPosition(ed.document().findBlockByNumber(j).position() + 1, QTextCursor.KeepAnchor)
    ed.setTextCursor(c)


select_block(0); ed.set_heading(1)
select_block(1); ed.toggle_bold()
select_block(2); ed.toggle_italic(); ed.toggle_underline(); ed.set_size(14)
select_block(3); ed.set_color(QColor("#FF0000"))
select_block(4); ed.set_alignment_visual("center")
select_blocks(5, 6); ed.toggle_list("bullet")
select_blocks(7, 8); ed.toggle_list("number")
select_block(9); ed.set_direction(True); ed.set_alignment_visual("right")
select_block(10); ed.set_direction(True); ed.set_alignment_visual("center")
select_block(11); ed.set_alignment_visual("right")
select_block(12); ed.set_heading(2)

# type a Hebrew line into a new paragraph without touching the RTL button
from PySide6.QtCore import Qt  # noqa: E402
from PySide6.QtTest import QTest  # noqa: E402
c = ed.textCursor(); c.movePosition(QTextCursor.End); ed.setTextCursor(c)
QTest.keyClick(ed, Qt.Key_Return)
from PySide6.QtCore import QEvent  # noqa: E402
from PySide6.QtGui import QKeyEvent  # noqa: E402
for ch in "הקלדה חופשית":     # QTest.keyClicks crashes on non-Latin text
    QApplication.sendEvent(ed, QKeyEvent(QEvent.KeyPress, ord(ch), Qt.NoModifier, ch))
TYPED = "הקלדה חופשית"

data, warnings = ed.model.save(ed.items(), ed.load_sigs)
EditableDocx(data)
load_bytes(data)
if len(sys.argv) > 1:
    Path(sys.argv[1]).write_bytes(data)

z = zipfile.ZipFile(io.BytesIO(data))
root = etree.fromstring(z.read("word/document.xml"))
paras = [p for p in root.iter(W + "p")
         if "".join(t.text or "" for t in p.iter(W + "t")).strip()]
by_text = {"".join(t.text or "" for t in p.iter(W + "t")): p for p in paras}
results = []


def val(p, path):
    el = p.find(path)
    return None if el is None else el.get(W + "val", "on")


def check(name, ok, detail=""):
    results.append(ok)
    print(("PASS " if ok else "FAIL ") + name + ("" if ok else f"   got: {detail}"))


p = by_text["Heading one"]
check("heading 1 style", val(p, f"{W}pPr/{W}pStyle") == "Heading1", val(p, f"{W}pPr/{W}pStyle"))
p = by_text["Heading two"]
check("heading 2 style", val(p, f"{W}pPr/{W}pStyle") == "Heading2", val(p, f"{W}pPr/{W}pStyle"))
p = by_text["Bold line"]
check("bold", val(p, f".//{W}rPr/{W}b") in ("on", "1", "true"), etree.tostring(p)[:300])
p = by_text["Italic underlined 14pt"]
check("italic", val(p, f".//{W}rPr/{W}i") in ("on", "1", "true"))
check("underline", val(p, f".//{W}rPr/{W}u") == "single", val(p, f".//{W}rPr/{W}u"))
check("size 14pt", val(p, f".//{W}rPr/{W}sz") == "28", val(p, f".//{W}rPr/{W}sz"))
p = by_text["Red text"]
check("colour", (val(p, f".//{W}rPr/{W}color") or "").upper() == "FF0000", val(p, f".//{W}rPr/{W}color"))
p = by_text["Centred line"]
check("centre", val(p, f"{W}pPr/{W}jc") == "center", val(p, f"{W}pPr/{W}jc"))
bul = [by_text[t].find(f"{W}pPr/{W}numPr/{W}numId").get(W + "val") for t in ("Bullet A", "Bullet B")]
num = [by_text[t].find(f"{W}pPr/{W}numPr/{W}numId").get(W + "val") for t in ("Number 1", "Number 2")]
check("bullets share a list", bul[0] == bul[1], bul)
check("numbers share a list", num[0] == num[1], num)
check("bullet and number lists differ", bul[0] != num[0])
numbering = etree.fromstring(z.read("word/numbering.xml"))


def fmt_of(num_id):
    n = next(e for e in numbering.iter(W + "num") if e.get(W + "numId") == num_id)
    aid = n.find(W + "abstractNumId").get(W + "val")
    a = next(e for e in numbering.iter(W + "abstractNum") if e.get(W + "abstractNumId") == aid)
    return a.find(f"{W}lvl/{W}numFmt").get(W + "val")


check("bullet format", fmt_of(bul[0]) == "bullet", fmt_of(bul[0]))
check("number format", fmt_of(num[0]) == "decimal", fmt_of(num[0]))
p = by_text[LINES[9]]
check("hebrew: bidi", p.find(f"{W}pPr/{W}bidi") is not None)
check("hebrew: right = start ('left' in bidi para)", val(p, f"{W}pPr/{W}jc") in (None, "left", "start"),
      val(p, f"{W}pPr/{W}jc"))
check("hebrew: runs marked rtl", all(r.find(f"{W}rPr/{W}rtl") is not None for r in p.iter(W + "r")))
p = by_text.get(TYPED)
check("typed hebrew: paragraph exists", p is not None, list(by_text)[-3:])
check("typed hebrew: became RTL by itself", p is not None and p.find(f"{W}pPr/{W}bidi") is not None)
check("typed hebrew: run marked rtl", p is not None and p.find(f".//{W}rPr/{W}rtl") is not None)
p = by_text[LINES[10]]
check("hebrew centre", val(p, f"{W}pPr/{W}jc") == "center", val(p, f"{W}pPr/{W}jc"))
p = by_text["English line aligned right"]
check("english right = end", val(p, f"{W}pPr/{W}jc") == "right", val(p, f"{W}pPr/{W}jc"))
p = by_text["Plain last line"]
check("plain line: no direct formatting", p.find(f".//{W}rPr") is None and p.find(f"{W}pPr/{W}jc") is None,
      etree.tostring(p)[:300])
check("no warnings", not warnings, warnings)

print(f"\n{sum(results)}/{len(results)} passed")
sys.exit(0 if all(results) else 1)

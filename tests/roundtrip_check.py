"""Invariant harness for the editor's save ("keep untouched parts").

For every .docx under the given folders (read-only; nothing is written back):
  1. no edits            -> saved bytes are identical to the original
  2. append text         -> only that paragraph's XML differs
  3. split (Enter)       -> one extra paragraph, everything else identical
  4. delete a paragraph  -> one paragraph fewer, everything else identical
  5. bold one word       -> only that paragraph differs, and it now has <w:b>
Every saved result must reopen in both the editor model and the viewer.
"""

import io
import os
import sys
import traceback
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from lxml import etree  # noqa: E402
from PySide6.QtGui import QFont, QTextCharFormat, QTextCursor  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

from docreader import loaders  # noqa: E402
from docreader.docx_edit import EditableDocx  # noqa: E402
from docreader.editor import LOCK, PID, DocEditor  # noqa: E402
from docreader.ooxml import PPR_ORDER, RPR_ORDER, W, children_in_order  # noqa: E402

app = QApplication.instance() or QApplication(sys.argv[:1])

# DOCREADER_TEST_LANG=he runs everything under the Hebrew interface;
# DOCREADER_TEST_SPELL=1 turns spell checking on (as the app does by default)
if os.environ.get("DOCREADER_TEST_LANG") == "he":
    from docreader.app import apply_language  # noqa: E402
    apply_language(app, "he")
SPELL = os.environ.get("DOCREADER_TEST_SPELL") == "1"


def drain(ed):
    """Let background spell checking finish before reading the document."""
    for _ in range(10000):
        app.processEvents()
        if ed.spell is None or not ed.spell._timer.isActive():
            break
    app.processEvents()


def parts_of(data):
    z = zipfile.ZipFile(io.BytesIO(data))
    return {i.filename: z.read(i.filename) for i in z.infolist()}


def paras_c14n(xml_bytes):
    root = etree.fromstring(xml_bytes)
    return [etree.tostring(p, method="c14n") for p in root.iter(f"{W}p")], root


def text_of(c14n_p):
    p = etree.fromstring(c14n_p)
    return "".join(t.text or "" for t in p.iter(f"{W}t"))


def fresh(data):
    model = EditableDocx(data)
    ed = DocEditor()
    if SPELL:
        ed.set_spellcheck(True)
    ed.load_model(model)
    drain(ed)
    return model, ed


def pick_block(ed, model, min_len=6):
    b = ed.document().begin()
    while b.isValid():
        bf = b.blockFormat()
        pid = bf.property(PID)
        if pid and not bf.property(LOCK) and len(b.text().strip()) >= min_len \
                and "￼" not in b.text() and b.textList() is None:
            el = model.para_el[pid]
            if el.getparent() is not None and el.getparent().tag == f"{W}body":
                return b, pid
        b = b.next()
    return None, None


def check_other_parts(orig, new, doc_part, allow=()):
    for name, data in orig.items():
        if name == doc_part or name in allow:
            continue
        if new.get(name) != data:
            return f"part {name} changed"
    return None


def reopen(data):
    EditableDocx(data)
    loaders.load_bytes(data)


def run(path: Path) -> list[str]:
    data = path.read_bytes()
    orig_parts = parts_of(data)
    problems = []

    # 1. no edits
    model, ed = fresh(data)
    out, _ = drain(ed) or model.save(ed.items(), ed.load_sigs)
    if out != data:
        problems.append("no-edit save changed the file")
    doc_part = model.doc_part
    orig_paras, _ = paras_c14n(orig_parts[doc_part])

    def index_of(model, pid):
        return list(model.root.iter(f"{W}p")).index(model.para_el[pid])

    # 2. append text
    model, ed = fresh(data)
    block, pid = pick_block(ed, model)
    if block is None:
        return problems + ["(no plain body paragraph to edit - skipped edit tests)"]
    k = index_of(model, pid)
    c = QTextCursor(block)
    c.movePosition(QTextCursor.EndOfBlock)
    c.insertText(" EDIT")
    out, _ = drain(ed) or model.save(ed.items(), ed.load_sigs)
    new_parts = parts_of(out)
    err = check_other_parts(orig_parts, new_parts, doc_part)
    if err:
        problems.append("append: " + err)
    new_paras, new_root = paras_c14n(new_parts[doc_part])
    if len(new_paras) != len(orig_paras):
        problems.append(f"append: paragraph count {len(orig_paras)} -> {len(new_paras)}")
    else:
        diff = [i for i, (a, b) in enumerate(zip(orig_paras, new_paras)) if a != b]
        if diff != [k]:
            problems.append(f"append: changed paragraphs {diff[:5]} (expected [{k}])")
        if text_of(new_paras[k]) != text_of(orig_paras[k]) + " EDIT":
            problems.append(f"append: text mismatch {text_of(new_paras[k])[-30:]!r}")
        p = list(new_root.iter(f"{W}p"))[k]
        for ppr in p.iter(f"{W}pPr"):
            if not children_in_order(ppr, PPR_ORDER):
                problems.append("append: pPr children out of order")
        for rpr in p.iter(f"{W}rPr"):
            if not children_in_order(rpr, RPR_ORDER):
                problems.append("append: rPr children out of order")
    reopen(out)

    # 3. split
    model, ed = fresh(data)
    block, pid = pick_block(ed, model)
    k = index_of(model, pid)
    c = QTextCursor(block)
    c.setPosition(block.position() + len(block.text()) // 2)
    c.insertBlock()
    out, _ = drain(ed) or model.save(ed.items(), ed.load_sigs)
    new_paras, _ = paras_c14n(parts_of(out)[doc_part])
    if len(new_paras) != len(orig_paras) + 1:
        problems.append(f"split: paragraph count {len(orig_paras)} -> {len(new_paras)}")
    elif orig_paras[:k] != new_paras[:k] or orig_paras[k + 1:] != new_paras[k + 2:]:
        problems.append("split: other paragraphs changed")
    elif text_of(new_paras[k]) + text_of(new_paras[k + 1]) != text_of(orig_paras[k]):
        problems.append("split: text not preserved")
    reopen(out)

    # 4. delete a paragraph
    model, ed = fresh(data)
    block, pid = pick_block(ed, model)
    k = index_of(model, pid)
    has_sect = model.para_el[pid].find(f"{W}pPr/{W}sectPr") is not None
    if not has_sect and block.next().isValid():
        c = QTextCursor(block)
        c.movePosition(QTextCursor.NextBlock, QTextCursor.KeepAnchor)
        c.removeSelectedText()
        out, _ = drain(ed) or model.save(ed.items(), ed.load_sigs)
        new_paras, _ = paras_c14n(parts_of(out)[doc_part])
        # the following block merged into this one's slot keeps ITS paragraph
        if len(new_paras) != len(orig_paras) - 1:
            problems.append(f"delete: paragraph count {len(orig_paras)} -> {len(new_paras)}")
        elif orig_paras[:k] + orig_paras[k + 1:] != new_paras:
            problems.append("delete: other paragraphs changed")
        reopen(out)

    # 5. bold the first word
    model, ed = fresh(data)
    block, pid = pick_block(ed, model)
    k = index_of(model, pid)
    c = QTextCursor(block)
    first = next(i for i, ch in enumerate(block.text()) if ch.isalnum())
    c.setPosition(block.position() + first)
    c.movePosition(QTextCursor.EndOfWord, QTextCursor.KeepAnchor)
    already_bold = c.charFormat().fontWeight() >= QFont.DemiBold
    cf = QTextCharFormat()
    cf.setFontWeight(QFont.Normal if already_bold else QFont.Bold)
    c.mergeCharFormat(cf)
    out, _ = drain(ed) or model.save(ed.items(), ed.load_sigs)
    new_paras, _ = paras_c14n(parts_of(out)[doc_part])
    diff = [i for i, (a, b) in enumerate(zip(orig_paras, new_paras)) if a != b]
    if len(new_paras) != len(orig_paras) or diff != [k]:
        problems.append(f"bold: changed paragraphs {diff[:5]}")
    elif text_of(new_paras[k]) != text_of(orig_paras[k]):
        problems.append("bold: text changed")
    else:
        p = etree.fromstring(new_paras[k])
        b_vals = [b.get(f"{W}val") for b in p.iter(f"{W}b")] + [b.get(f"{W}val") for b in p.iter(f"{W}bCs")]
        if not b_vals:
            problems.append("bold: no <w:b>/<w:bCs> written")
    reopen(out)
    return problems


def main():
    files = []
    for arg in sys.argv[1:]:
        p = Path(arg)
        files += [p] if p.is_file() else sorted(
            f for f in p.rglob("*.docx") if not f.name.startswith("~$"))
    ok = bad = 0
    for f in files:
        try:
            problems = run(f)
        except Exception as exc:
            problems = [f"CRASH {exc!r}"]
            traceback.print_exc()
        real = [p for p in problems if not p.startswith("(")]
        if real:
            bad += 1
            print(f"FAIL {f.name[:60]}")
            for p in problems:
                print("     ", p)
        else:
            ok += 1
            print(f"ok   {f.name[:60]}" + (f"  {problems[0]}" if problems else ""))
    print(f"\npassed={ok} failed={bad}")


if __name__ == "__main__":
    main()

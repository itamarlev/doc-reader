"""Make edited COPIES of documents for checking in Microsoft Word.

Run:  .venv\\Scripts\\python tests\\make_word_check.py OUT_DIR file1.docx [file2.docx ...]

For each source file, OUT_DIR gets "<name> - edited.docx" with:
  * a new last paragraph (English + Hebrew) that is bold, 14pt and blue
  * the first non-empty paragraph centred
The sources are only read, never written.
"""

import os
import sys
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from PySide6.QtGui import QColor, QTextCursor  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

from docreader.docx_edit import EditableDocx  # noqa: E402
from docreader.editor import DocEditor, LOCK  # noqa: E402
from docreader.loaders import load_bytes  # noqa: E402

app = QApplication.instance() or QApplication([])
out = Path(sys.argv[1])
out.mkdir(parents=True, exist_ok=True)

for src in map(Path, sys.argv[2:]):
    data = src.read_bytes()
    ed = DocEditor()
    ed.load_model(EditableDocx(data))
    doc = ed.document()

    # centre the first editable, non-empty top-level paragraph
    block = doc.begin()
    while block.isValid():
        if (block.text().strip() and not block.blockFormat().property(LOCK)
                and QTextCursor(block).currentTable() is None):
            c = QTextCursor(block)
            ed.setTextCursor(c)
            ed.set_alignment_visual("center")
            break
        block = block.next()

    # append a formatted paragraph at the very end
    c = QTextCursor(doc)
    c.movePosition(QTextCursor.End)
    ed.setTextCursor(c)
    ed.insertPlainText("\nDoc Reader edit test – בדיקת עריכה")
    c = ed.textCursor()
    c.movePosition(QTextCursor.StartOfBlock, QTextCursor.KeepAnchor)
    ed.setTextCursor(c)
    ed.toggle_bold()
    ed.set_size(14)
    ed.set_color(QColor("#1F4E79"))

    new, warnings = ed.model.save(ed.items(), ed.load_sigs)
    EditableDocx(new)
    load_bytes(new)
    dest = out / f"{src.stem} - edited{src.suffix}"
    dest.write_bytes(new)
    print(f"wrote {dest.name}" + (f"  warnings: {warnings}" if warnings else ""))

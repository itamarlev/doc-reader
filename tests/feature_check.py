"""Exercise find, zoom, reload and printing (to PDF) in the main window."""

import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from PySide6.QtCore import Qt  # noqa: E402
from PySide6.QtPrintSupport import QPrinter  # noqa: E402
from PySide6.QtTest import QTest  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

from docreader.app import MainWindow  # noqa: E402

app = QApplication(sys.argv[:1])
win = MainWindow()
win.show()
win.activateWindow()
QTest.qWaitForWindowActive(win, 3000)   # shortcuts only fire in the active window
assert win.open_path(Path(__file__).parent / "samples" / "sample.docx")

# Find: Ctrl+F, type, Enter -> selection; again -> next match; wrap; not found
QTest.keyClick(win.view, Qt.Key_F, Qt.ControlModifier)
app.processEvents()
assert win.find_bar.isVisible(), "find bar did not open"
win.find_bar.edit.setText("Row 2")
QTest.keyClick(win.find_bar.edit, Qt.Key_Return)
first = win.view.textCursor().selectionStart()
assert win.view.textCursor().selectedText() == "Row 2", "find did not select"
QTest.keyClick(win.find_bar.edit, Qt.Key_Return)
second = win.view.textCursor().selectionStart()
assert second > first, "find next did not advance"
win.find_bar.edit.setText("שלום-לא-קיים")
QTest.keyClick(win.find_bar.edit, Qt.Key_Return)
assert win.find_bar.status.text() == "Not found"
win.find_bar.edit.setText("ממוזג")
QTest.keyClick(win.find_bar.edit, Qt.Key_Return)
assert win.view.textCursor().selectedText() == "ממוזג", "Hebrew find failed"
QTest.keyClick(win.find_bar.edit, Qt.Key_Escape)
assert not win.find_bar.isVisible()
print("find: ok")

# Zoom
size0 = win.view.font().pointSizeF()
win.view.zoom(3)
size1 = win.view.font().pointSizeF()
win.reset_zoom()
size2 = win.view.font().pointSizeF()
assert size1 > size0 and size2 == size0, (size0, size1, size2)
print(f"zoom: ok ({size0} -> {size1} -> {size2})")

# Reload keeps working
win.reload()
print("reload: ok")

# Print (to PDF, bypassing the dialog)
pdf = Path(tempfile.gettempdir()) / "docreader_print_test.pdf"
printer = QPrinter(QPrinter.HighResolution)
printer.setOutputFormat(QPrinter.PdfFormat)
printer.setOutputFileName(str(pdf))
win.view.document().print_(printer)
assert pdf.exists() and pdf.stat().st_size > 1000
print(f"print: ok ({pdf.stat().st_size} bytes PDF)")
pdf.unlink()
win.close()

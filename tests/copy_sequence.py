"""Copy several documents in sequence and read the clipboard back each time."""

import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from PySide6.QtCore import Qt  # noqa: E402
from PySide6.QtTest import QTest  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

from docreader.app import MainWindow, strip_direction_marks  # noqa: E402

app = QApplication(sys.argv[:1])
win = MainWindow()
win.show()
for f in sys.argv[1:]:
    win.open_path(f)
    app.processEvents()
    win.view.setFocus()
    win.view.selectAll()
    expected = strip_direction_marks(win.view.textCursor().selection().toPlainText())
    QTest.keyClick(win.view, Qt.Key_C, Qt.ControlModifier)     # real Ctrl+C
    for attempt in range(15):
        app.processEvents()
        mime = QApplication.clipboard().mimeData()
        if mime.text() == expected:
            break
        time.sleep(0.1)
    print(f"{Path(f).name[:30]}: text_len={len(mime.text())} html={mime.hasHtml()} "
          f"images={mime.html().count('data:image')} ok={mime.text() == expected} "
          f"waited={attempt * 100}ms")
win.close()

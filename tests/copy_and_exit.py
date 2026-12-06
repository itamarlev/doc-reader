"""Open a file in the viewer, Select All + Copy, then quit (like a user would).
The clipboard is then inspected from outside the process.

usage: python tests/copy_and_exit.py FILE [--stay SECONDS]
"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from PySide6.QtCore import QTimer  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

from docreader.app import MainWindow  # noqa: E402

stay = float(sys.argv[sys.argv.index("--stay") + 1]) if "--stay" in sys.argv else 0.5
app = QApplication(sys.argv[:1])
win = MainWindow()
win.show()
win.open_path(sys.argv[1])
win.view.selectAll()
win.view.copy()
print("copied", flush=True)
QTimer.singleShot(int(stay * 1000), win.close)
app.exec()
print("exited", flush=True)

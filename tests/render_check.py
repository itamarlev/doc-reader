"""Open files in the real main window, save a screenshot of each, and test copy.

usage: python tests/render_check.py OUTDIR file [file ...]
"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from PySide6.QtWidgets import QApplication  # noqa: E402

from docreader.app import MainWindow, make_app_icon  # noqa: E402

out = Path(sys.argv[1])
out.mkdir(parents=True, exist_ok=True)
app = QApplication(sys.argv[:1])
app.setWindowIcon(make_app_icon())
win = MainWindow()
win.resize(1100, 850)
win.show()

for i, f in enumerate(sys.argv[2:], 1):
    ok = win.open_path(f)
    app.processEvents()
    shot = out / f"shot{i}.png"
    win.grab().save(str(shot))
    win.view.selectAll()
    win.view.copy()
    mime = QApplication.clipboard().mimeData()
    print(f"{Path(f).name}: opened={ok} screenshot={shot.name} "
          f"clipboard html={mime.hasHtml()} text_len={len(mime.text())} "
          f"data-uri-images={mime.html().count('data:image')}")

make_app_icon().pixmap(64, 64).save(str(out / "icon.png"))
win.close()

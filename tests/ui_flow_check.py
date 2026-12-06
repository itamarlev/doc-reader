"""Drive the main window's edit/save flows headlessly (dialogs patched).

Run:  .venv\\Scripts\\python tests\\ui_flow_check.py
Works only on copies in a temp folder.
"""

import os
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from PySide6.QtGui import QTextCursor  # noqa: E402
from PySide6.QtWidgets import QApplication, QFileDialog, QMessageBox  # noqa: E402

from docreader import app as appmod, safe_save  # noqa: E402
from docreader.docx_edit import EditableDocx  # noqa: E402
from docreader.loaders import load_bytes  # noqa: E402

tmp = Path(tempfile.mkdtemp(prefix="docreader_ui_"))
safe_save.BACKUP_DIR = tmp / "backups"
appmod.BACKUP_DIR = safe_save.BACKUP_DIR

messages = []
save_target = {"path": None}
QMessageBox.warning = staticmethod(lambda *a, **k: messages.append(("warning", a[2])) or QMessageBox.Ok)
QMessageBox.critical = staticmethod(lambda *a, **k: messages.append(("critical", a[2])) or QMessageBox.Ok)
QMessageBox.information = staticmethod(lambda *a, **k: messages.append(("info", a[2])) or QMessageBox.Ok)
QMessageBox.question = staticmethod(lambda *a, **k: QMessageBox.Yes)
QFileDialog.getSaveFileName = staticmethod(lambda *a, **k: (str(save_target["path"]), ""))

qapp = QApplication.instance() or QApplication([])
if os.environ.get("DOCREADER_TEST_LANG") == "he":   # same flows under the Hebrew interface
    appmod.apply_language(qapp, "he")
win = appmod.MainWindow()
results = []


def check(name, ok, detail=""):
    results.append(ok)
    print(("PASS " if ok else "FAIL ") + name + (f"  ({detail})" if detail and not ok else ""))


def type_at_end(text):
    c = win.editor.textCursor()
    c.movePosition(QTextCursor.End)
    win.editor.setTextCursor(c)
    win.editor.insertPlainText(text)


def doc_text(path):
    with zipfile.ZipFile(path) as z:
        return z.read("word/document.xml").decode("utf-8")


# 1. New document -> type -> Save (goes to Save As)
win.new_document()
check("new: in edit mode", win.editing and win.stack.currentIndex() == 1)
type_at_end("Hello from a new document")
check("new: title shows modified", win.windowTitle().startswith("*"))
save_target["path"] = tmp / "new_doc"            # no extension -> .docx added
ok = win.save()
new_path = tmp / "new_doc.docx"
check("new: saved", ok and new_path.exists(), str(messages[-1:]))
check("new: content in file", "Hello from a new document" in doc_text(new_path))
check("new: title clean after save", not win.windowTitle().startswith("*"))
check("new: no backup for brand new file", not any(safe_save.BACKUP_DIR.glob("*")) if safe_save.BACKUP_DIR.exists() else True)
EditableDocx(new_path.read_bytes()); load_bytes(new_path.read_bytes())

# 2. Edit again and Save over it -> backup made once
type_at_end(" - second line")
ok = win.save()
check("resave: ok", ok)
check("resave: content", "second line" in doc_text(new_path))
def n_backups():
    return len(list(safe_save.BACKUP_DIR.glob("*"))) if safe_save.BACKUP_DIR.exists() else 0
check("resave: file created this session needs no backup", n_backups() == 0)

# 3. File changed on disk -> warning box (simulate Cancel)
type_at_end("?")
os.utime(new_path, (1, 1))
orig_exec = QMessageBox.exec
QMessageBox.exec = lambda self: None          # nothing clicked = cancel
ok = win.save()
QMessageBox.exec = orig_exec
check("changed on disk: not saved without confirmation", ok is False)

# 4. Done editing with unsaved changes -> "Don't Save"
def click(label):
    def _exec(self):
        for b in self.buttons():
            if b.text() == appmod.tr(label):
                b.click()
                return
    return _exec

# 3b. "Replace Anyway" after an outside change always makes a backup
QMessageBox.exec = click("Replace Anyway")
ok = win.save()
QMessageBox.exec = orig_exec
check("replace anyway: saved", ok is True)
check("replace anyway: backup made", n_backups() == 1)
shutil.rmtree(safe_save.BACKUP_DIR)

# 3c. "Don't Save", then the open fails or is cancelled -> edits still flagged
type_at_end(" unsaved")
QMessageBox.exec = click("Don't Save")
opened = win.open_path(tmp / "does not exist.docx")
QMessageBox.exec = orig_exec
check("failed open keeps editor and its changes", not opened and win.editing
      and win.editor.document().isModified())
QFileDialog.getOpenFileName = staticmethod(lambda *a, **k: ("", ""))
win.open_dialog()
check("cancelled open dialog keeps changes", win.editing and win.editor.document().isModified())

QMessageBox.exec = click("Don't Save")
win.stop_editing()
QMessageBox.exec = orig_exec
check("done editing: back to viewer", not win.editing and win.stack.currentIndex() == 0)
check("viewer shows saved file", win.current_path == new_path.resolve())

# 5. Open an existing docx copy, edit, save, compare untouched parts
src = tmp / "sample copy.docx"
shutil.copy2(ROOT / "tests" / "samples" / "sample.docx", src)
before = src.read_bytes()
win.open_path(src)
win.start_editing()
check("open+edit: editing", win.editing and win.edit_path == src.resolve())
ok = win.save()                                    # no changes
check("no-change save keeps bytes", ok and src.read_bytes() == before)
c = win.editor.textCursor()
c.movePosition(QTextCursor.Start)
win.editor.setTextCursor(c)
win.editor.insertPlainText("EDITED ")
ok = win.save()
check("edit+save ok", ok and "EDITED" in doc_text(src))
with zipfile.ZipFile(src) as z1, zipfile.ZipFile(ROOT / "tests" / "samples" / "sample.docx") as z0:
    same = [n for n in z0.namelist() if n != "word/document.xml" and z0.read(n) == z1.read(n)]
    check("other parts byte-identical", len(same) == len(z0.namelist()) - 1)
check("existing file: backed up exactly once", n_backups() == 1)
bk = next(safe_save.BACKUP_DIR.glob("*"))
check("backup holds the original", bk.read_bytes() == before)

# 6. Locked file (simulate PermissionError from os.replace)
type_at_end(" more")
real_replace = os.replace
def deny(*a, **k):
    raise PermissionError("locked")
safe_save.os.replace = deny
ok = win.save()
safe_save.os.replace = real_replace
check("locked target: reported, not saved", ok is False and any(s in messages[-1][1] for s in ("open in another program", "פתוח בתוכנה אחרת")))
check("locked target: no temp file left", not list(tmp.glob("*.docreader-tmp")))
QMessageBox.exec = click("Don't Save")
win.stop_editing()
QMessageBox.exec = orig_exec

# 7. RTF -> edit as new docx
rtf = tmp / "old.rtf"
shutil.copy2(ROOT / "tests" / "samples" / "sample.rtf", rtf)
win.open_path(rtf)
win.start_editing()
check("rtf: editing as new", win.editing and win.edit_path is None)
save_target["path"] = tmp / "old.docx"
ok = win.save()
check("rtf: saved as docx", ok and (tmp / "old.docx").exists())
check("rtf: original untouched", rtf.read_bytes() == (ROOT / "tests" / "samples" / "sample.rtf").read_bytes())
load_bytes((tmp / "old.docx").read_bytes())

# 8. docm keeps its extension
dm = tmp / "m.docm"
shutil.copy2(ROOT / "tests" / "samples" / "sample with spaces – שם.docm", dm)
win.open_path(dm)
win.start_editing()
type_at_end(" x")
save_target["path"] = tmp / "m2.docx"     # wrong extension chosen
ok = win.save_as()
check("docm: save-as forces .docm", ok and (tmp / "m2.docm").exists())

print(f"\n{sum(results)}/{len(results)} passed; temp folder {tmp}")
win.editor.document().setModified(False)
win.close()
shutil.rmtree(tmp, ignore_errors=True)
sys.exit(0 if all(results) else 1)

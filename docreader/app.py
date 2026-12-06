"""Doc Reader main window."""

from __future__ import annotations

import base64
import os
import re
import sys
from pathlib import Path

from PySide6.QtCore import (
    QLibraryInfo, QMimeData, QProcess, QSettings, Qt, QTimer, QTranslator, QUrl,
)
from PySide6.QtGui import (
    QAction,
    QActionGroup,
    QColor,
    QDesktopServices,
    QFont,
    QIcon,
    QImage,
    QKeySequence,
    QPainter,
    QPalette,
    QPixmap,
    QTextDocument,
)
from PySide6.QtWidgets import (
    QApplication,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMenu,
    QMessageBox,
    QPushButton,
    QStackedWidget,
    QTextBrowser,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from . import APP_ID, APP_NAME, VERSION, registration
from .docx_edit import EditableDocx, SaveError, text_document
from .editor import DocEditor, EditToolbar
from .i18n import LANGUAGES, iso, language, set_language, tr
from .loaders import WORD_EXTENSIONS, LoadError, LoadedDocument, load_bytes, read_file
from .safe_save import BACKUP_DIR, WriteError, disk_stamp, write_document

OOXML_EXTENSIONS = (".docx", ".docm", ".dotx", ".dotm")

MAX_IMAGE_WIDTH = 600          # px; big images are scaled down to fit this box
MAX_IMAGE_HEIGHT = 450
PAGE_WIDTH = 860               # px; readable text column width
MAX_RECENT = 10

def ext_list() -> str:
    """'.docx, .docm, …' that keeps its order inside Hebrew text."""
    mark = "‎" if language() == "he" else ""
    return ", ".join(mark + e for e in WORD_EXTENSIONS)


def file_filter() -> str:
    return (tr("Word documents") + " (" + " ".join(f"*{e}" for e in WORD_EXTENSIONS) + ");;"
            + tr("All files") + " (*)")

NOTICE_CSS = (
    "QLabel { background: #fff4ce; color: #5c4a00; padding: 6px 12px;"
    " border-bottom: 1px solid #e8d48a; }"
)

BASE_CSS = """
body { color: #1b1b1b; }
p { margin-top: 0px; margin-bottom: 8px; line-height: 125%; }
h1 { font-weight: 600; margin-top: 14px; margin-bottom: 8px; color: #1f3864; }
h2 { font-weight: 600; margin-top: 12px; margin-bottom: 6px; color: #2f5496; }
h3 { font-weight: 600; margin-top: 10px; margin-bottom: 4px; color: #2f5496; }
h4, h5, h6 { font-weight: 600; margin-top: 8px; margin-bottom: 4px; }
td, th { padding: 4px; vertical-align: top; }
a { color: #0563c1; }
"""


_LEADING_RLM = re.compile("^‏+", re.MULTILINE)


def strip_direction_marks(text: str) -> str:
    """Remove the invisible right-to-left marks the loader puts at the start of
    RTL paragraphs, so copied plain text is exactly the document's text."""
    return _LEADING_RLM.sub("", text.replace(" ", "\n"))


def _image_mime(data: bytes) -> str:
    if data.startswith(b"\x89PNG"):
        return "image/png"
    if data.startswith(b"\xff\xd8"):
        return "image/jpeg"
    if data[:4] in (b"GIF8",):
        return "image/gif"
    if data.startswith(b"BM"):
        return "image/bmp"
    return "application/octet-stream"


def _placeholder_image(text: str) -> QImage:
    img = QImage(260, 60, QImage.Format_ARGB32)
    img.fill(QColor("#f1f1f1"))
    p = QPainter(img)
    p.setPen(QColor("#888"))
    p.drawRect(0, 0, 259, 59)
    p.drawText(img.rect(), Qt.AlignCenter, text)
    p.end()
    return img


def make_app_icon() -> QIcon:
    """A simple 'document' icon drawn in code (no image files needed)."""
    icon = QIcon()
    for size in (16, 24, 32, 48, 64, 128, 256):
        pm = QPixmap(size, size)
        pm.fill(Qt.transparent)
        p = QPainter(pm)
        p.setRenderHint(QPainter.Antialiasing)
        s = size / 32.0
        p.setBrush(QColor("#ffffff"))
        p.setPen(QColor("#5b6b7f"))
        p.drawRoundedRect(int(5 * s), int(2 * s), int(22 * s), int(28 * s), 2 * s, 2 * s)
        p.setBrush(QColor("#2b579a"))
        p.setPen(Qt.NoPen)
        p.drawRoundedRect(int(1 * s), int(9 * s), int(16 * s), int(14 * s), 2 * s, 2 * s)
        f = QFont("Segoe UI", max(1, int(9 * s)))
        f.setBold(True)
        p.setFont(f)
        p.setPen(QColor("#ffffff"))
        p.drawText(int(1 * s), int(9 * s), int(16 * s), int(14 * s), Qt.AlignCenter, "W")
        p.setPen(QColor("#9aa7b6"))
        for i in range(4):
            y = int((12 + i * 4) * s)
            p.drawLine(int(19 * s), y, int(24 * s), y)
        p.end()
        icon.addPixmap(pm)
    return icon


class DocumentView(QTextBrowser):
    """Read-only rich text view. Copy puts both formatted and plain text on
    the clipboard; images are embedded so they survive pasting."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setOpenLinks(False)               # never navigate inside the viewer
        self.setOpenExternalLinks(False)
        self.setUndoRedoEnabled(False)
        self.setTextInteractionFlags(
            Qt.TextSelectableByMouse | Qt.TextSelectableByKeyboard | Qt.LinksAccessibleByMouse
        )
        self.document().setDefaultStyleSheet(BASE_CSS)
        self.setFont(QFont("Calibri", 11))   # base size; zoom scales from here
        # the document decides its own direction per paragraph, whatever the
        # interface language
        self.setLayoutDirection(Qt.LeftToRight)
        self.document().setDocumentMargin(28)
        self.setStyleSheet("QTextBrowser { background: #e9ebee; border: none; }")
        self.viewport().setStyleSheet("background: #ffffff; color: #1b1b1b;")
        pal = self.palette()                    # stay readable in Windows dark mode
        pal.setColor(QPalette.Base, QColor("#ffffff"))
        pal.setColor(QPalette.Text, QColor("#1b1b1b"))
        self.setPalette(pal)
        self.image_bytes: dict[str, bytes] = {}
        self._images: dict[str, QImage] = {}
        self.anchorClicked.connect(self._on_link)

    # -- links ---------------------------------------------------------------
    def _on_link(self, url: QUrl) -> None:
        if url.scheme() in ("http", "https", "mailto"):
            QDesktopServices.openUrl(url)
        elif url.hasFragment() and not url.scheme():
            self.scrollToAnchor(url.fragment())

    # -- copy ----------------------------------------------------------------
    def copy_selection(self, _attempt: int = 0) -> None:
        """Copy, then verify: Windows can briefly lock the clipboard (e.g.
        clipboard history), which makes a copy fail silently. Retry a few times."""
        if not self.textCursor().hasSelection():
            return
        mime = self.createMimeDataFromSelection()
        expected = mime.text()
        QApplication.clipboard().setMimeData(mime)

        def verify():
            if QApplication.clipboard().text() != expected and _attempt < 4:
                self.copy_selection(_attempt + 1)

        QTimer.singleShot(150, verify)

    def keyPressEvent(self, event):
        if event.matches(QKeySequence.Copy):
            self.copy_selection()
            event.accept()
        else:
            super().keyPressEvent(event)

    def copy_all_text(self) -> None:
        QApplication.clipboard().setText(strip_direction_marks(self.toPlainText()))

    def contextMenuEvent(self, event):
        menu = QMenu(self)
        act = menu.addAction(tr("Copy\tCtrl+C"), self.copy_selection)
        act.setEnabled(self.textCursor().hasSelection())
        menu.addAction(tr("Copy All Text"), self.copy_all_text)
        menu.addSeparator()
        menu.addAction(tr("Select All\tCtrl+A"), self.selectAll)
        menu.exec(event.globalPos())

    def createMimeDataFromSelection(self) -> QMimeData:
        mime = super().createMimeDataFromSelection()
        mime.setText(strip_direction_marks(mime.text()))
        if mime.hasHtml() and self.image_bytes:
            html_text = mime.html()
            for key, data in self.image_bytes.items():
                if key in html_text:
                    uri = f"data:{_image_mime(data)};base64,{base64.b64encode(data).decode()}"
                    html_text = html_text.replace(f'"{key}"', f'"{uri}"')
            mime.setHtml(html_text)
        return mime

    # -- layout --------------------------------------------------------------
    def center_page(self) -> None:
        """Show the text as a readable 'page' centred in wide windows."""
        bar = self.verticalScrollBar()
        bar_w = bar.sizeHint().width() if bar.isVisible() else 0
        side = max(0, (self.width() - bar_w - PAGE_WIDTH) // 2)
        if self.viewportMargins().left() != side:
            self.setViewportMargins(side, 0, side, 0)
        # make sure the text is laid out for the visible column (see DocEditor)
        width = self.viewport().width()
        if self.lineWrapMode() != QTextBrowser.FixedPixelWidth:
            self.setLineWrapMode(QTextBrowser.FixedPixelWidth)
        if width > 0 and self.lineWrapColumnOrWidth() != width:
            self.setLineWrapColumnOrWidth(width)

    def showEvent(self, event):
        super().showEvent(event)
        self.center_page()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.center_page()

    # -- zoom ----------------------------------------------------------------
    zoom_steps = 0

    def zoom(self, steps: int) -> None:
        steps = max(-6, min(20, self.zoom_steps + steps)) - self.zoom_steps
        if steps:
            self.zoomIn(steps)
            self.zoom_steps += steps

    def wheelEvent(self, event):
        if event.modifiers() & Qt.ControlModifier:
            self.zoom(1 if event.angleDelta().y() > 0 else -1)
            event.accept()
        else:
            super().wheelEvent(event)

    # -- content -------------------------------------------------------------
    def show_document(self, doc: LoadedDocument) -> None:
        self.image_bytes = dict(doc.images)
        self._images.clear()
        for key, data in doc.images.items():
            img = QImage.fromData(data)
            if img.isNull():
                img = _placeholder_image(tr("[image in unsupported format]"))
            elif img.width() > MAX_IMAGE_WIDTH or img.height() > MAX_IMAGE_HEIGHT:
                img = img.scaled(MAX_IMAGE_WIDTH, MAX_IMAGE_HEIGHT,
                                 Qt.KeepAspectRatio, Qt.SmoothTransformation)
            self._images[key] = img
        self.document().clear()
        self.setHtml(doc.html)
        self.center_page()
        self.moveCursor(self.textCursor().MoveOperation.Start)

    def loadResource(self, rtype, url):
        # Images come only from the document itself; nothing is ever fetched
        # from disk or the network.
        if rtype == QTextDocument.ImageResource:
            img = self._images.get(url.toString())
            return img if img is not None else _placeholder_image(tr("[linked image not loaded]"))
        return None


class FindBar(QWidget):
    def __init__(self, view: DocumentView, parent=None):
        super().__init__(parent)
        self.view = view
        lay = QHBoxLayout(self)
        lay.setContentsMargins(8, 4, 8, 4)
        lay.addWidget(QLabel(tr("Find:")))
        self.edit = QLineEdit()
        self.edit.setPlaceholderText(tr("Text to find (Enter = next, Shift+Enter = previous)"))
        self.edit.returnPressed.connect(self.find_next)
        lay.addWidget(self.edit, 1)
        prev_btn = QPushButton(tr("Previous"))
        prev_btn.clicked.connect(self.find_prev)
        next_btn = QPushButton(tr("Next"))
        next_btn.clicked.connect(self.find_next)
        self.status = QLabel("")
        self.status.setMinimumWidth(90)
        close_btn = QToolButton()
        close_btn.setText("✕")
        close_btn.setAutoRaise(True)
        close_btn.clicked.connect(self.hide)
        for w in (prev_btn, next_btn, self.status, close_btn):
            lay.addWidget(w)
        self.setStyleSheet("FindBar { background: #f3f3f3; border-top: 1px solid #ddd; }")
        self.setAttribute(Qt.WA_StyledBackground, True)

    def open(self):
        self.show()
        selected = self.view.textCursor().selectedText()
        if selected and " " not in selected:
            self.edit.setText(selected)
        self.edit.setFocus()
        self.edit.selectAll()

    def _find(self, backward: bool):
        text = self.edit.text()
        if not text:
            return
        flags = QTextDocument.FindBackward if backward else QTextDocument.FindFlag(0)
        if self.view.find(text, flags):
            self.status.setText("")
            return
        # wrap around
        cursor = self.view.textCursor()
        cursor.movePosition(cursor.MoveOperation.End if backward else cursor.MoveOperation.Start)
        self.view.setTextCursor(cursor)
        if self.view.find(text, flags):
            self.status.setText(tr("Wrapped"))
        else:
            self.status.setText(tr("Not found"))

    def find_next(self):
        if QApplication.keyboardModifiers() & Qt.ShiftModifier:
            self._find(True)
        else:
            self._find(False)

    def find_prev(self):
        self._find(True)

    def keyPressEvent(self, event):
        if event.key() == Qt.Key_Escape:
            self.hide()
            self.view.setFocus()
        else:
            super().keyPressEvent(event)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.settings = QSettings(APP_ID, APP_ID)
        self.current_path: Path | None = None     # file shown in the viewer
        self.current_bytes: bytes | None = None
        self.current_stamp = None                 # (mtime, size) when it was read

        # editing state
        self.editing = False
        self.edit_model: EditableDocx | None = None
        self.edit_path: Path | None = None        # None = not saved yet (new / converted)
        self.edit_stamp = None
        self.edit_suggested_name = "Document.docx"
        self.backed_up: set[str] = set()          # originals already copied this session

        # -- viewer page
        self.view = DocumentView()
        self.notice = QLabel()
        self.notice.setWordWrap(True)
        self.notice.setStyleSheet(NOTICE_CSS)
        self.notice.hide()

        # -- editor page
        self.editor = DocEditor()
        self.edit_notice = QLabel()
        self.edit_notice.setWordWrap(True)
        self.edit_notice.setStyleSheet(NOTICE_CSS)
        self.edit_notice.hide()
        self.editor.document().modificationChanged.connect(lambda _m: self._update_title())

        self.toolbar = EditToolbar(self.editor, self)
        self.toolbar.toggleViewAction().setVisible(False)
        self.addToolBar(self.toolbar)
        self.toolbar.hide()

        self.stack = QStackedWidget()
        for notice, widget in ((self.notice, self.view), (self.edit_notice, self.editor)):
            page = QWidget()
            pl = QVBoxLayout(page)
            pl.setContentsMargins(0, 0, 0, 0)
            pl.setSpacing(0)
            pl.addWidget(notice)
            pl.addWidget(widget, 1)
            self.stack.addWidget(page)

        self.find_bar = FindBar(self.view)
        self.find_bar.hide()

        central = QWidget()
        lay = QVBoxLayout(central)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        lay.addWidget(self.stack, 1)
        lay.addWidget(self.find_bar)
        self.setCentralWidget(central)

        self.setAcceptDrops(True)
        self.view.setAcceptDrops(False)
        self.editor.setAcceptDrops(False)
        self._restart_args: list[str] | None = None
        self._build_menus()
        self._init_spellcheck()
        self._show_welcome()
        self.resize(1000, 800)
        geo = self.settings.value("geometry")
        if geo is not None:
            self.restoreGeometry(geo)
        self._update_title()

    # ------------------------------------------------------------------ menus
    def _action(self, menu, text, slot, shortcut=None):
        act = QAction(text, self)
        if shortcut:
            act.setShortcuts(shortcut if isinstance(shortcut, list) else [shortcut])
        act.triggered.connect(slot)
        menu.addAction(act)
        return act

    def _build_menus(self):
        mb = self.menuBar()

        m = mb.addMenu(tr("&File"))
        self._action(m, tr("&New Document"), self.new_document, QKeySequence.New)
        self._action(m, tr("&Open…"), self.open_dialog, QKeySequence.Open)
        self.recent_menu = m.addMenu(tr("Open &Recent"))
        self.recent_menu.aboutToShow.connect(self._fill_recent)
        self.reload_act = self._action(m, tr("Re&load"), self.reload, QKeySequence.Refresh)
        self.folder_act = self._action(m, tr("Show in &Folder"), self.show_in_folder)
        m.addSeparator()
        self.edit_act = self._action(m, tr("&Edit Document"), self.start_editing, QKeySequence("Ctrl+E"))
        self.save_act = self._action(m, tr("&Save"), self.save, QKeySequence.Save)
        self.save_as_act = self._action(m, tr("Save &As…"), self.save_as, QKeySequence("Ctrl+Shift+S"))
        self.done_act = self._action(m, tr("&Done Editing"), self.stop_editing)
        m.addSeparator()
        self.print_act = self._action(m, tr("&Print…"), self.print_doc, QKeySequence.Print)
        m.addSeparator()
        self._action(m, tr("Open &Backups Folder"), self.open_backups)
        m.addSeparator()
        self._action(m, tr("E&xit"), self.close, QKeySequence("Alt+F4"))

        m = mb.addMenu(tr("&Edit"))
        self.undo_act = self._action(m, tr("&Undo"), self.editor.undo, QKeySequence.Undo)
        self.redo_act = self._action(m, tr("&Redo"), self.editor.redo, QKeySequence.Redo)
        m.addSeparator()
        self.cut_act = self._action(m, tr("Cu&t"), self.editor.cut, QKeySequence.Cut)
        self._action(m, tr("&Copy"), self.copy, QKeySequence.Copy)
        self.paste_act = self._action(m, tr("&Paste"), self.editor.paste, QKeySequence.Paste)
        self._action(m, tr("Copy &All Text"), self.copy_all)
        self._action(m, tr("Select &All"), lambda: self._active_text().selectAll(), QKeySequence.SelectAll)
        m.addSeparator()
        self._action(m, tr("&Find…"), self.find_bar.open, QKeySequence.Find)
        self._action(m, tr("Find &Next"), self.find_bar.find_next, QKeySequence.FindNext)
        self._action(m, tr("Find &Previous"), self.find_bar.find_prev, QKeySequence.FindPrevious)
        m.addSeparator()
        # one setting, shown both here and on the editing toolbar
        self.spell_act = self.toolbar.spell_act
        self.spell_act.setText(tr("Check &Spelling While Typing"))
        self.spell_act.setIconText("abc✓")
        self.spell_act.toggled.connect(self._set_spellcheck)
        m.addAction(self.spell_act)

        m = mb.addMenu(tr("&View"))
        self.zoom_acts = [
            self._action(m, tr("Zoom &In"), lambda: self.view.zoom(1), [QKeySequence.ZoomIn, QKeySequence("Ctrl+=")]),
            self._action(m, tr("Zoom &Out"), lambda: self.view.zoom(-1), QKeySequence.ZoomOut),
            self._action(m, tr("&Reset Zoom"), self.reset_zoom, QKeySequence("Ctrl+0")),
        ]

        m = mb.addMenu(tr("&Settings"))
        self._action(m, tr("Make Doc Reader open &Word files…"), self.register_types)
        self._action(m, tr("&Stop opening Word files with Doc Reader"), self.unregister_types)
        m.addSeparator()
        # always bilingual, so it can be found whatever the current language
        lang_menu = m.addMenu("Language / שפה")
        group = QActionGroup(self)
        for code, label in LANGUAGES.items():
            act = lang_menu.addAction(label)
            act.setCheckable(True)
            act.setChecked(code == language())
            group.addAction(act)
            act.triggered.connect(lambda _=False, c=code: self.choose_language(c))
        self.lang_group = group

        # one-click switch at the end of the menu bar, named in the language it
        # switches to, so it can be read whatever the current language
        other = "en" if language() == "he" else "he"
        self.lang_btn = QToolButton(mb)
        self.lang_btn.setObjectName("languageSwitch")
        self.lang_btn.setText(LANGUAGES[other])
        self.lang_btn.setAutoRaise(True)
        self.lang_btn.setCursor(Qt.PointingHandCursor)
        self.lang_btn.setToolTip("Switch the interface to English" if other == "en"
                                 else "העברת הממשק לעברית")
        self.lang_btn.clicked.connect(lambda: self.choose_language(other))
        mb.setCornerWidget(self.lang_btn, Qt.TopRightCorner)

        m = mb.addMenu(tr("&Help"))
        self._action(m, tr("&About"), self.about)

        self.editor.undoAvailable.connect(lambda ok: self.undo_act.setEnabled(self.editing and ok))
        self.editor.redoAvailable.connect(lambda ok: self.redo_act.setEnabled(self.editing and ok))
        self._update_actions()

    def _update_actions(self):
        has_doc = self.current_path is not None
        for act in (self.reload_act, self.folder_act):
            act.setEnabled(has_doc and not self.editing)
        self.print_act.setEnabled(has_doc or self.editing)
        self.edit_act.setEnabled(has_doc and not self.editing)
        for act in (self.save_act, self.save_as_act, self.done_act, self.cut_act, self.paste_act):
            act.setEnabled(self.editing)
        self.undo_act.setEnabled(self.editing and self.editor.document().isUndoAvailable())
        self.redo_act.setEnabled(self.editing and self.editor.document().isRedoAvailable())
        for act in self.zoom_acts:
            act.setEnabled(not self.editing)

    def _active_text(self):
        return self.editor if self.editing else self.view

    # ------------------------------------------------------- spelling / language
    def _init_spellcheck(self):
        want = str(self.settings.value("spellcheck", "true")).lower() == "true"
        self.spell_act.blockSignals(True)
        self.spell_act.setChecked(want)
        self.spell_act.blockSignals(False)
        if want:
            self._set_spellcheck(True, remember=False)

    def _set_spellcheck(self, on: bool, remember: bool = True):
        ok = self.editor.set_spellcheck(on)
        if not ok:                       # no Windows spell checker here
            self.spell_act.blockSignals(True)
            self.spell_act.setChecked(False)
            self.spell_act.blockSignals(False)
            self.spell_act.setEnabled(False)
            self.spell_act.setToolTip(tr("Windows spell checking is not available on this computer."))
            return
        if remember:
            self.settings.setValue("spellcheck", "true" if on else "false")

    def choose_language(self, code: str):
        self.settings.setValue("language", code)
        for act, c in zip(self.lang_group.actions(), LANGUAGES):
            act.setChecked(c == code)
        if code == language():         # back to the language already running
            return
        box = QMessageBox(QMessageBox.Question, APP_NAME,
                          tr("Doc Reader will use the new language after it restarts. Restart now?"),
                          parent=self)
        now_btn = box.addButton(tr("Restart Now"), QMessageBox.AcceptRole)
        box.addButton(tr("Later"), QMessageBox.RejectRole)
        box.setDefaultButton(now_btn)
        box.exec()
        if box.clickedButton() is not now_btn:
            return
        reopen = self.edit_path if self.editing and self.edit_path else self.current_path
        self._restart_args = [str(reopen)] if reopen else []
        if not self.close():            # the user kept unsaved changes open
            self._restart_args = None

    # ------------------------------------------------------------ documents
    def _show_welcome(self):
        self.view.image_bytes = {}
        dir_ = "rtl" if language() == "he" else "ltr"
        self.view.setHtml(
            f"<div align='center' dir='{dir_}' style='color:#777'><br><br><br>"
            "<p style='font-size:18pt; color:#2b579a'>Doc Reader</p>"
            "<p>" + tr("Open a Word document with <b>Ctrl+O</b>, or drag a file into this window.") + "</p>"
            "<p>" + tr("Start a new document with <b>Ctrl+N</b>.") + "</p>"
            "<p style='font-size:9pt'>" + tr("Supported:") + " " + ext_list() + "</p></div>"
        )
        self.view.center_page()

    def open_dialog(self):
        start = str(self.current_path.parent) if self.current_path else self.settings.value(
            "last_dir", str(Path.home() / "Documents")
        )
        path, _ = QFileDialog.getOpenFileName(self, tr("Open Word document"), start, file_filter())
        if path:
            self.open_path(path)

    def open_path(self, path: str | os.PathLike, scroll_to: int | None = None) -> bool:
        if not self._confirm_discard():
            return False
        path = Path(path)
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            stamp = disk_stamp(path)
            data = read_file(path)
            doc = load_bytes(data)
        except LoadError as exc:
            QApplication.restoreOverrideCursor()
            QMessageBox.warning(self, APP_NAME, tr("Cannot open “{name}”.\n\n{error}", name=path.name, error=exc))
            return False
        except Exception as exc:  # unexpected - never crash the viewer
            QApplication.restoreOverrideCursor()
            QMessageBox.critical(self, APP_NAME, tr("Cannot open “{name}”.\n\nUnexpected error: {error}", name=path.name, error=repr(exc)))
            return False
        try:
            self._leave_edit_mode()
            self.view.show_document(doc)
        finally:
            QApplication.restoreOverrideCursor()

        self.current_path = path.resolve()
        self.current_bytes = data
        self.current_stamp = stamp
        self.settings.setValue("last_dir", str(self.current_path.parent))
        self._add_recent(str(self.current_path))
        self._set_notice(self.notice, doc.notices)
        self.statusBar().showMessage(f"{doc.kind}  •  {iso(self.current_path)}")
        self._update_actions()
        self._update_title()
        self.view.setFocus()
        if scroll_to is not None:
            QTimer.singleShot(0, lambda: self.view.verticalScrollBar().setValue(scroll_to))
        return True

    @staticmethod
    def _set_notice(label: QLabel, notices: list[str]):
        if notices:
            label.setText("ⓘ  " + "  ".join(notices[:3]))
            label.setToolTip("\n".join(notices))
            label.show()
        else:
            label.hide()

    def reload(self):
        if self.current_path and not self.editing:
            self.open_path(self.current_path, self.view.verticalScrollBar().value())

    def show_in_folder(self):
        path = self.edit_path if self.editing and self.edit_path else self.current_path
        if path:
            import subprocess
            subprocess.Popen(["explorer", "/select,", str(path)])

    def open_backups(self):
        BACKUP_DIR.mkdir(parents=True, exist_ok=True)
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(BACKUP_DIR)))

    def copy(self):
        if self.editing:
            self.editor.copy()
        else:
            self.view.copy_selection()

    def copy_all(self):
        QApplication.clipboard().setText(strip_direction_marks(self._active_text().toPlainText()))
        self.statusBar().showMessage(tr("All text copied to the clipboard."), 3000)

    def reset_zoom(self):
        self.view.zoom(-self.view.zoom_steps)

    def print_doc(self):
        from PySide6.QtPrintSupport import QPrintDialog, QPrinter

        printer = QPrinter(QPrinter.HighResolution)
        dialog = QPrintDialog(printer, self)
        if dialog.exec() == QPrintDialog.Accepted:
            doc = self._active_text().document().clone()
            root = doc.rootFrame()
            fmt = root.frameFormat()
            fmt.setLeftMargin(0)
            fmt.setRightMargin(0)
            root.setFrameFormat(fmt)
            doc.print_(printer)

    def _update_title(self):
        if self.editing:
            name = self.edit_path.name if self.edit_path else self.edit_suggested_name
            star = "*" if self.editor.document().isModified() else ""
            self.setWindowTitle(star + tr("{name} (editing)", name=name) + f" - {APP_NAME}")
        elif self.current_path:
            self.setWindowTitle(f"{self.current_path.name} - {APP_NAME}")
        else:
            self.setWindowTitle(APP_NAME)

    # -------------------------------------------------------------- editing
    def _enter_edit_mode(self, model: EditableDocx, path: Path | None, stamp, suggested: str,
                         notices: list[str]):
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            self.editor.load_model(model)
        finally:
            QApplication.restoreOverrideCursor()
        self.edit_model = model
        self.edit_path = path
        self.edit_stamp = stamp
        self.edit_suggested_name = suggested
        if self.editor.has_locked:
            notices = notices + [tr(
                "Grey paragraphs contain tracked changes or complex fields; "
                "Doc Reader keeps them exactly as they are, so leave them unchanged."
            )]
        self._set_notice(self.edit_notice, notices)
        self.editing = True
        self.stack.setCurrentIndex(1)
        self.toolbar.show()
        self.toolbar.refresh()
        self.find_bar.view = self.editor
        self._update_actions()
        self._update_title()
        self.editor.setFocus()

    def _leave_edit_mode(self):
        if not self.editing:
            return
        self.editing = False
        self.edit_model = None
        self.edit_path = None
        self.toolbar.hide()
        self.stack.setCurrentIndex(0)
        self.find_bar.view = self.view
        self.editor.document().setModified(False)
        self.editor.clear()
        self.editor.document().clearUndoRedoStacks()
        self._update_actions()
        self._update_title()

    def new_document(self):
        if not self._confirm_discard():
            return
        self._leave_edit_mode()
        self._enter_edit_mode(EditableDocx.blank(), None, None, "Document.docx", [])

    def start_editing(self):
        if self.editing or self.current_path is None or self.current_bytes is None:
            return
        path = self.current_path
        is_ooxml = self.current_bytes.startswith(b"PK") and path.suffix.lower() in OOXML_EXTENSIONS
        if is_ooxml:
            try:
                model = EditableDocx(self.current_bytes)
            except Exception as exc:
                QMessageBox.warning(self, APP_NAME, tr("Doc Reader can't edit this document.\n\n{error}", error=exc))
                return
            self._enter_edit_mode(model, path, self.current_stamp, path.name, [])
            return

        answer = QMessageBox.question(
            self, APP_NAME,
            tr("“{name}” is in an older format that Doc Reader can only read as text.\n\n"
               "You can edit its text as a new .docx document. The original file is not changed; "
               "you choose where to save the new one.\n\nContinue?", name=path.name),
        )
        if answer != QMessageBox.Yes:
            return
        text = strip_direction_marks(self.view.toPlainText())
        model = text_document(text)
        self._enter_edit_mode(
            model, None, None, path.stem + ".docx",
            [tr("New .docx made from the text of “{name}”. Use Save to choose where to keep it.", name=path.name)],
        )
        # it's new content, so closing without saving should ask
        self.editor.document().setModified(True)

    def stop_editing(self):
        if not self.editing or not self._confirm_discard():
            return
        self._leave_edit_mode()
        self.view.setFocus()

    def _confirm_discard(self) -> bool:
        """True if it's fine to throw away the editor's content."""
        if not self.editing or not self.editor.document().isModified():
            return True
        name = self.edit_path.name if self.edit_path else self.edit_suggested_name
        box = QMessageBox(QMessageBox.Warning, APP_NAME,
                          tr("Save the changes to “{name}”?", name=name), parent=self)
        save_btn = box.addButton(tr("Save"), QMessageBox.AcceptRole)
        box.addButton(tr("Don't Save"), QMessageBox.DestructiveRole)
        cancel_btn = box.addButton(tr("Cancel"), QMessageBox.RejectRole)
        box.setDefaultButton(save_btn)
        box.exec()
        clicked = box.clickedButton()
        if clicked is cancel_btn or clicked is None:
            return False
        if clicked is save_btn:
            return self.save()
        return True        # the caller leaves edit mode, which drops the changes

    # ----------------------------------------------------------------- saving
    def _build_bytes(self) -> bytes | None:
        try:
            data, warnings = self.edit_model.save(self.editor.items(), self.editor.load_sigs)
        except SaveError as exc:
            QMessageBox.warning(self, APP_NAME, tr("The document was not saved.\n\n{error}", error=exc))
            return None
        except Exception as exc:
            QMessageBox.critical(self, APP_NAME, tr("The document was not saved (unexpected error).\n\n{error}", error=repr(exc)))
            return None
        if warnings:
            QMessageBox.information(self, APP_NAME, tr("Saved with notes:") + "\n\n• " + "\n• ".join(warnings))
        return data

    @staticmethod
    def _validate(data: bytes) -> None:
        EditableDocx(data)          # our own reader must accept it
        load_bytes(data)            # and so must the viewer

    def save(self) -> bool:
        if not self.editing:
            return False
        if self.edit_path is None:
            return self.save_as()
        path = self.edit_path
        now = disk_stamp(path)
        if now is not None and self.edit_stamp is not None and now != self.edit_stamp:
            box = QMessageBox(QMessageBox.Warning, APP_NAME,
                              tr("“{name}” was changed by another program after you opened it.\n\n"
                                 "Saving now would replace those changes.", name=path.name), parent=self)
            over = box.addButton(tr("Replace Anyway"), QMessageBox.DestructiveRole)
            as_btn = box.addButton(tr("Save As…"), QMessageBox.AcceptRole)
            box.addButton(tr("Cancel"), QMessageBox.RejectRole)
            box.setDefaultButton(as_btn)
            box.exec()
            if box.clickedButton() is as_btn:
                return self.save_as()
            if box.clickedButton() is not over:
                return False
            return self._write(path, force_backup=True)
        return self._write(path)

    def save_as(self) -> bool:
        if not self.editing:
            return False
        ext = ".docx"
        if self.edit_path is not None and self.edit_path.suffix.lower() in OOXML_EXTENSIONS:
            ext = self.edit_path.suffix.lower()
        folder = (self.edit_path.parent if self.edit_path else
                  self.current_path.parent if self.current_path else
                  Path(self.settings.value("last_dir", str(Path.home() / "Documents"))))
        name = self.edit_path.name if self.edit_path else Path(self.edit_suggested_name).stem + ext
        kind = tr({".docx": "Word document", ".docm": "Word macro-enabled document",
                   ".dotx": "Word template", ".dotm": "Word macro-enabled template"}[ext])
        chosen, _ = QFileDialog.getSaveFileName(self, tr("Save As"), str(folder / name),
                                                f"{kind} (*{ext})")
        if not chosen:
            return False
        target = Path(chosen)
        if target.suffix.lower() != ext:   # the content type must match the extension
            target = (target.with_suffix(ext) if target.suffix.lower() in OOXML_EXTENSIONS
                      else target.with_name(target.name + ext))
            if target.exists():
                answer = QMessageBox.question(self, APP_NAME, tr("“{name}” already exists. Replace it?", name=target.name))
                if answer != QMessageBox.Yes:
                    return False
        return self._write(target)

    def _write(self, target: Path, force_backup: bool = False) -> bool:
        data = self._build_bytes()
        if data is None:
            return False
        target = target.resolve() if target.exists() else Path(os.path.abspath(target))
        key = str(target).lower()
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            backup = write_document(target, data, self._validate, backup=force_backup or key not in self.backed_up)
        except WriteError as exc:
            QApplication.restoreOverrideCursor()
            QMessageBox.warning(self, APP_NAME, tr("The document was not saved.\n\n{error}", error=exc))
            return False
        QApplication.restoreOverrideCursor()
        self.backed_up.add(key)

        # Re-read what is now on disk so further edits and saves start from it.
        cursor_pos = self.editor.textCursor().position()
        scroll = self.editor.verticalScrollBar().value()
        stamp = disk_stamp(target)
        model = EditableDocx(data)
        self.editor.load_model(model)
        cur = self.editor.textCursor()
        cur.setPosition(min(cursor_pos, self.editor.document().characterCount() - 1))
        self.editor.setTextCursor(cur)
        QTimer.singleShot(0, lambda: self.editor.verticalScrollBar().setValue(scroll))
        self.edit_model = model
        self.edit_path = target
        self.edit_stamp = stamp
        if not self.editor.has_locked:
            self.edit_notice.hide()

        # keep the viewer side in step
        try:
            self.view.show_document(load_bytes(data))
            self.current_path = target
            self.current_bytes = data
            self.current_stamp = stamp
            self.notice.hide()
        except LoadError:
            pass
        self._add_recent(str(target))
        self.settings.setValue("last_dir", str(target.parent))
        if backup is not None:
            msg = tr("Saved {path}   •   the previous version was copied to the backups folder", path=target)
        else:
            msg = tr("Saved {path}", path=target)
        self.statusBar().showMessage(msg, 8000)
        self._update_actions()
        self._update_title()
        return True

    # ---------------------------------------------------------------- recent
    def _recent(self) -> list[str]:
        value = self.settings.value("recent", [])
        if isinstance(value, str):
            value = [value]
        return list(value or [])

    def _add_recent(self, path: str):
        items = [p for p in self._recent() if p.lower() != path.lower()]
        items.insert(0, path)
        self.settings.setValue("recent", items[:MAX_RECENT])

    def _fill_recent(self):
        self.recent_menu.clear()
        items = self._recent()
        if not items:
            act = self.recent_menu.addAction(tr("(none)"))
            act.setEnabled(False)
            return
        for i, p in enumerate(items, 1):
            act = self.recent_menu.addAction(f"&{i % 10}  {p}")
            act.triggered.connect(lambda _=False, p=p: self.open_path(p))
        self.recent_menu.addSeparator()
        self.recent_menu.addAction(tr("Clear list"), lambda: self.settings.setValue("recent", []))

    # --------------------------------------------------------- registration
    def register_types(self):
        if not getattr(sys, "frozen", False):
            QMessageBox.information(
                self, APP_NAME,
                tr("File types can only be registered from the installed DocReader.exe "
                   "(not when running from source)."),
            )
            return
        try:
            registration.register()
        except OSError as exc:
            QMessageBox.critical(self, APP_NAME, tr("Registration failed: {error}", error=exc))
            return
        QMessageBox.information(
            self, APP_NAME,
            tr("Doc Reader is now registered for: {exts}.\n\n"
               "Windows requires you to confirm the default app yourself. "
               "Settings will open on Doc Reader's page: click each file type "
               "(.docx, .doc, …) and choose Doc Reader.\n\n"
               "Alternatively: right-click any Word file → Open with → Choose another app → "
               "Doc Reader → Always.", exts=ext_list()),
        )
        try:
            registration.open_default_apps_settings()
        except OSError:
            pass

    def unregister_types(self):
        try:
            registration.unregister()
        except OSError as exc:
            QMessageBox.critical(self, APP_NAME, tr("Failed: {error}", error=exc))
            return
        QMessageBox.information(self, APP_NAME, tr("Doc Reader is no longer registered for Word files."))

    def about(self):
        QMessageBox.about(
            self, tr("About {app}", app=APP_NAME),
            ("‏" if language() == "he" else "")      # lay the box out right-to-left
            + f"<b>{APP_NAME}</b> {VERSION}<br>" + tr("A simple viewer and editor for Microsoft Word documents.")
            + "<br><br>" + tr("Formats:") + " " + ext_list() + "<br><br>"
            + tr("Older .doc and .rtf files are shown as text only; editing them creates a new .docx.") + "<br><br>"
            + tr("When you save over a file, the previous version is first copied to:")
            + "<br>" + iso(BACKUP_DIR),
        )

    # --------------------------------------------------------- drag & drop
    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event):
        for url in event.mimeData().urls():
            if url.isLocalFile():
                self.open_path(url.toLocalFile())
                break

    def closeEvent(self, event):
        if not self._confirm_discard():
            event.ignore()
            return
        self.settings.setValue("geometry", self.saveGeometry())
        super().closeEvent(event)
        if self._restart_args is not None:
            if getattr(sys, "frozen", False):
                program, args = sys.executable, []
            else:
                program = sys.executable
                args = [str(Path(__file__).resolve().parent.parent / "main.py")]
            QProcess.startDetached(program, args + self._restart_args,
                                   str(Path(__file__).resolve().parent.parent))
            self._restart_args = None


def apply_language(app: QApplication, code: str) -> None:
    """Set the interface language. Call before the main window is created."""
    set_language(code)
    if language() == "he":
        # Qt's own Hebrew texts: standard buttons, colour/print dialogs, the
        # editor's right-click menu
        translator = QTranslator(app)
        if translator.load("qtbase_he", QLibraryInfo.path(QLibraryInfo.TranslationsPath)):
            app.installTranslator(translator)
        app.setLayoutDirection(Qt.RightToLeft)
    else:
        app.setLayoutDirection(Qt.LeftToRight)


def main(argv: list[str] | None = None) -> int:
    argv = list(sys.argv if argv is None else argv)

    if "--register" in argv:
        registration.register()
        return 0
    if "--unregister" in argv:
        registration.unregister()
        return 0

    if sys.platform == "win32":
        try:  # own taskbar icon/group instead of python.exe's
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_ID)
        except Exception:
            pass

    app = QApplication(argv)
    app.setApplicationName(APP_NAME)
    app.setWindowIcon(make_app_icon())
    apply_language(app, str(QSettings(APP_ID, APP_ID).value("language", "en")))

    win = MainWindow()
    win.show()
    files = [a for a in argv[1:] if not a.startswith("--")]
    if files:
        win.open_path(files[0])
    return app.exec()

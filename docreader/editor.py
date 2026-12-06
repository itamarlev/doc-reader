"""The editing view: shows an EditableDocx in a QTextEdit and reads it back.

Each paragraph block carries the id of the Word paragraph it came from
(block-format property).  Qt copies block formats when a paragraph is split,
so several blocks can carry the same id; EditableDocx.save() decides which
one keeps the original paragraph.
"""

from __future__ import annotations

import secrets

from PySide6.QtCore import QMimeData, QPoint, Qt, QTimer, Signal
from PySide6.QtGui import (
    QAction, QColor, QFont, QImage, QKeySequence, QPainter, QSyntaxHighlighter, QTextBlockFormat,
    QTextCharFormat, QTextCursor, QTextDocument, QTextDocumentFragment, QTextFormat,
    QTextImageFormat, QTextListFormat, QTextTableCellFormat, QTextTableFormat,
)
from PySide6.QtWidgets import (
    QColorDialog, QComboBox, QMenu, QSizePolicy, QTextEdit, QToolBar, QToolButton, QWidget,
)

from . import spellcheck
from .docx_edit import Cell, EditableDocx, OpaqueSeg, Para, ParaState, Table, TextSeg
from .i18n import tr
from .keyboard import KeyboardButton
from .ooxml import HEADING_TEMPLATE, RunFmt, is_complex_script

PID = QTextFormat.UserProperty + 1        # block: original paragraph id
LOCK = QTextFormat.UserProperty + 2       # block: not editable (tracked changes...)
FILLER = QTextFormat.UserProperty + 3     # block: Qt-only empty block (before a table)
RPR = QTextFormat.UserProperty + 10       # char: original run-properties index
LINK = QTextFormat.UserProperty + 11      # char: hyperlink index
CS = QTextFormat.UserProperty + 12        # char: complex-script formatting
TID = QTextFormat.UserProperty + 20       # table: original table id
CID = QTextFormat.UserProperty + 21       # cell: original cell id

OPAQUE_PREFIX = "opq:"
MAX_IMAGE_WIDTH = 600

_ALIGN_TO_QT = {"start": Qt.AlignLeft, "end": Qt.AlignRight,
                "center": Qt.AlignHCenter, "both": Qt.AlignJustify}

_LIST_STYLES = {
    "bullet": QTextListFormat.ListDisc, "decimal": QTextListFormat.ListDecimal,
    "lowerLetter": QTextListFormat.ListLowerAlpha, "upperLetter": QTextListFormat.ListUpperAlpha,
    "lowerRoman": QTextListFormat.ListLowerRoman, "upperRoman": QTextListFormat.ListUpperRoman,
}
_BULLET_STYLES = {QTextListFormat.ListDisc, QTextListFormat.ListCircle, QTextListFormat.ListSquare}


# --------------------------------------------------------------------------- #
# formats

def char_format(fmt: RunFmt, rpr=None, link=None, cs=False) -> QTextCharFormat:
    cf = QTextCharFormat()
    cf.setFontWeight(QFont.Bold if fmt.bold else QFont.Normal)
    cf.setFontItalic(fmt.italic)
    cf.setFontUnderline(fmt.underline)
    cf.setFontPointSize(fmt.size)
    if fmt.color:
        cf.setForeground(QColor("#" + fmt.color))
    if rpr is not None:
        cf.setProperty(RPR, rpr)
    if link is not None:
        cf.setProperty(LINK, link)
    if cs:
        cf.setProperty(CS, True)
    return cf


def run_fmt_of(cf: QTextCharFormat, default_size: float) -> RunFmt:
    color = None
    if cf.hasProperty(QTextFormat.ForegroundBrush):
        brush = cf.foreground()
        if brush.style() != Qt.NoBrush:
            color = brush.color().name()[1:].upper()
    size = cf.fontPointSize() or default_size
    return RunFmt(bold=cf.fontWeight() >= QFont.DemiBold, italic=cf.fontItalic(),
                  underline=cf.fontUnderline(), size=size, color=color)


def block_format(para: Para) -> QTextBlockFormat:
    bf = QTextBlockFormat()
    if para.pid is not None:
        bf.setProperty(PID, para.pid)
    bf.setHeadingLevel(para.state.heading)
    bf.setAlignment(_ALIGN_TO_QT.get(para.state.align, Qt.AlignLeft))
    bf.setLayoutDirection(Qt.RightToLeft if para.state.rtl else Qt.LeftToRight)
    bf.setBottomMargin(6)
    if para.locked:
        bf.setProperty(LOCK, True)
        bf.setBackground(QColor("#ececec"))
    return bf


def state_of(block) -> ParaState:
    bf = block.blockFormat()
    a = int(bf.alignment()) & int(Qt.AlignHorizontal_Mask) & ~int(Qt.AlignAbsolute)
    align = {int(Qt.AlignHCenter): "center", int(Qt.AlignJustify): "both",
             int(Qt.AlignRight): "end"}.get(a, "start")
    d = bf.layoutDirection()
    if d == Qt.RightToLeft:
        rtl = True
    elif d == Qt.LeftToRight:
        rtl = False
    else:
        rtl = block.textDirection() == Qt.RightToLeft
    lst = block.textList()
    kind, level = None, 0
    if lst is not None:
        kind = "bullet" if lst.format().style() in _BULLET_STYLES else "number"
        level = max(0, lst.format().indent() - 1)
    return ParaState(heading=bf.headingLevel(), list_kind=kind, list_level=level,
                     align=align, rtl=rtl)


def _label(label: str) -> str:
    """Our own '[picture]'-style labels are translated; text taken from the
    document (a field's result) is shown as it is."""
    return tr(label) if label.startswith("[") and label.endswith("]") else label


def _chip(text: str) -> QImage:
    f = QFont("Segoe UI", 8)
    from PySide6.QtGui import QFontMetrics
    w = QFontMetrics(f).horizontalAdvance(text) + 10
    img = QImage(max(w, 14), 16, QImage.Format_ARGB32)
    img.fill(Qt.transparent)
    p = QPainter(img)
    p.setRenderHint(QPainter.Antialiasing)
    p.setBrush(QColor("#e4e8ef"))
    p.setPen(QColor("#9aa6b8"))
    p.drawRoundedRect(0, 0, img.width() - 1, 15, 4, 4)
    p.setFont(f)
    p.setPen(QColor("#3d4a5c"))
    p.drawText(img.rect(), Qt.AlignCenter, text)
    p.end()
    return img


# --------------------------------------------------------------------------- #
# building the Qt document from the model

class _Builder:
    def __init__(self, model: EditableDocx, qdoc: QTextDocument):
        self.model = model
        self.qdoc = qdoc
        self.lists: dict = {}

    def build(self):
        self.qdoc.clear()
        for i, op in enumerate(self.model.opaques):
            img = None
            if op.image:
                img = QImage.fromData(op.image)
                if img.isNull():
                    img = None
                elif op.width and op.height:
                    img = img.scaled(min(op.width, MAX_IMAGE_WIDTH),
                                     int(op.height * min(1.0, MAX_IMAGE_WIDTH / op.width)),
                                     Qt.KeepAspectRatio, Qt.SmoothTransformation)
                elif img.width() > MAX_IMAGE_WIDTH:
                    img = img.scaledToWidth(MAX_IMAGE_WIDTH, Qt.SmoothTransformation)
            if img is None:
                img = _chip(_label(op.label)[:40])
            self.qdoc.addResource(QTextDocument.ImageResource, f"{OPAQUE_PREFIX}{i}", img)
        cursor = QTextCursor(self.qdoc)
        self._add_items(cursor, self.model.items, "body")

    def _add_items(self, cursor: QTextCursor, items, container_key):
        fresh = True                      # cursor sits in an empty, unused block
        for item in items:
            if isinstance(item, Para):
                if fresh:
                    cursor.setBlockFormat(block_format(item))
                    cursor.setBlockCharFormat(QTextCharFormat())
                else:
                    cursor.insertBlock(block_format(item), QTextCharFormat())
                self._fill_para(cursor, item, container_key)
                fresh = False
            elif isinstance(item, Table):
                if fresh:                 # Qt keeps this empty block before the table
                    bf = QTextBlockFormat()
                    bf.setProperty(FILLER, True)
                    cursor.setBlockFormat(bf)
                cursor = self._add_table(cursor, item)
                fresh = True              # the block after a table is Qt's own
        if fresh and items:
            bf = cursor.blockFormat()
            bf.setProperty(FILLER, True)
            cursor.setBlockFormat(bf)
        return cursor

    def _fill_para(self, cursor, para: Para, container_key):
        if para.state.list_kind:
            key = (container_key, para.list_id or para.state.list_kind, para.state.list_level)
            lst = self.lists.get(key)
            if lst is None:
                lf = QTextListFormat()
                lf.setStyle(_LIST_STYLES.get(para.list_format, QTextListFormat.ListDisc
                                             if para.state.list_kind == "bullet"
                                             else QTextListFormat.ListDecimal))
                lf.setIndent(para.state.list_level + 1)
                self.lists[key] = cursor.createList(lf)
            else:
                lst.add(cursor.block())
        for seg in para.segs:
            if isinstance(seg, TextSeg):
                cursor.insertText(seg.text, char_format(seg.fmt, seg.rpr, seg.link, seg.cs))
            else:
                op = self.model.opaques[seg.oid]
                fmt = QTextImageFormat()
                fmt.setName(f"{OPAQUE_PREFIX}{seg.oid}")
                fmt.setToolTip(_label(op.label))
                cursor.insertImage(fmt)

    def _add_table(self, cursor, table: Table) -> QTextCursor:
        tf = QTextTableFormat()
        tf.setBorder(1)
        tf.setBorderBrush(QColor("#a0a0a0"))
        tf.setCellPadding(4)
        tf.setCellSpacing(0)
        tf.setBorderCollapse(True)
        if table.tid is not None:
            tf.setProperty(TID, table.tid)
        qt = cursor.insertTable(max(table.rows, 1), max(table.cols, 1), tf)
        placed = []
        for cell in table.cells:
            col = table.cols - cell.col - cell.colspan if table.rtl else cell.col
            col = max(0, min(col, table.cols - 1))
            rowspan = min(cell.rowspan, table.rows - cell.row)
            colspan = min(cell.colspan, table.cols - col)
            if rowspan > 1 or colspan > 1:
                qt.mergeCells(cell.row, col, rowspan, colspan)
            placed.append((cell, col))
        for cell, col in placed:
            qcell = qt.cellAt(cell.row, col)
            cf = qcell.format().toTableCellFormat()
            if cell.cid is not None:
                cf.setProperty(CID, cell.cid)
            qcell.setFormat(cf)
            self._add_items(qcell.firstCursorPosition(), cell.items, cell.cid or id(cell))
        after = qt.lastCursorPosition()
        after.movePosition(QTextCursor.NextBlock)
        return after


# --------------------------------------------------------------------------- #
# reading the Qt document back

def extract(qdoc: QTextDocument, default_size: float = 11.0) -> list:
    return _extract_frame(qdoc.rootFrame().begin(), default_size)


def _extract_frame(it, default_size) -> list:
    items = []
    while not it.atEnd():
        frame = it.currentFrame()
        block = it.currentBlock()
        if frame is not None:
            if type(frame).__name__ == "QTextTable":
                items.append(_extract_table(frame, default_size))
        elif block.isValid():
            para = _extract_block(block, default_size)
            if para is not None:
                items.append(para)
        it += 1
    return items


def _extract_table(qt, default_size) -> Table:
    cells = []
    for r in range(qt.rows()):
        for c in range(qt.columns()):
            cell = qt.cellAt(r, c)
            if cell.row() != r or cell.column() != c:
                continue
            cid = cell.format().property(CID)
            cells.append(Cell(cid, r, c, cell.rowSpan(), cell.columnSpan(),
                              _extract_frame(cell.begin(), default_size)))
    return Table(qt.format().property(TID), qt.rows(), qt.columns(), False, cells)


def _extract_block(block, default_size) -> Para | None:
    bf = block.blockFormat()
    if bf.property(FILLER) and not block.text():
        return None
    segs = []
    it = block.begin()
    while not it.atEnd():
        frag = it.fragment()
        cf = frag.charFormat()
        if cf.isImageFormat():
            name = cf.toImageFormat().name()
            if name.startswith(OPAQUE_PREFIX):
                for _ in frag.text():
                    segs.append(OpaqueSeg(int(name[len(OPAQUE_PREFIX):])))
        else:
            text = frag.text().replace("￼", "")
            if text:
                segs.append(TextSeg(text, run_fmt_of(cf, default_size), cf.property(RPR),
                                    cf.property(LINK), bool(cf.property(CS))))
        it += 1
    return Para(bf.property(PID), state_of(block), segs, bool(bf.property(LOCK)))


# --------------------------------------------------------------------------- #
# spelling

class SpellHighlighter(QSyntaxHighlighter):
    """Red wavy underline under misspelled words.  These are layout-only
    formats: they never enter the document, its undo history or the file."""

    BATCH = 150          # new words checked per step (~50 ms), keeps typing smooth

    def __init__(self, service, parent=None):
        super().__init__(parent)
        self.service = service
        self.fmt = QTextCharFormat()
        self.fmt.setUnderlineStyle(QTextCharFormat.SpellCheckUnderline)
        self.fmt.setUnderlineColor(QColor("#e0201b"))
        # words not checked yet are looked up a batch at a time in the
        # background; their paragraphs are redrawn when all are done
        self._queue: dict = {}
        self._dirty: list = []
        self._timer = QTimer(self)
        self._timer.setInterval(0)
        self._timer.timeout.connect(self._work)
        # caret_fn() gives the live (block number, position) of the caret:
        # the word it sits at the end of is still being typed, so it isn't
        # marked yet; when the caret moves away that paragraph is redrawn
        self.caret_fn = None
        self.caret: tuple[int, int] | None = None
        # Our own reference: calling QSyntaxHighlighter's document getter from
        # Python (PySide 6.12) corrupts the document's wrapper, and the next
        # QTextDocument.clear() then makes rootFrame() hang.
        self._doc: QTextDocument | None = None

    def attach(self, doc: QTextDocument | None):
        self.reset()
        self._doc = doc
        self.setDocument(doc)

    def reset(self):
        self._timer.stop()
        self._queue.clear()
        self._dirty.clear()
        self.caret = None

    def move_caret(self, caret):
        old, self.caret = self.caret, caret
        doc = self._doc
        if doc is None or old is None or old == caret:
            return
        block = doc.findBlockByNumber(old[0])
        if block.isValid():
            self.rehighlightBlock(block)

    def highlightBlock(self, text):
        if self.currentBlock().blockFormat().property(LOCK):
            return
        errs, pending = self.service.lookup(text)
        typing_at = None
        caret = self.caret_fn() if self.caret_fn else None
        if caret is not None and caret[0] == self.currentBlock().blockNumber():
            typing_at = caret[1]
        for start, length in errs:
            if typing_at is not None and start < typing_at == start + length:
                continue
            self.setFormat(start, length, self.fmt)
        if pending:
            for key in pending:
                self._queue[key] = None
            self._dirty.append(self.currentBlock().blockNumber())
            if not self._timer.isActive():
                self._timer.start()

    def _work(self):
        batch = []
        for key in self._queue:
            batch.append(key)
            if len(batch) >= self.BATCH:
                break
        for key in batch:
            del self._queue[key]
        self.service.check_pairs(batch)
        if self._queue:
            return
        self._timer.stop()
        dirty, self._dirty = self._dirty, []
        if self._doc is None:
            return
        # (numbers may have shifted with edits; redrawing an extra paragraph
        # is harmless)
        for n in sorted(set(dirty)):
            block = self._doc.findBlockByNumber(n)
            if block.isValid():
                self.rehighlightBlock(block)


# --------------------------------------------------------------------------- #
# the editor widget

class DocEditor(QTextEdit):
    """Rich-text editor bound to an EditableDocx."""

    formatChanged = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.model: EditableDocx | None = None
        self.load_sigs: dict = {}
        self.default_size = 11.0
        self._clip_token = ""
        self._clip_fragment: QTextDocumentFragment | None = None
        self.setAcceptRichText(True)
        # Paragraphs carry their own direction; the widget stays left-to-right
        # even in the Hebrew interface (the layout fixes below assume it).
        self.setLayoutDirection(Qt.LeftToRight)
        self.document().setDocumentMargin(28)
        self.setStyleSheet("QTextEdit { background: #e9ebee; border: none; }")
        self.viewport().setStyleSheet("background: #ffffff; color: #1b1b1b;")
        self.setFont(QFont("Calibri", 11))
        # Text always wraps to the window; with display scaling Qt can still
        # find a pixel of overflow and slide the page sideways at an RTL cursor.
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        hbar = self.horizontalScrollBar()
        hbar.valueChanged.connect(lambda v: v and hbar.setValue(0))
        self.cursorPositionChanged.connect(self.formatChanged)
        self.cursorPositionChanged.connect(self._caret_moved)
        self.spell: SpellHighlighter | None = None

    def _caret(self):
        c = self.textCursor()
        return c.block().blockNumber(), c.positionInBlock()

    def _caret_moved(self):
        if self.spell is not None:
            caret = self._caret()
            # after the edit that moved it has finished
            QTimer.singleShot(0, lambda: self.spell is not None and self.spell.move_caret(caret))

    # -- spelling --------------------------------------------------------------
    def set_spellcheck(self, on: bool) -> bool:
        """Turn the squiggles on or off; False if spell checking isn't available."""
        if on and self.spell is None:
            service = spellcheck.get_service()
            if service is None:
                return False
            self.spell = SpellHighlighter(service)
            self.spell.caret_fn = self._caret
            self._attach_spell()
        elif not on and self.spell is not None:
            self.spell.attach(None)
            self.spell.deleteLater()
            self.spell = None
        return True

    def _attach_spell(self):
        if self.spell is not None:
            self.spell.attach(self.document())

    def _misspelled_at(self, pos):
        if self.spell is None:
            return None
        c = self.cursorForPosition(pos)
        block = c.block()
        if block.blockFormat().property(LOCK):
            return None
        off = c.positionInBlock()
        for start, length in self.spell.service.errors(block.text()):
            if start <= off <= start + length:
                return block, start, length
        return None

    def _replace_word(self, block, start, length, text):
        doc = self.document()
        fc = QTextCursor(doc)
        fc.setPosition(block.position() + start + 1)
        fmt = fc.charFormat()                 # the word's own formatting
        c = QTextCursor(doc)
        c.setPosition(block.position() + start)
        c.setPosition(block.position() + start + length, QTextCursor.KeepAnchor)
        c.insertText(text, fmt)

    def _respell(self):
        if self.spell is not None:
            self.spell.rehighlight()

    def contextMenuEvent(self, event):
        menu = self.context_menu(QPoint(event.pos()))
        menu.exec(event.globalPos())
        menu.deleteLater()

    def context_menu(self, pos: QPoint) -> QMenu:
        """The right-click menu; spelling suggestions first when pos
        (viewport coordinates) is on a misspelled word."""
        doc_pos = QPoint(pos.x() + self.horizontalScrollBar().value(),
                         pos.y() + self.verticalScrollBar().value())
        menu = self.createStandardContextMenu(doc_pos)
        hit = self._misspelled_at(pos)
        if hit is not None:
            block, start, length = hit
            word = block.text()[start:start + length]
            service = self.spell.service
            first = menu.actions()[0] if menu.actions() else None
            extra = []
            suggestions = service.suggest(word)
            for s in suggestions:
                a = QAction(s, menu)
                f = a.font()
                f.setBold(True)
                a.setFont(f)
                a.triggered.connect(lambda _=False, s=s: self._replace_word(block, start, length, s))
                extra.append(a)
            if not suggestions:
                a = QAction(tr("(no suggestions)"), menu)
                a.setEnabled(False)
                extra.append(a)
            add = QAction(tr("Add to Dictionary"), menu)
            add.triggered.connect(lambda: (service.add(word), self._respell()))
            ign = QAction(tr("Ignore All"), menu)
            ign.triggered.connect(lambda: (service.ignore(word), self._respell()))
            extra += [add, ign]
            menu.insertActions(first, extra)
            menu.insertSeparator(first)
        return menu

    # -- load ----------------------------------------------------------------
    def load_model(self, model: EditableDocx) -> None:
        self.model = model
        st = model.styles
        self.default_size = st.run_format(st.default_para, None, False).size
        doc = self.document()
        if self.spell is not None:            # don't re-check on every insert
            self.spell.attach(None)
        doc.setUndoRedoEnabled(False)
        _Builder(model, doc).build()
        doc.setUndoRedoEnabled(True)
        doc.setModified(False)
        self.load_sigs = {p.pid: p.sig() for p in _iter_paras(extract(doc, self.default_size))
                          if p.pid is not None}
        self.moveCursor(QTextCursor.Start)
        self._attach_spell()

    def items(self) -> list:
        return extract(self.document(), self.default_size)

    @property
    def has_locked(self) -> bool:
        return bool(self.model and self.model.locked)

    # -- layout --------------------------------------------------------------
    def center_page(self, page_width=860):
        bar = self.verticalScrollBar()
        bar_w = bar.sizeHint().width() if bar.isVisible() else 0
        side = max(0, (self.width() - bar_w - page_width) // 2)
        if self.viewportMargins().left() != side:
            self.setViewportMargins(side, 0, side, 0)
        # Qt doesn't always re-flow the text after the margins change (e.g.
        # while the editor is hidden), which pushes right-aligned/RTL text past
        # the visible page. Pin the wrap width to the visible column.
        width = self.viewport().width()
        if self.lineWrapMode() != QTextEdit.FixedPixelWidth:
            self.setLineWrapMode(QTextEdit.FixedPixelWidth)
        if width > 0 and self.lineWrapColumnOrWidth() != width:
            self.setLineWrapColumnOrWidth(width)

    def showEvent(self, event):
        super().showEvent(event)
        self.center_page()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.center_page()

    def wheelEvent(self, event):
        if event.modifiers() & Qt.ControlModifier:     # no zoom while editing
            event.accept()
            return
        super().wheelEvent(event)

    # -- clipboard -----------------------------------------------------------
    def createMimeDataFromSelection(self) -> QMimeData:
        mime = super().createMimeDataFromSelection()
        self._clip_token = secrets.token_hex(8)
        self._clip_fragment = QTextDocumentFragment(self.textCursor())
        mime.setData("application/x-docreader-fragment", self._clip_token.encode())
        mime.setText(mime.text().replace(" ", "\n").replace(" ", "\n"))
        return mime

    def canInsertFromMimeData(self, source) -> bool:
        return source.hasText() or source.hasHtml() or super().canInsertFromMimeData(source)

    def insertFromMimeData(self, source) -> None:
        cursor = self.textCursor()
        cursor.beginEditBlock()
        try:
            token = bytes(source.data("application/x-docreader-fragment")).decode(errors="ignore")
            if token and token == self._clip_token and self._clip_fragment is not None:
                cursor.insertFragment(self._clip_fragment)     # our own copy: keep everything
            elif source.hasHtml():
                self._insert_sanitized_html(cursor, source.html())
            elif source.hasText():
                self._insert_plain(cursor, source.text())
        finally:
            cursor.endEditBlock()
        self.setTextCursor(cursor)

    def _base_format(self, cursor) -> QTextCharFormat:
        cf = QTextCharFormat(cursor.charFormat())
        if cf.isImageFormat():
            cf = QTextCharFormat()
            cf.setFontPointSize(self.default_size)
        for prop in (QTextFormat.ImageName, QTextFormat.ObjectType, LINK):
            cf.clearProperty(prop)
        return cf

    def _insert_plain(self, cursor, text: str):
        base = self._base_format(cursor)
        lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
        for i, line in enumerate(lines):
            if i:
                cursor.insertBlock()
            cursor.insertText(line, base)

    def _insert_sanitized_html(self, cursor, html: str):
        """Paste from other programs: keep text, paragraphs and the
        formatting we can save (bold, italic, underline, size, colour)."""
        base = self._base_format(cursor)
        tmp = QTextDocument()
        tmp.setHtml(html)
        block = tmp.begin()
        first = True
        while block.isValid():
            if not first:
                cursor.insertBlock()
            first = False
            it = block.begin()
            while not it.atEnd():
                frag = it.fragment()
                src = frag.charFormat()
                text = frag.text().replace("￼", "")
                if text:
                    cf = QTextCharFormat(base)
                    if src.hasProperty(QTextFormat.FontWeight):
                        cf.setFontWeight(QFont.Bold if src.fontWeight() >= QFont.DemiBold else QFont.Normal)
                    if src.hasProperty(QTextFormat.FontItalic):
                        cf.setFontItalic(src.fontItalic())
                    if src.hasProperty(QTextFormat.TextUnderlineStyle) or src.hasProperty(QTextFormat.FontUnderline):
                        cf.setFontUnderline(src.fontUnderline())
                    if src.fontPointSize() > 0:
                        cf.setFontPointSize(round(src.fontPointSize() * 2) / 2)
                    if src.hasProperty(QTextFormat.ForegroundBrush) and src.foreground().style() != Qt.NoBrush:
                        cf.setForeground(src.foreground().color())
                    cursor.insertText(text, cf)
                it += 1
            block = block.next()

    # -- typing ----------------------------------------------------------------
    def keyPressEvent(self, event):
        if event.key() in (Qt.Key_Return, Qt.Key_Enter) and not event.modifiers() & Qt.ShiftModifier:
            cursor = self.textCursor()
            bf = cursor.blockFormat()
            if bf.headingLevel() and cursor.atBlockEnd() and not cursor.hasSelection():
                # like Word: after a heading comes a normal paragraph
                cursor.beginEditBlock()
                new_bf = QTextBlockFormat(bf)
                new_bf.setHeadingLevel(0)
                cursor.insertBlock(new_bf, self._normal_char_format(cursor))
                cursor.endEditBlock()
                self.setTextCursor(cursor)
                return
        text = event.text()
        if text and text[0].isalpha() and not event.modifiers() & (Qt.ControlModifier | Qt.AltModifier):
            self._match_direction_to(text[0])
        super().keyPressEvent(event)

    def _match_direction_to(self, ch: str) -> None:
        """Like Word: the first letter typed into an empty paragraph sets its
        direction (Hebrew/Arabic -> right-to-left, other letters -> left-to-right)."""
        cursor = self.textCursor()
        block = cursor.block()
        if block.length() > 1 or cursor.hasSelection() or block.blockFormat().property(LOCK):
            return
        want = Qt.RightToLeft if is_complex_script(ch) else Qt.LeftToRight
        bf = block.blockFormat()
        if bf.layoutDirection() != want:
            bf.setLayoutDirection(want)
            cursor.setBlockFormat(bf)
            self.formatChanged.emit()

    def _normal_char_format(self, cursor) -> QTextCharFormat:
        st = self.model.styles if self.model else None
        if st is None:
            return QTextCharFormat()
        cs = bool(cursor.charFormat().property(CS))
        return char_format(st.run_format(st.default_para, None, cs), cs=cs)

    # -- formatting commands -----------------------------------------------------
    def _blocks_in_selection(self):
        c = self.textCursor()
        start, end = sorted((c.selectionStart(), c.selectionEnd()))
        block = self.document().findBlock(start)
        last = self.document().findBlock(end)
        while block.isValid():
            yield block
            if block == last:
                break
            block = block.next()

    def merge_char(self, cf: QTextCharFormat):
        cursor = self.textCursor()
        if not cursor.hasSelection():
            self.mergeCurrentCharFormat(cf)
            return
        cursor.mergeCharFormat(cf)
        self.formatChanged.emit()

    def toggle_bold(self):
        cf = QTextCharFormat()
        cf.setFontWeight(QFont.Normal if self.currentCharFormat().fontWeight() >= QFont.DemiBold else QFont.Bold)
        self.merge_char(cf)

    def toggle_italic(self):
        cf = QTextCharFormat()
        cf.setFontItalic(not self.currentCharFormat().fontItalic())
        self.merge_char(cf)

    def toggle_underline(self):
        cf = QTextCharFormat()
        cf.setFontUnderline(not self.currentCharFormat().fontUnderline())
        self.merge_char(cf)

    def set_size(self, size: float):
        if size <= 0:
            return
        cf = QTextCharFormat()
        cf.setFontPointSize(size)
        self.merge_char(cf)

    def set_color(self, color: QColor | None):
        cursor = self.textCursor()
        if color is None:                     # automatic
            def clear(c):
                f = c.charFormat()
                f.clearForeground()
                c.setCharFormat(f)
            if cursor.hasSelection():
                # walk fragments so other properties stay
                start, end = sorted((cursor.selectionStart(), cursor.selectionEnd()))
                cursor.beginEditBlock()
                pos = start
                while pos < end:
                    c = QTextCursor(self.document())
                    c.setPosition(pos)
                    c.movePosition(QTextCursor.NextCharacter, QTextCursor.KeepAnchor)
                    clear(c)
                    pos += 1
                cursor.endEditBlock()
            else:
                f = self.currentCharFormat()
                f.clearForeground()
                self.setCurrentCharFormat(f)
            return
        cf = QTextCharFormat()
        cf.setForeground(color)
        self.merge_char(cf)

    def set_alignment_visual(self, which: str):
        """which: left / center / right / justify (as seen on screen)."""
        cursor = self.textCursor()
        cursor.beginEditBlock()
        for block in list(self._blocks_in_selection()):
            rtl = state_of(block).rtl
            align = {"center": Qt.AlignHCenter, "justify": Qt.AlignJustify,
                     "left": Qt.AlignRight if rtl else Qt.AlignLeft,
                     "right": Qt.AlignLeft if rtl else Qt.AlignRight}[which]
            c = QTextCursor(block)
            bf = c.blockFormat()
            bf.setAlignment(align)
            c.setBlockFormat(bf)
        cursor.endEditBlock()
        self.formatChanged.emit()

    def set_direction(self, rtl: bool):
        cursor = self.textCursor()
        cursor.beginEditBlock()
        for block in list(self._blocks_in_selection()):
            c = QTextCursor(block)
            bf = c.blockFormat()
            bf.setLayoutDirection(Qt.RightToLeft if rtl else Qt.LeftToRight)
            c.setBlockFormat(bf)
        cursor.endEditBlock()
        self.formatChanged.emit()

    def set_heading(self, level: int):
        st = self.model.styles
        if level:
            sid = st.find_by_name(f"heading {level}")
        else:
            sid = st.default_para
        cursor = self.textCursor()
        cursor.beginEditBlock()
        for block in list(self._blocks_in_selection()):
            c = QTextCursor(block)
            bf = c.blockFormat()
            bf.setHeadingLevel(level)
            c.setBlockFormat(bf)
            # re-style the text the way Word would show the new style
            it = block.begin()
            spans = []
            while not it.atEnd():
                frag = it.fragment()
                if not frag.charFormat().isImageFormat():
                    spans.append((frag.position(), frag.length(), frag.charFormat()))
                it += 1
            for pos, length, cf in spans:
                rpr_idx = cf.property(RPR)
                rpr = self.model.rprs[rpr_idx] if rpr_idx is not None else None
                cs = bool(cf.property(CS))
                if level and sid is None:
                    size, color = HEADING_TEMPLATE.get(level, (12.0, "1F3763"))
                    base = st.run_format(st.default_para, rpr, cs)
                    fmt = RunFmt(True, base.italic, base.underline, size, color)
                else:
                    fmt = st.run_format(sid, rpr, cs)
                new = char_format(fmt, rpr_idx, cf.property(LINK), cs)
                sc = QTextCursor(self.document())
                sc.setPosition(pos)
                sc.setPosition(pos + length, QTextCursor.KeepAnchor)
                sc.setCharFormat(new)
        cursor.endEditBlock()
        self.formatChanged.emit()

    def toggle_list(self, kind: str):
        style = QTextListFormat.ListDisc if kind == "bullet" else QTextListFormat.ListDecimal
        cursor = self.textCursor()
        blocks = list(self._blocks_in_selection())
        all_in = all(b.textList() is not None and state_of(b).list_kind == kind for b in blocks)
        cursor.beginEditBlock()
        if all_in:
            for b in blocks:
                lst = b.textList()
                lst.remove(b)
                c = QTextCursor(b)
                bf = c.blockFormat()
                bf.setIndent(0)
                bf.setObjectIndex(-1)
                c.setBlockFormat(bf)
        else:
            target = None
            prev = blocks[0].previous()
            if prev.isValid() and prev.textList() is not None and state_of(prev).list_kind == kind:
                target = prev.textList()
            for b in blocks:
                cur = b.textList()
                if cur is not None:
                    cur.remove(b)
                if target is None:
                    lf = QTextListFormat()
                    lf.setStyle(style)
                    lf.setIndent(1)
                    target = QTextCursor(b).createList(lf)
                else:
                    target.add(b)
        cursor.endEditBlock()
        self.formatChanged.emit()


def _iter_paras(items):
    for it in items:
        if isinstance(it, Para):
            yield it
        elif isinstance(it, Table):
            for c in it.cells:
                yield from _iter_paras(c.items)


# --------------------------------------------------------------------------- #
# toolbar

_COLORS = ["000000", "C00000", "FF0000", "FFC000", "00B050", "0070C0", "002060", "7030A0", "808080"]


class EditToolbar(QToolBar):
    def __init__(self, editor: DocEditor, parent=None):
        super().__init__(tr("Formatting"), parent)
        self.editor = editor
        self.setMovable(False)
        self.setStyleSheet("QToolBar { spacing: 2px; padding: 3px; }")

        self.style_box = QComboBox()
        self.style_box.addItems([tr("Normal"), tr("Heading 1"), tr("Heading 2"), tr("Heading 3")])
        self.style_box.setToolTip(tr("Paragraph style"))
        self.style_box.activated.connect(lambda i: (editor.set_heading(i), editor.setFocus()))
        self.addWidget(self.style_box)
        self.addSeparator()

        def act(text, tip, slot, shortcut=None, checkable=False, bold=False, italic=False, underline=False):
            a = QAction(text, self)
            a.setToolTip(tip + (f"  ({shortcut})" if shortcut else ""))
            a.setCheckable(checkable)
            if shortcut:
                a.setShortcut(QKeySequence(shortcut))
                a.setShortcutContext(Qt.WidgetWithChildrenShortcut)
                editor.addAction(a)
            f = QFont()
            f.setBold(bold)
            f.setItalic(italic)
            f.setUnderline(underline)
            a.setFont(f)
            a.triggered.connect(lambda _=False: (slot(), editor.setFocus()))
            self.addAction(a)
            return a

        self.bold = act("B", tr("Bold"), editor.toggle_bold, "Ctrl+B", True, bold=True)
        self.italic = act("I", tr("Italic"), editor.toggle_italic, "Ctrl+I", True, italic=True)
        self.underline = act("U", tr("Underline"), editor.toggle_underline, "Ctrl+U", True, underline=True)

        self.size_box = QComboBox()
        self.size_box.setEditable(True)
        self.size_box.setFixedWidth(58)
        self.size_box.addItems([str(s) for s in (8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48)])
        self.size_box.setToolTip(tr("Font size"))
        self.size_box.lineEdit().returnPressed.connect(self._size_entered)
        self.size_box.activated.connect(lambda _i: self._size_entered())
        self.addWidget(self.size_box)

        color_btn = QToolButton()
        color_btn.setText("A")
        color_btn.setToolTip(tr("Text colour"))
        color_btn.setPopupMode(QToolButton.InstantPopup)
        f = color_btn.font()
        f.setBold(True)
        color_btn.setFont(f)
        menu = QMenu(color_btn)
        menu.addAction(tr("Automatic"), lambda: (editor.set_color(None), editor.setFocus()))
        for hexc in _COLORS:
            pm = QImage(14, 14, QImage.Format_ARGB32)
            pm.fill(QColor("#" + hexc))
            from PySide6.QtGui import QIcon, QPixmap
            a = menu.addAction(QIcon(QPixmap.fromImage(pm)), "#" + hexc)
            a.triggered.connect(lambda _=False, c=hexc: (editor.set_color(QColor("#" + c)), editor.setFocus()))
        menu.addAction(tr("More colours…"), self._more_colors)
        color_btn.setMenu(menu)
        self.addWidget(color_btn)
        self.addSeparator()

        act("⯇≡", tr("Align left"), lambda: editor.set_alignment_visual("left"))
        act("≡", tr("Center"), lambda: editor.set_alignment_visual("center"))
        act("≡⯈", tr("Align right"), lambda: editor.set_alignment_visual("right"))
        act("☰", tr("Justify"), lambda: editor.set_alignment_visual("justify"))
        self.addSeparator()
        act("¶←", tr("Right-to-left paragraph (Hebrew)"), lambda: editor.set_direction(True))
        act("→¶", tr("Left-to-right paragraph"), lambda: editor.set_direction(False))
        self.addSeparator()
        act(tr("• List"), tr("Bulleted list"), lambda: editor.toggle_list("bullet"))
        act(tr("1. List"), tr("Numbered list"), lambda: editor.toggle_list("number"))
        self.addSeparator()

        # spelling on/off (the main window keeps the setting and the menu copy)
        self.spell_act = QAction("abc✓", self)
        self.spell_act.setCheckable(True)
        self.spell_act.setToolTip(tr("Check spelling while typing (Hebrew and English)"))
        f = QFont()
        f.setUnderline(True)
        self.spell_act.setFont(f)
        self.addAction(self.spell_act)

        # keyboard language, at the far end
        spacer = QWidget()
        spacer.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
        self.addWidget(spacer)
        self.keyboard = None
        if KeyboardButton.usable():
            self.keyboard = KeyboardButton(self, after_switch=editor.setFocus)
            self.addWidget(self.keyboard)

        editor.formatChanged.connect(self.refresh)
        editor.currentCharFormatChanged.connect(lambda _f: self.refresh())

    def _size_entered(self):
        try:
            size = float(self.size_box.currentText().replace(",", "."))
        except ValueError:
            return
        if 1 <= size <= 400:
            self.editor.set_size(size)
            self.editor.setFocus()

    def _more_colors(self):
        c = QColorDialog.getColor(parent=self)
        if c.isValid():
            self.editor.set_color(c)
        self.editor.setFocus()

    def refresh(self):
        cf = self.editor.currentCharFormat()
        self.bold.setChecked(cf.fontWeight() >= QFont.DemiBold)
        self.italic.setChecked(cf.fontItalic())
        self.underline.setChecked(cf.fontUnderline())
        size = cf.fontPointSize() or self.editor.default_size
        self.size_box.setEditText(f"{size:g}")
        level = self.editor.textCursor().blockFormat().headingLevel()
        self.style_box.setCurrentIndex(level if 0 <= level <= 3 else 0)

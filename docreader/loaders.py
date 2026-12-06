"""Turn any supported Word file into HTML for display.

The format is detected from the file's content, not its extension, because
Word files are often misnamed (e.g. RTF or HTML saved as ".doc").
This module has no GUI dependency so it can be reused (e.g. for editing later).
"""

from __future__ import annotations

import html
import io
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

import mammoth
import olefile

from . import doc_binary
from .i18n import tr

# Every extension the app registers for.
WORD_EXTENSIONS = [".docx", ".docm", ".dotx", ".dotm", ".doc", ".dot", ".rtf"]

_OLE_MAGIC = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1"
_ZIP_MAGIC = b"PK\x03\x04"

IMAGE_SCHEME = "docimg"


class LoadError(Exception):
    """A user-presentable reason why a file could not be shown."""


@dataclass
class LoadedDocument:
    html: str
    kind: str                                     # human readable format name
    images: dict[str, bytes] = field(default_factory=dict)   # "docimg:image-N" -> bytes
    notices: list[str] = field(default_factory=list)
    text_only: bool = False


# --------------------------------------------------------------------------- #
# helpers

def _text_to_html(text: str) -> str:
    """Plain text -> HTML with one block per line, so each paragraph gets its
    own (automatic) text direction - important for Hebrew/Arabic."""
    parts = []
    for line in text.split("\n"):
        if line.strip():
            parts.append(f'<p style="white-space:pre-wrap">{html.escape(line)}</p>')
        else:
            parts.append("<p>&nbsp;</p>")
    return "\n".join(parts)


_TABLE_RE = re.compile(r"<table(\s[^>]*)?>")


def _decorate_tables(body: str) -> str:
    def repl(m):
        attrs = m.group(1) or ""
        # Qt places right-aligned tables against the page edge, ignoring the
        # document margin; push them back in line with the text.
        margin = "6px 27px 6px 0" if 'align="right"' in attrs else "6px 0"
        return ('<table border="1" cellspacing="0" cellpadding="5" '
                f'style="border-collapse:collapse; border-color:#999; margin:{margin}"{attrs}>')

    return _TABLE_RE.sub(repl, body)


_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


_RLM = "‏"   # invisible right-to-left mark


def _is_on(el) -> bool:
    return el is not None and el.get(f"{_W}val", "1").lower() not in ("0", "false", "off")


def _bidi_of(ppr) -> bool | None:
    """True/False if the paragraph properties set the direction, else None."""
    if ppr is None:
        return None
    el = ppr.find(f"{_W}bidi")
    return None if el is None else _is_on(el)


class _StyleDirections:
    """Resolves paragraph direction inherited from styles.xml
    (style -> basedOn chain -> default paragraph style -> document defaults)."""

    def __init__(self, zin: zipfile.ZipFile, etree):
        self.styles: dict[str, tuple[bool | None, str | None]] = {}
        self.default_style: str | None = None
        self.doc_default: bool = False
        try:
            root = etree.fromstring(zin.read("word/styles.xml"))
        except Exception:
            return
        self.doc_default = bool(_bidi_of(root.find(f"{_W}docDefaults/{_W}pPrDefault/{_W}pPr")))
        for st in root.iter(f"{_W}style"):
            if st.get(f"{_W}type") != "paragraph":
                continue
            sid = st.get(f"{_W}styleId")
            based = st.find(f"{_W}basedOn")
            self.styles[sid] = (_bidi_of(st.find(f"{_W}pPr")),
                                None if based is None else based.get(f"{_W}val"))
            if st.get(f"{_W}default") in ("1", "true", "on"):
                self.default_style = sid

    def resolve(self, style_id: str | None) -> bool:
        sid, seen = style_id or self.default_style, set()
        while sid and sid not in seen and sid in self.styles:
            seen.add(sid)
            value, sid = self.styles[sid]
            if value is not None:
                return value
        return self.doc_default


def _prepare_rtl(data: bytes) -> tuple[bytes, list[bool] | None]:
    """mammoth drops Word's text-direction settings.  Recover them:
    * right-to-left paragraphs (w:bidi) get an invisible RLM at the start, so
      the viewer lays them out right-to-left even if they begin with a Latin word;
    * returns, per table in document order, whether it is right-to-left
      (w:bidiVisual) so the HTML can be mirrored afterwards.
    On any problem the document is returned unchanged."""
    from lxml import etree

    try:
        zin = zipfile.ZipFile(io.BytesIO(data))
        root = etree.fromstring(zin.read("word/document.xml"))
    except Exception:
        return data, None

    table_flags = [_is_on(t.find(f"{_W}tblPr/{_W}bidiVisual")) for t in root.iter(f"{_W}tbl")]

    styles = _StyleDirections(zin, etree)
    changed = False
    for p in root.iter(f"{_W}p"):
        if not any(t.text for t in p.iter(f"{_W}t")):      # skip empty paragraphs
            continue
        ppr = p.find(f"{_W}pPr")
        rtl = _bidi_of(ppr)
        if rtl is None:
            pstyle = None if ppr is None else ppr.find(f"{_W}pStyle")
            rtl = styles.resolve(None if pstyle is None else pstyle.get(f"{_W}val"))
        if rtl:
            run = etree.Element(f"{_W}r")
            etree.SubElement(run, f"{_W}t").text = _RLM
            if ppr is not None:
                ppr.addnext(run)
            else:
                p.insert(0, run)
            changed = True
    if not changed:
        return data, table_flags

    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            payload = zin.read(item.filename)
            if item.filename == "word/document.xml":
                payload = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(item, payload)
    return out.getvalue(), table_flags


def _mirror_rtl_tables(body: str, flags: list[bool] | None) -> str:
    """Reverse the cell order of right-to-left tables (Qt can't lay tables out
    right-to-left).  Mirroring every row also keeps merged cells correct."""
    if not flags or not any(flags) or body.count("<table") != len(flags):
        return body
    import xml.etree.ElementTree as ET

    try:
        root = ET.fromstring(f"<root>{body}</root>")
    except ET.ParseError:
        return body

    def own_rows(table):
        stack = list(table)
        while stack:
            el = stack.pop()
            if el.tag == "tr":
                yield el
            elif el.tag != "table":
                stack.extend(el)

    for table, rtl in zip(root.iter("table"), flags):
        if rtl:
            table.set("align", "right")
            for tr in own_rows(table):
                tr[:] = list(reversed(list(tr)))
    out = ET.tostring(root, encoding="unicode")
    return out[len("<root>"): -len("</root>")]


# --------------------------------------------------------------------------- #
# format loaders

_STYLE_MAP = """
u => u
r[style-name='Strong'] => strong
p[style-name='Title'] => h1.title:fresh
p[style-name='Subtitle'] => h2.subtitle:fresh
comment-reference =>
"""


def _load_ooxml(data: bytes) -> LoadedDocument:
    try:
        zf = zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile as exc:
        raise LoadError(tr("The file is damaged (bad ZIP container).")) from exc
    names = set(zf.namelist())
    if "word/document.xml" not in names and not any(
        n.startswith("word/") for n in names
    ):
        if "content.xml" in names:
            raise LoadError(tr("This is an OpenDocument (.odt) file, not a Word document."))
        if any(n.startswith("xl/") for n in names):
            raise LoadError(tr("This is an Excel workbook, not a Word document."))
        if any(n.startswith("ppt/") for n in names):
            raise LoadError(tr("This is a PowerPoint presentation, not a Word document."))
        raise LoadError(tr("This ZIP file does not contain a Word document."))

    images: dict[str, bytes] = {}
    data, table_flags = _prepare_rtl(data)

    def convert_image(image):
        with image.open() as fh:
            payload = fh.read()
        # Opaque URL (no "//host"): Qt would rewrite a numeric host as an IP.
        key = f"{IMAGE_SCHEME}:image-{len(images) + 1}"
        images[key] = payload
        attrs = {"src": key}
        if image.alt_text:
            attrs["alt"] = image.alt_text
        return attrs

    try:
        result = mammoth.convert_to_html(
            io.BytesIO(data),
            style_map=_STYLE_MAP,
            convert_image=mammoth.images.img_element(convert_image),
        )
    except Exception as exc:
        raise LoadError(tr("Could not read the document: {error}", error=exc)) from exc

    notices = []
    msgs = [m.message for m in result.messages]
    if any(m.startswith("Unrecognised") for m in msgs):
        notices.append(tr("Some custom styles are shown with default formatting."))
    if any("unrecognised element" in m.lower() for m in msgs):
        notices.append(tr("Some shapes, text boxes or drawing elements are not shown."))
    other = [
        m for m in msgs
        if not m.startswith("Unrecognised") and "unrecognised element" not in m.lower()
    ]
    notices.extend(dict.fromkeys(other))  # de-duplicate, keep order

    body = _decorate_tables(_mirror_rtl_tables(result.value, table_flags))
    if not body.strip():
        body = "<p><i>(This document has no text in its main body.)</i></p>"
    return LoadedDocument(html=body, kind=tr("Word document"), images=images, notices=notices)


def _load_ole(data: bytes) -> LoadedDocument:
    try:
        ole = olefile.OleFileIO(data)
    except Exception as exc:
        raise LoadError(tr("The file is damaged: {error}", error=exc)) from exc
    try:
        streams = {"/".join(s) for s in ole.listdir()}
    finally:
        ole.close()

    if "EncryptedPackage" in streams:
        raise LoadError(tr("This document is password protected and cannot be opened."))
    if "WordDocument" not in streams:
        if "Workbook" in streams or "Book" in streams:
            raise LoadError(tr("This is an Excel workbook, not a Word document."))
        if "PowerPoint Document" in streams:
            raise LoadError(tr("This is a PowerPoint presentation, not a Word document."))
        raise LoadError(tr("This file is not a Word document."))

    try:
        text = doc_binary.extract_text(data)
    except doc_binary.DocEncryptedError as exc:
        raise LoadError(tr("This document is password protected and cannot be opened.")) from exc
    except doc_binary.DocFormatError as exc:
        raise LoadError(str(exc)) from exc

    return LoadedDocument(
        html=_text_to_html(text),
        kind=tr("Older Word document (.doc)"),
        text_only=True,
        notices=[tr("Older Word format (.doc): showing text only, without formatting or images.")],
    )


_CPG_RE = re.compile(rb"\\ansicpg(\d+)")


def _load_rtf(data: bytes) -> LoadedDocument:
    from striprtf.striprtf import rtf_to_text

    match = _CPG_RE.search(data[:4096])
    encoding = f"cp{match.group(1).decode()}" if match else "cp1252"
    try:
        "".encode(encoding)
    except LookupError:
        encoding = "cp1252"
    try:
        text = rtf_to_text(data.decode("latin-1"), encoding=encoding, errors="replace")
    except Exception as exc:
        raise LoadError(tr("Could not read the RTF file: {error}", error=exc)) from exc
    return LoadedDocument(
        html=_text_to_html(text.replace("\r\n", "\n").strip("\n")),
        kind=tr("Rich Text document"),
        text_only=True,
        notices=[tr("Rich Text (.rtf): showing text only, without formatting or images.")],
    )


def _load_html(data: bytes) -> LoadedDocument:
    for enc in ("utf-8-sig", "utf-16", "cp1252"):
        try:
            text = data.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        text = data.decode("latin-1")
    # Never render active content; QTextBrowser doesn't run it, but strip anyway.
    text = re.sub(r"(?is)<(script|style|iframe|object|embed)\b.*?</\1\s*>", "", text)
    return LoadedDocument(
        html=text,
        kind=tr("Web page saved as Word document"),
        notices=[tr("This file is a web page (HTML) saved with a Word extension.")],
    )


def _as_plain_text(data: bytes) -> str | None:
    """Old 'README.DOC'-style files are often plain text.  Accept data that is
    clearly text (no NULs, almost all printable) and decode it."""
    sample = data[:8192]
    if b"\x00" in sample:
        return None
    printable = sum(1 for b in sample if b >= 0x20 or b in (9, 10, 12, 13))
    if printable < 0.97 * len(sample):
        return None
    # Real text varies; reject filler such as a file of 0xFF bytes.
    counts = {}
    for b in sample:
        if b != 0x20:
            counts[b] = counts.get(b, 0) + 1
    if not counts or max(counts.values()) > 0.4 * len(sample):
        return None
    try:
        text = data.decode("utf-8-sig")
    except UnicodeDecodeError:
        high = [b for b in sample if b >= 0x80]
        hebrew = sum(1 for b in high if 0xE0 <= b <= 0xFA)
        text = data.decode("cp1255" if high and hebrew > 0.6 * len(high) else "cp1252",
                           errors="replace")
    if sum(1 for ch in text[:4000] if ch == "�") > 20:
        return None
    return text.replace("\r\n", "\n").replace("\r", "\n").replace("\x0c", "\n").strip("\n")


# --------------------------------------------------------------------------- #
# entry point

def load_bytes(data: bytes) -> LoadedDocument:
    if not data:
        raise LoadError(tr("The file is empty."))
    if data.startswith(_ZIP_MAGIC):
        return _load_ooxml(data)
    if data.startswith(_OLE_MAGIC):
        return _load_ole(data)
    head = data[:512].lstrip(b"\xef\xbb\xbf \t\r\n")
    if head.startswith(b"{\\rtf"):
        return _load_rtf(data)
    lowered = head.lower()
    if lowered.startswith(b"<") and (b"<html" in data[:4096].lower() or b"<!doctype html" in lowered):
        return _load_html(data)
    if b"<?mso-application" in data[:1024] or b"w:wordDocument" in data[:4096]:
        raise LoadError(tr("Word 2003 XML documents are not supported."))
    text = _as_plain_text(data)
    if text is not None:
        return LoadedDocument(
            html=_text_to_html(text),
            kind=tr("Plain text document"),
            text_only=True,
            notices=[tr("This file is plain text saved with a Word extension.")],
        )
    raise LoadError(tr("This file is not in a recognised Word format, or it is damaged."))


def read_file(path: str | Path) -> bytes:
    path = Path(path)
    try:
        # Read everything at once and close immediately so the file is never
        # kept locked (Word or OneDrive can keep working on it).
        return path.read_bytes()
    except FileNotFoundError as exc:
        raise LoadError(tr("File not found:\n{path}", path=path)) from exc
    except PermissionError as exc:
        raise LoadError(tr("Windows denied access to the file (is it open elsewhere?):\n{path}", path=path)) from exc
    except OSError as exc:
        raise LoadError(tr("Could not read the file:\n{error}", error=exc)) from exc


def load_file(path: str | Path) -> LoadedDocument:
    return load_bytes(read_file(path))

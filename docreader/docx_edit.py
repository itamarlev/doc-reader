"""Editable model of a .docx file and the "patch" save.

Design (see README): the document is read into a list of paragraphs and
tables that the editor shows.  Each paragraph keeps an id pointing at its
XML element.  On save, only paragraphs whose content or settings changed are
rewritten; everything else - unchanged paragraphs, headers, footers, images,
styles, every other part of the ZIP - is kept byte-for-byte.

Content the editor cannot model (images, fields, footnote references,
equations, content controls, ...) is carried as atomic "opaque" objects whose
original XML is written back unchanged.  Paragraphs containing tracked changes
or fields that span paragraphs are "locked": they can be viewed, and saving is
refused if they were edited.
"""

from __future__ import annotations

import copy
import io
import posixpath
import zipfile
from dataclasses import dataclass, field

from lxml import etree
from .i18n import tr

from .ooxml import (
    CT_NS, NUMBERING_CT, NUMBERING_REL, PKG_REL_NS, PPR_ORDER, R, RPR_ORDER, STYLES_CT,
    STYLES_REL, W, W_NS, Numbering, RunFmt, Styles, empty_numbering_root, is_complex_script,
    is_on, local, remove_child, set_ordered, wtag,
)


class SaveError(Exception):
    """A user-presentable reason why the document can't be saved."""


# --------------------------------------------------------------------------- #
# model

@dataclass
class TextSeg:
    text: str
    fmt: RunFmt
    rpr: int | None = None     # index into EditableDocx.rprs (original run properties)
    link: int | None = None    # index into EditableDocx.links (hyperlink element)
    cs: bool = False           # complex-script (Hebrew/Arabic) formatting applies

    def sig(self):
        return ("t", self.text, self.fmt.key(), self.rpr, self.link, self.cs)


@dataclass
class OpaqueSeg:
    oid: int

    def sig(self):
        return ("o", self.oid)


@dataclass(frozen=True)
class ParaState:
    heading: int = 0
    list_kind: str | None = None     # None, "bullet" or "number"
    list_level: int = 0
    align: str = "start"             # start / center / end / both
    rtl: bool = False

    def key(self):
        return (self.heading, self.list_kind, self.list_level if self.list_kind else 0,
                self.align, self.rtl)


@dataclass
class Para:
    pid: str | None
    state: ParaState
    segs: list
    locked: bool = False
    list_id: str | None = None       # numId, used to group list items on screen
    list_format: str = "decimal"     # Word numFmt, for the on-screen list style

    def sig(self):
        return (self.state.key(), tuple(s.sig() for s in self.segs))


@dataclass
class Cell:
    cid: str | None
    row: int
    col: int
    rowspan: int
    colspan: int
    items: list


@dataclass
class Table:
    tid: str | None
    rows: int
    cols: int
    rtl: bool
    cells: list


@dataclass
class Opaque:
    kind: str
    elements: list
    label: str
    image: bytes | None = None
    width: int = 0          # px, for images
    height: int = 0


# what to call things we keep but can't edit
_RUN_OBJECT_LABELS = {
    "footnoteReference": "[footnote]", "endnoteReference": "[endnote]",
    "commentReference": "[comment]", "annotationRef": "[comment]",
    "footnoteRef": "[fn]", "endnoteRef": "[en]", "separator": "[separator]",
    "continuationSeparator": "[separator]", "ptab": "→", "object": "[object]",
    "pict": "[picture]", "drawing": "[picture]", "ruby": "[ruby]", "contentPart": "[ink]",
    "AlternateContent": "[picture]", "sym": "[symbol]",
}
_START_MARKERS = {"bookmarkStart", "commentRangeStart", "permStart"}
_END_MARKERS = {"bookmarkEnd", "commentRangeEnd", "permEnd"}
_DROP_MARKERS = {"proofErr", "lastRenderedPageBreak"}
_TRACKED = {"ins", "del", "moveFrom", "moveTo", "moveFromRangeStart", "moveFromRangeEnd",
            "moveToRangeStart", "moveToRangeEnd", "customXmlInsRangeStart",
            "customXmlInsRangeEnd", "customXmlDelRangeStart", "customXmlDelRangeEnd"}
_JC_TO_ALIGN = {"left": "start", "start": "start", "right": "end", "end": "end",
                "center": "center", "both": "both", "distribute": "both",
                "lowKashida": "both", "mediumKashida": "both", "highKashida": "both",
                "thaiDistribute": "both", "numTab": "start"}
_ALIGN_TO_JC = {"start": "left", "end": "right", "center": "center", "both": "both"}

_BLANK_TEMPLATE = None


def _part_rels_name(part: str) -> str:
    d, n = posixpath.split(part)
    return posixpath.join(d, "_rels", n + ".rels")


def _resolve(base_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(base_part), target))


class _LockedPara(Exception):
    pass


class EditableDocx:
    """Load with EditableDocx(bytes); show .items; save with .save(...)."""

    def __init__(self, data: bytes):
        self.data = data
        try:
            zin = zipfile.ZipFile(io.BytesIO(data))
        except zipfile.BadZipFile as exc:
            raise SaveError(tr("The file is not a valid Word document.")) from exc
        self.infos = zin.infolist()
        self.parts: dict[str, bytes] = {i.filename: zin.read(i.filename) for i in self.infos}
        self.dirty: set[str] = set()

        self.doc_part = self._main_part()
        self.root = etree.fromstring(self.parts[self.doc_part])
        self.body = self.root.find(wtag("body"))
        if self.body is None:
            raise SaveError(tr("The document has no body."))
        self.rels_part = _part_rels_name(self.doc_part)
        self.rels_root = (etree.fromstring(self.parts[self.rels_part])
                          if self.rels_part in self.parts else None)
        self.rel_targets: dict[str, tuple[str, str, str]] = {}   # rId -> (type, target, mode)
        if self.rels_root is not None:
            for rel in self.rels_root:
                self.rel_targets[rel.get("Id")] = (rel.get("Type", ""), rel.get("Target", ""),
                                                   rel.get("TargetMode", ""))

        self.styles_part = self._part_for_rel(STYLES_REL)
        self.numbering_part = self._part_for_rel(NUMBERING_REL)
        self.styles = Styles(self._parse(self.styles_part))
        self.numbering = Numbering(self._parse(self.numbering_part))

        self.rprs: list = []
        self.links: list = []
        self.opaques: list[Opaque] = []
        self.para_el: dict[str, object] = {}
        self.table_el: dict[str, object] = {}
        self.cell_el: dict[str, object] = {}
        self.markers: dict[str, tuple[list, list]] = {}
        self.locked: set[str] = set()
        self._field_depth = 0
        self.items = self._read_container(self.body)

    # ------------------------------------------------------------------ parts
    def _main_part(self) -> str:
        rels = self.parts.get("_rels/.rels")
        if rels:
            for rel in etree.fromstring(rels):
                if rel.get("Type", "").endswith("/officeDocument"):
                    name = _resolve("", rel.get("Target", ""))
                    if name in self.parts:
                        return name
        if "word/document.xml" in self.parts:
            return "word/document.xml"
        raise SaveError(tr("This file does not contain a Word document."))

    def _part_for_rel(self, rel_type: str) -> str | None:
        for typ, target, mode in self.rel_targets.values():
            if typ == rel_type and mode != "External":
                name = _resolve(self.doc_part, target)
                if name in self.parts:
                    return name
        return None

    def _parse(self, part):
        if part is None:
            return None
        try:
            return etree.fromstring(self.parts[part])
        except etree.XMLSyntaxError:
            return None

    @classmethod
    def blank(cls) -> "EditableDocx":
        global _BLANK_TEMPLATE
        if _BLANK_TEMPLATE is None:
            from pathlib import Path
            _BLANK_TEMPLATE = (Path(__file__).parent / "templates" / "blank.docx").read_bytes()
        return cls(_BLANK_TEMPLATE)

    # ------------------------------------------------------------- paragraph state
    def para_state(self, ppr) -> tuple[ParaState, str | None, str]:
        st = self.styles
        sid = st.para_style_id(ppr)
        heading = st.heading_level(sid)

        def num_of(pp):
            if pp is None:
                return None
            n = pp.find(wtag("numPr"))
            if n is None:
                return None
            nid = n.find(wtag("numId"))
            lvl = n.find(wtag("ilvl"))
            return (None if nid is None else nid.get(wtag("val")),
                    None if lvl is None else lvl.get(wtag("val")))

        direct = num_of(ppr)
        style_num = st.style_ppr_value(sid, num_of)
        num_id = (direct[0] if direct and direct[0] is not None
                  else (style_num[0] if style_num else None))
        ilvl = (direct[1] if direct and direct[1] is not None
                else (style_num[1] if style_num and style_num[1] is not None else "0"))
        kind, fmt = None, "decimal"
        if num_id not in (None, "0"):
            fmt = self.numbering.num_format(num_id, int(ilvl) if str(ilvl).isdigit() else 0)
            if fmt != "none":
                kind = "bullet" if fmt == "bullet" else "number"

        def bidi_of(pp):
            return None if pp is None else is_on(pp.find(wtag("bidi")))

        rtl = bidi_of(ppr)
        if rtl is None:
            rtl = bool(st.style_ppr_value(sid, bidi_of))

        def jc_of(pp):
            if pp is None:
                return None
            j = pp.find(wtag("jc"))
            return None if j is None else j.get(wtag("val"))

        jc = jc_of(ppr) or st.style_ppr_value(sid, jc_of) or "start"
        state = ParaState(heading=heading, list_kind=kind,
                          list_level=int(ilvl) if kind and str(ilvl).isdigit() else 0,
                          align=_JC_TO_ALIGN.get(jc, "start"), rtl=rtl)
        return state, (num_id if kind else None), fmt

    # ------------------------------------------------------------------ reading
    def _read_container(self, container) -> list:
        items = []
        for child in container:
            name = local(child)
            if name == "p":
                items.append(self._read_para(child))
            elif name == "tbl":
                items.append(self._read_table(child))
            elif name == "sdt":
                content = child.find(wtag("sdtContent"))
                if content is not None:
                    items.extend(self._read_container(content))
            elif name == "customXml":
                items.extend(self._read_container(child))
            elif name in ("ins", "del", "moveFrom", "moveTo"):
                sub = self._read_container(child)
                self._lock_all(sub)
                items.extend(sub)
        return items

    def _lock_all(self, items):
        for it in items:
            if isinstance(it, Para):
                it.locked = True
                if it.pid:
                    self.locked.add(it.pid)
            elif isinstance(it, Table):
                for c in it.cells:
                    self._lock_all(c.items)

    def _read_table(self, tbl) -> Table:
        tid = f"t{len(self.table_el)}"
        self.table_el[tid] = tbl
        tblpr = tbl.find(wtag("tblPr"))
        rtl = bool(is_on(tblpr.find(wtag("bidiVisual")))) if tblpr is not None else False
        grid = tbl.find(wtag("tblGrid"))
        cols = len(grid.findall(wtag("gridCol"))) if grid is not None else 0
        cells: list[Cell] = []
        active: dict[int, Cell] = {}
        rows = [tr for tr in tbl if local(tr) == "tr"]
        for r, tr in enumerate(rows):
            trpr = tr.find(wtag("trPr"))
            col = 0
            if trpr is not None:
                gb = trpr.find(wtag("gridBefore"))
                if gb is not None and gb.get(wtag("val"), "0").isdigit():
                    col = int(gb.get(wtag("val")))
            for tc in tr:
                if local(tc) != "tc":
                    continue
                tcpr = tc.find(wtag("tcPr"))
                span, vm = 1, None
                if tcpr is not None:
                    gs = tcpr.find(wtag("gridSpan"))
                    if gs is not None and gs.get(wtag("val"), "1").isdigit():
                        span = max(1, int(gs.get(wtag("val"))))
                    vm = tcpr.find(wtag("vMerge"))
                vm_val = None if vm is None else vm.get(wtag("val"), "continue")
                if vm_val == "continue" and col in active:
                    active[col].rowspan += 1          # merged into the cell above
                else:
                    cid = f"c{len(self.cell_el)}"
                    self.cell_el[cid] = tc
                    cell = Cell(cid, r, col, 1, span, self._read_container(tc))
                    cells.append(cell)
                    if vm_val == "restart":
                        active[col] = cell
                    else:
                        active.pop(col, None)
                col += span
            cols = max(cols, col)
        return Table(tid, len(rows), max(cols, 1), rtl, cells)

    def _register_opaque(self, kind, elements, label) -> OpaqueSeg:
        op = Opaque(kind, elements, label)
        if kind in ("drawing", "pict", "AlternateContent", "object"):
            self._attach_image(op)
        self.opaques.append(op)
        return OpaqueSeg(len(self.opaques) - 1)

    def _attach_image(self, op: Opaque) -> None:
        for el in op.elements:
            for blip in el.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}blip"):
                rid = blip.get(f"{R}embed")
                if rid in self.rel_targets:
                    part = _resolve(self.doc_part, self.rel_targets[rid][1])
                    op.image = self.parts.get(part)
                break
            for ext in el.iter("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent"):
                try:
                    op.width = int(int(ext.get("cx")) / 9525)
                    op.height = int(int(ext.get("cy")) / 9525)
                except (TypeError, ValueError):
                    pass
                break
            if op.image is None:
                for img in el.iter("{urn:schemas-microsoft-com:vml}imagedata"):
                    rid = img.get(f"{R}id")
                    if rid in self.rel_targets:
                        op.image = self.parts.get(_resolve(self.doc_part, self.rel_targets[rid][1]))
                    break
            if op.image is not None:
                return

    def _scan_fields(self, p) -> tuple[int, int]:
        """Field nesting depth at the start and end of paragraph p."""
        start = self._field_depth
        for fc in p.iter(wtag("fldChar")):
            t = fc.get(wtag("fldCharType"))
            if t == "begin":
                self._field_depth += 1
            elif t == "end" and self._field_depth > 0:
                self._field_depth -= 1
        return start, self._field_depth

    def _read_para(self, p) -> Para:
        pid = f"p{len(self.para_el)}"
        self.para_el[pid] = p
        ppr = p.find(wtag("pPr"))
        state, list_id, list_fmt = self.para_state(ppr)
        sid = self.styles.para_style_id(ppr)
        f_start, f_end = self._scan_fields(p)
        locked = f_start > 0 or f_end > 0
        if ppr is not None and (ppr.find(wtag("pPrChange")) is not None or any(
                ppr.find(f"{W}rPr/{W}{t}") is not None for t in ("ins", "del", "moveFrom", "moveTo"))):
            locked = True
        segs: list = []
        starts, ends = [], []
        if not locked:
            try:
                self._read_para_children(p, sid, segs, starts, ends)
            except _LockedPara:
                locked = True
        if locked:
            self.locked.add(pid)
            text = "".join(t.text or "" for t in p.iter(wtag("t")))
            segs = [TextSeg(text, self.styles.run_format(sid, None, is_complex_script(text)),
                            None, None, is_complex_script(text))] if text else []
        self.markers[pid] = (starts, ends)
        return Para(pid, state, segs, locked, list_id, list_fmt)

    def _read_para_children(self, p, sid, segs, starts, ends):
        field_group: list | None = None
        field_label: list[str] = []
        depth = 0
        seen_sep = False

        def handle_run(r, link):
            nonlocal field_group, depth, seen_sep
            fchars = [c.get(wtag("fldCharType")) for c in r.iter(wtag("fldChar"))]
            if field_group is not None or "begin" in fchars:
                if field_group is None:
                    field_group, depth, seen_sep = [], 0, False
                    field_label.clear()
                field_group.append(r)
                for c in r:
                    n = local(c)
                    if n == "fldChar":
                        t = c.get(wtag("fldCharType"))
                        if t == "begin":
                            depth += 1
                        elif t == "separate" and depth == 1:
                            seen_sep = True
                        elif t == "end":
                            depth -= 1
                    elif n == "t" and seen_sep and depth == 1:
                        field_label.append(c.text or "")
                if depth <= 0:
                    label = "".join(field_label).strip() or "[field]"
                    segs.append(self._register_opaque("field", field_group, label))
                    field_group = None
                return
            self._read_run(r, sid, segs, link)

        for child in p:
            name = local(child)
            if name == "pPr":
                continue
            if name in _TRACKED:
                raise _LockedPara()
            if field_group is not None and name != "r":
                field_group.append(child)        # bookmark etc. inside a field
                continue
            if name == "r":
                handle_run(child, None)
            elif name == "hyperlink":
                link = etree.Element(child.tag, attrib=dict(child.attrib), nsmap=child.nsmap)
                self.links.append(link)
                idx = len(self.links) - 1
                for sub in child:
                    sn = local(sub)
                    if sn == "r":
                        handle_run(sub, idx)
                    elif sn in _DROP_MARKERS:
                        continue
                    else:
                        raise _LockedPara()       # unusual content inside a link
            elif name in _START_MARKERS:
                starts.append(child)
            elif name in _END_MARKERS:
                ends.append(child)
            elif name in _DROP_MARKERS:
                continue
            else:
                # fldSimple, sdt, smartTag, oMath, customXml, ... : keep as one object
                text = "".join(t.text or "" for t in child.iter(wtag("t")))
                label = text.strip() or {"oMath": "[equation]", "oMathPara": "[equation]"}.get(
                    name, f"[{name}]")
                segs.append(self._register_opaque(name, [child], label))
        if field_group is not None:
            raise _LockedPara()

    def _read_run(self, r, sid, segs, link):
        rpr = r.find(wtag("rPr"))
        if rpr is not None and rpr.find(wtag("rPrChange")) is not None:
            raise _LockedPara()
        self.rprs.append(rpr)
        rpr_idx = len(self.rprs) - 1
        force_cs = rpr is not None and (is_on(rpr.find(wtag("rtl"))) or is_on(rpr.find(wtag("cs"))))
        buf: list[str] = []

        def flush():
            if buf:
                self._add_text(segs, "".join(buf), sid, rpr, rpr_idx, link, bool(force_cs))
                buf.clear()

        for c in r:
            n = local(c)
            if n == "rPr" or n in _DROP_MARKERS:
                continue
            if n == "t":
                buf.append(c.text or "")
            elif n == "tab":
                buf.append("\t")
            elif n == "br" and c.get(wtag("type"), "textWrapping") == "textWrapping" \
                    and c.get(wtag("clear")) in (None, "none"):
                buf.append(" ")
            elif n == "cr":
                buf.append(" ")
            elif n == "noBreakHyphen":
                buf.append("‑")
            elif n == "softHyphen":
                buf.append("­")
            else:
                flush()
                run = etree.Element(r.tag, nsmap=r.nsmap)
                if rpr is not None:
                    run.append(copy.deepcopy(rpr))
                run.append(copy.deepcopy(c))
                if n == "br":
                    label = "[page break]" if c.get(wtag("type")) == "page" else "[break]"
                elif n == "sym":
                    try:
                        label = chr(int(c.get(wtag("char"), "0"), 16) & 0xFFFF or 0x25A1)
                    except ValueError:
                        label = "[symbol]"
                else:
                    label = _RUN_OBJECT_LABELS.get(n, f"[{n}]")
                segs.append(self._register_opaque(n, [run], label))
        flush()

    def _add_text(self, segs, text, sid, rpr, rpr_idx, link, force_cs):
        fmt_reg = self.styles.run_format(sid, rpr, False)
        fmt_cs = self.styles.run_format(sid, rpr, True)
        if fmt_reg == fmt_cs:
            segs.append(TextSeg(text, fmt_reg, rpr_idx, link, force_cs or is_complex_script(text)))
            return
        # Different formatting for Hebrew/Arabic vs Latin: split by script.
        chunks: list[list] = []
        cur_cs = force_cs
        for ch in text:
            if is_complex_script(ch):
                cs = True
            elif ch.isalpha():
                cs = False
            else:
                cs = cur_cs                 # neutral: follow the previous letter
            if chunks and chunks[-1][0] == cs:
                chunks[-1][1].append(ch)
            else:
                chunks.append([cs, [ch]])
            cur_cs = cs
        for cs, chars in chunks:
            segs.append(TextSeg("".join(chars), fmt_cs if cs else fmt_reg, rpr_idx, link, cs))

    # ------------------------------------------------------------------- saving
    def save(self, items: list, load_sigs: dict[str, tuple]) -> tuple[bytes, list[str]]:
        """Apply the edited items (same shape as .items, as produced by the
        editor) and return (new file bytes, warnings).  load_sigs maps pid ->
        the paragraph's signature right after loading."""
        warnings: list[str] = []
        paras = list(_iter_paras(items))

        # 1. which output paragraph owns each original paragraph
        by_pid: dict[str, list[Para]] = {}
        for p in paras:
            if p.pid is not None and p.pid in self.para_el:
                by_pid.setdefault(p.pid, []).append(p)
        claim: dict[int, str] = {}            # id(Para) -> pid it owns
        for pid, group in by_pid.items():
            winner = next((p for p in group if p.sig() == load_sigs.get(pid)), group[0])
            claim[id(winner)] = pid
        claimed = set(claim.values())

        # 2. locked paragraphs must be untouched
        for pid in self.locked:
            owner = next((p for p in by_pid.get(pid, []) if claim.get(id(p)) == pid), None)
            if owner is None or owner.sig() != load_sigs.get(pid):
                raise SaveError(tr(
                    "A paragraph with tracked changes or a multi-paragraph field was edited "
                    "or deleted. Doc Reader can't save such edits. Undo that change and save again."
                ))

        # 3. anything to do at all?
        present_tables = {t.tid for t in _iter_tables(items)}
        # A document with no paragraphs still shows one empty line in the
        # editor; leaving that line empty is not a change.
        placeholder_only = (
            not self.para_el and not self.table_el and len(items) == 1 and len(paras) == 1
            and paras[0].pid is None and not paras[0].segs
            and paras[0].state.key() == ParaState().key()
        )
        changed = (
            (any(claim.get(id(p)) is None for p in paras) and not placeholder_only)  # new paragraphs
            or any(p.sig() != load_sigs.get(claim[id(p)]) for p in paras if id(p) in claim)
            or claimed != set(self.para_el)                                    # deleted ones
            or present_tables != set(self.table_el)
        )
        if not changed:
            return self.data, warnings

        # 4. objects pasted twice: keep the first only
        first_use: set[tuple[int, int]] = set()
        seen: set[int] = set()
        for p in paras:
            for i, s in enumerate(p.segs):
                if isinstance(s, OpaqueSeg):
                    if s.oid in seen:
                        warnings.append(tr("An object (picture, field, ...) appeared twice; "
                                           "only the first copy was saved."))
                    else:
                        seen.add(s.oid)
                        first_use.add((id(p), i))
        self._first_use = first_use

        # 5. walk containers, rewrite / insert
        self._process_container(self.body, items, claim, load_sigs)

        # 6. delete original paragraphs no one owns, and removed tables
        for pid, el in self.para_el.items():
            if pid in claimed:
                continue
            ppr = el.find(wtag("pPr"))
            if ppr is not None and ppr.find(wtag("sectPr")) is not None:
                for c in list(el):            # keep the section break itself
                    if c is not ppr:
                        el.remove(c)
            elif el.getparent() is not None:
                el.getparent().remove(el)
        for tid, el in self.table_el.items():
            if tid not in present_tables and el.getparent() is not None:
                el.getparent().remove(el)
        for tc in self.cell_el.values():
            self._fix_cell(tc)

        self.parts[self.doc_part] = etree.tostring(
            self.root, xml_declaration=True, encoding="UTF-8", standalone=True)
        self.dirty.add(self.doc_part)
        if self.styles.root is not None and self.styles_part and self.styles.modified:
            self.parts[self.styles_part] = etree.tostring(
                self.styles.root, xml_declaration=True, encoding="UTF-8", standalone=True)
            self.dirty.add(self.styles_part)
        if self.numbering.created:
            self._write_numbering()
        return self._write_zip(), list(dict.fromkeys(warnings))

    def _fix_cell(self, tc):
        """A table cell must contain a paragraph and end with one."""
        if tc.getparent() is None:
            return
        kids = [c for c in tc if local(c) != "tcPr"]
        if not kids or local(kids[-1]) != "p":
            tc.append(etree.Element(wtag("p")))

    def _process_container(self, container, items, claim, load_sigs):
        prev = None
        for item in items:
            if isinstance(item, Para):
                pid = claim.get(id(item))
                if pid is not None:
                    el = self.para_el[pid]
                    if item.sig() != load_sigs.get(pid):
                        self._rewrite(el, item, list_owner=pid)
                else:
                    el = etree.Element(wtag("p"))
                    tmpl = self.para_el.get(item.pid) if item.pid else None
                    if tmpl is not None and tmpl.find(wtag("pPr")) is not None:
                        ppr = copy.deepcopy(tmpl.find(wtag("pPr")))
                        for bad in ("sectPr", "pPrChange"):
                            remove_child(ppr, bad)
                        rpr = ppr.find(wtag("rPr"))
                        if rpr is not None:
                            for bad in ("ins", "del", "moveFrom", "moveTo", "rPrChange"):
                                remove_child(rpr, bad)
                        el.append(ppr)
                    self._insert_after(container, prev, el)
                    self._rewrite(el, item, list_owner=None)
                prev = el
            elif isinstance(item, Table):
                el = self.table_el.get(item.tid)
                if el is None:
                    continue                      # tables can't be created here
                for cell in item.cells:
                    tc = self.cell_el.get(cell.cid)
                    if tc is not None:
                        self._process_container(tc, cell.items, claim, load_sigs)
                prev = el

    def _insert_after(self, container, prev, el):
        if prev is not None:
            prev.addnext(el)
            return
        idx = 0
        for i, c in enumerate(container):
            if local(c) in ("tcPr",):
                idx = i + 1
        container.insert(idx, el)

    # -- paragraph rewrite --------------------------------------------------------
    def _rewrite(self, el, item: Para, list_owner):
        ppr = el.find(wtag("pPr"))
        if ppr is None:
            ppr = etree.Element(wtag("pPr"))
            el.insert(0, ppr)
        self._apply_state(ppr, item.state)
        sid = self.styles.para_style_id(ppr)
        starts, ends = self.markers.get(list_owner or "", ([], []))
        new_children = [copy.deepcopy(m) for m in starts]
        new_children += self._build_runs(item, sid)
        new_children += [copy.deepcopy(m) for m in ends]
        for c in list(el):
            if c is not ppr:
                el.remove(c)
        if len(ppr) == 0 and not ppr.attrib:
            el.remove(ppr)
        for c in new_children:
            el.append(c)

    def _apply_state(self, ppr, target: ParaState):
        cur, cur_num, _ = self.para_state(ppr)
        if target.heading != cur.heading:
            if target.heading:
                sid = self.styles.ensure_heading(target.heading)
                set_ordered(ppr, "pStyle", PPR_ORDER, {"val": sid})
            else:
                remove_child(ppr, "pStyle")
                if self.styles.heading_level(self.styles.para_style_id(ppr)):
                    pass  # default style itself is a heading: nothing better to do
            cur, cur_num, _ = self.para_state(ppr)
        if (target.list_kind, target.list_level) != (cur.list_kind, cur.list_level if cur.list_kind else 0):
            if target.list_kind is None:
                remove_child(ppr, "numPr")
                cur, cur_num, _ = self.para_state(ppr)
                if cur.list_kind is not None:            # list comes from the style
                    num = set_ordered(ppr, "numPr", PPR_ORDER)
                    etree.SubElement(num, wtag("ilvl")).set(wtag("val"), "0")
                    etree.SubElement(num, wtag("numId")).set(wtag("val"), "0")
            else:
                if cur.list_kind == target.list_kind and cur_num:
                    nid = cur_num
                else:
                    self._ensure_numbering_part()
                    nid = self.numbering.ensure(target.list_kind)
                num = set_ordered(ppr, "numPr", PPR_ORDER)
                etree.SubElement(num, wtag("ilvl")).set(wtag("val"), str(target.list_level))
                etree.SubElement(num, wtag("numId")).set(wtag("val"), nid)
            cur, cur_num, _ = self.para_state(ppr)
        if target.rtl != cur.rtl:
            if target.rtl:
                set_ordered(ppr, "bidi", PPR_ORDER)
            else:
                set_ordered(ppr, "bidi", PPR_ORDER, {"val": "0"})
            cur, cur_num, _ = self.para_state(ppr)
        if target.align != cur.align:
            set_ordered(ppr, "jc", PPR_ORDER, {"val": _ALIGN_TO_JC[target.align]})

    def _build_runs(self, item: Para, sid) -> list:
        out: list = []
        link_el, link_idx = None, None
        for i, seg in enumerate(item.segs):
            if isinstance(seg, OpaqueSeg):
                if (id(item), i) not in self._first_use:
                    continue
                elements = [copy.deepcopy(e) for e in self.opaques[seg.oid].elements]
                link = None
            else:
                if not seg.text:
                    continue
                elements = [self._make_run(seg, sid)]
                link = seg.link
            if link != link_idx:
                link_idx = link
                link_el = None
                if link is not None:
                    src = self.links[link]
                    link_el = etree.Element(src.tag, attrib=dict(src.attrib), nsmap=src.nsmap)
                    out.append(link_el)
            target = link_el if link_el is not None else out
            for e in elements:
                target.append(e)
        return out

    def _make_run(self, seg: TextSeg, sid):
        src = self.rprs[seg.rpr] if seg.rpr is not None and seg.rpr < len(self.rprs) else None
        rpr = copy.deepcopy(src) if src is not None else etree.Element(wtag("rPr"))
        remove_child(rpr, "rPrChange")
        has_cs = is_complex_script(seg.text)
        has_latin = any(ch.isalpha() and not is_complex_script(ch) for ch in seg.text)
        if has_cs and has_latin:
            classes = ("reg", "cs")
        elif has_cs:
            classes = ("cs",)
        elif has_latin:
            classes = ("reg",)
        else:
            classes = ("cs",) if seg.cs else ("reg",)
        f = seg.fmt
        for cls in classes:
            exp = self.styles.run_format(sid, rpr, cls == "cs")
            names = {"reg": ("b", "i", "sz"), "cs": ("bCs", "iCs", "szCs")}[cls]
            if f.bold != exp.bold:
                set_ordered(rpr, names[0], RPR_ORDER, None if f.bold else {"val": "0"})
            if f.italic != exp.italic:
                set_ordered(rpr, names[1], RPR_ORDER, None if f.italic else {"val": "0"})
            if round(f.size * 2) != round(exp.size * 2):
                set_ordered(rpr, names[2], RPR_ORDER, {"val": str(int(round(f.size * 2)))})
        exp = self.styles.run_format(sid, rpr, classes[0] == "cs")
        if f.underline != exp.underline:
            set_ordered(rpr, "u", RPR_ORDER, {"val": "single" if f.underline else "none"})
        if f.color != exp.color:
            set_ordered(rpr, "color", RPR_ORDER, {"val": f.color or "auto"})
        if has_cs and not has_latin and rpr.find(wtag("rtl")) is None:
            set_ordered(rpr, "rtl", RPR_ORDER)       # what Word writes for Hebrew/Arabic text

        run = etree.Element(wtag("r"))
        if len(rpr) or rpr.attrib:
            run.append(rpr)
        buf: list[str] = []

        def flush():
            if buf:
                t = etree.SubElement(run, wtag("t"))
                t.text = "".join(buf)
                if t.text != t.text.strip() or "  " in t.text:
                    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                buf.clear()

        special = {"\t": "tab", " ": "br", "‑": "noBreakHyphen", "­": "softHyphen"}
        for ch in seg.text:
            if ch in special:
                flush()
                etree.SubElement(run, wtag(special[ch]))
            else:
                buf.append(ch)
        flush()
        return run

    # -- package parts ------------------------------------------------------------
    def _ensure_numbering_part(self):
        if self.numbering.root is not None:
            return
        self.numbering.root = empty_numbering_root()
        name = posixpath.join(posixpath.dirname(self.doc_part), "numbering.xml")
        n = 1
        while name in self.parts:
            name = posixpath.join(posixpath.dirname(self.doc_part), f"numbering{n}.xml")
            n += 1
        self.numbering_part = name
        self._add_part_rel(name, NUMBERING_REL, NUMBERING_CT)

    def _add_part_rel(self, name, rel_type, content_type):
        if self.rels_root is None:
            self.rels_root = etree.fromstring(f'<Relationships xmlns="{PKG_REL_NS}"/>')
        ids = {rel.get("Id") for rel in self.rels_root}
        n = 1
        while f"rIdDR{n}" in ids:
            n += 1
        rel = etree.SubElement(self.rels_root, f"{{{PKG_REL_NS}}}Relationship")
        rel.set("Id", f"rIdDR{n}")
        rel.set("Type", rel_type)
        rel.set("Target", posixpath.relpath(name, posixpath.dirname(self.doc_part)))
        self.parts[self.rels_part] = etree.tostring(
            self.rels_root, xml_declaration=True, encoding="UTF-8", standalone=True)
        self.dirty.add(self.rels_part)
        ct = etree.fromstring(self.parts["[Content_Types].xml"])
        ov = etree.SubElement(ct, f"{{{CT_NS}}}Override")
        ov.set("PartName", "/" + name)
        ov.set("ContentType", content_type)
        self.parts["[Content_Types].xml"] = etree.tostring(
            ct, xml_declaration=True, encoding="UTF-8", standalone=True)
        self.dirty.add("[Content_Types].xml")

    def _write_numbering(self):
        self.parts[self.numbering_part] = etree.tostring(
            self.numbering.root, xml_declaration=True, encoding="UTF-8", standalone=True)
        self.dirty.add(self.numbering_part)

    def _write_zip(self) -> bytes:
        out = io.BytesIO()
        names = [i.filename for i in self.infos]
        with zipfile.ZipFile(out, "w") as zout:
            for info in self.infos:
                zout.writestr(info, self.parts[info.filename], compress_type=info.compress_type)
            for name in self.parts:
                if name not in names:
                    zout.writestr(name, self.parts[name], compress_type=zipfile.ZIP_DEFLATED)
        return out.getvalue()


def _iter_paras(items):
    for it in items:
        if isinstance(it, Para):
            yield it
        elif isinstance(it, Table):
            for c in it.cells:
                yield from _iter_paras(c.items)


def _iter_tables(items):
    for it in items:
        if isinstance(it, Table):
            yield it
            for c in it.cells:
                yield from _iter_tables(c.items)


def text_document(text: str) -> EditableDocx:
    """A new document (from the blank template) holding plain text - used to
    turn .doc / .rtf / text files into an editable .docx."""
    doc = EditableDocx.blank()
    for line in text.split("\n"):
        st = ParaState(rtl=is_complex_script(line))
        fmt = doc.styles.run_format(doc.styles.default_para, None, is_complex_script(line))
        doc.items.append(Para(None, st, [TextSeg(line, fmt, None, None, is_complex_script(line))]
                              if line else []))
    return doc

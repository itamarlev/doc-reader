"""Low-level WordprocessingML helpers used by the editor's save path:
namespaces, schema-ordered insertion, style resolution and numbering.

Nothing here depends on Qt.
"""

from __future__ import annotations

import re
from dataclasses import dataclass

from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
W = f"{{{W_NS}}}"
R = f"{{{R_NS}}}"

NUMBERING_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering"
STYLES_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"
NUMBERING_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"
STYLES_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"

# Child order required by the schema (Word rejects files that break it).
RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike",
    "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden",
    "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
    "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
    "specVanish", "oMath", "rPrChange",
]
PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
    "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
    "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
    "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle",
    "rPr", "sectPr", "pPrChange",
]


def wtag(name: str) -> str:
    return f"{W}{name}"


def local(el) -> str:
    return etree.QName(el).localname if isinstance(el.tag, str) else ""


def is_on(el) -> bool | None:
    """Value of an on/off property element: None when absent."""
    if el is None:
        return None
    return el.get(wtag("val"), "1").lower() not in ("0", "false", "off", "none")


def set_ordered(parent, name: str, order: list[str], attrs: dict | None = None):
    """Replace (or create) child w:<name> at its schema position."""
    old = parent.find(wtag(name))
    new = etree.Element(wtag(name))
    for k, v in (attrs or {}).items():
        new.set(wtag(k), v)
    if old is not None:
        old.addprevious(new)
        parent.remove(old)
        return new
    rank = order.index(name)
    for i, child in enumerate(parent):
        n = local(child)
        if n in order and order.index(n) > rank:
            parent.insert(i, new)
            return new
    parent.append(new)
    return new


def remove_child(parent, name: str) -> None:
    el = parent.find(wtag(name))
    if el is not None:
        parent.remove(el)


def children_in_order(parent, order: list[str]) -> bool:
    ranks = [order.index(local(c)) for c in parent if local(c) in order]
    return ranks == sorted(ranks)


# --------------------------------------------------------------------------- #
# run formatting

_CS_RE = re.compile("[֐-ࣿיִ-﷿ﹰ-﻿]")


def is_complex_script(text: str) -> bool:
    return bool(_CS_RE.search(text))


@dataclass(frozen=True)
class RunFmt:
    bold: bool = False
    italic: bool = False
    underline: bool = False
    size: float = 11.0          # points
    color: str | None = None    # "RRGGBB" or None (automatic)

    def key(self):
        return (self.bold, self.italic, self.underline, round(self.size * 2) / 2, self.color)


def _apply_rpr(props: dict, rpr, cs: bool) -> None:
    if rpr is None:
        return
    for prop, name in (("bold", "bCs" if cs else "b"), ("italic", "iCs" if cs else "i")):
        v = is_on(rpr.find(wtag(name)))
        if v is not None:
            props[prop] = v
    u = rpr.find(wtag("u"))
    if u is not None:
        props["underline"] = u.get(wtag("val"), "single") != "none"
    for name in (("szCs", "sz") if cs else ("sz",)):
        sz = rpr.find(wtag(name))
        if sz is not None and sz.get(wtag("val"), "").isdigit():
            props["size"] = int(sz.get(wtag("val"))) / 2
            break
    color = rpr.find(wtag("color"))
    if color is not None:
        val = color.get(wtag("val"), "auto")
        props["color"] = None if val.lower() == "auto" else val.upper()


# --------------------------------------------------------------------------- #
# styles

_HEADING_RE = re.compile(r"^heading\s*(\d)$", re.IGNORECASE)
HEADING_TEMPLATE = {  # what a heading we create looks like (size pt, colour)
    1: (16.0, "2F5496"), 2: (13.0, "2F5496"), 3: (12.0, "1F3763"),
}


class Styles:
    def __init__(self, root):
        self.root = root                       # styles.xml root, or None
        self.modified = False                  # a style was added
        self.by_id: dict[str, object] = {}
        self.default_para: str | None = None
        self.default_char: str | None = None
        self.doc_rpr = None
        self.doc_ppr = None
        if root is None:
            return
        for st in root.iter(wtag("style")):
            sid = st.get(wtag("styleId"))
            if sid:
                self.by_id[sid] = st
            if st.get(wtag("default")) in ("1", "true", "on"):
                if st.get(wtag("type")) == "paragraph":
                    self.default_para = sid
                elif st.get(wtag("type")) == "character":
                    self.default_char = sid
        dd = root.find(wtag("docDefaults"))
        if dd is not None:
            self.doc_rpr = dd.find(f"{W}rPrDefault/{W}rPr")
            self.doc_ppr = dd.find(f"{W}pPrDefault/{W}pPr")

    # -- chains ---------------------------------------------------------------
    def chain(self, sid: str | None) -> list:
        """Style elements from the base-most to sid itself."""
        out, seen = [], set()
        while sid and sid in self.by_id and sid not in seen:
            seen.add(sid)
            st = self.by_id[sid]
            out.append(st)
            based = st.find(wtag("basedOn"))
            sid = None if based is None else based.get(wtag("val"))
        return list(reversed(out))

    def name_of(self, sid: str | None) -> str:
        st = self.by_id.get(sid or "")
        if st is None:
            return ""
        n = st.find(wtag("name"))
        return "" if n is None else n.get(wtag("val"), "")

    def heading_level(self, sid: str | None) -> int:
        for st in reversed(self.chain(sid)):
            m = _HEADING_RE.match(self.name_of(st.get(wtag("styleId"))))
            if m:
                return int(m.group(1))
        return 0

    def find_by_name(self, name: str, kind: str = "paragraph") -> str | None:
        for sid, st in self.by_id.items():
            if st.get(wtag("type")) == kind and self.name_of(sid).lower() == name.lower():
                return sid
        return None

    def para_style_id(self, ppr) -> str | None:
        ps = None if ppr is None else ppr.find(wtag("pStyle"))
        sid = None if ps is None else ps.get(wtag("val"))
        return sid if sid in self.by_id else self.default_para

    def style_ppr_value(self, sid, getter):
        """Last value set by getter(pPr) along doc defaults + style chain."""
        value = getter(self.doc_ppr) if self.doc_ppr is not None else None
        for st in self.chain(sid):
            v = getter(st.find(wtag("pPr")))
            if v is not None:
                value = v
        return value

    # -- effective run formatting --------------------------------------------
    def run_format(self, para_sid: str | None, rpr, cs: bool) -> RunFmt:
        props = dict(bold=False, italic=False, underline=False, size=10.0, color=None)
        _apply_rpr(props, self.doc_rpr, cs)
        for st in self.chain(para_sid):
            _apply_rpr(props, st.find(wtag("rPr")), cs)
        rstyle = None if rpr is None else rpr.find(wtag("rStyle"))
        char_sid = self.default_char if rstyle is None else rstyle.get(wtag("val"))
        for st in self.chain(char_sid):
            _apply_rpr(props, st.find(wtag("rPr")), cs)
        _apply_rpr(props, rpr, cs)
        return RunFmt(**props)

    # -- creating styles -------------------------------------------------------
    def ensure_heading(self, level: int) -> str:
        sid = self.find_by_name(f"heading {level}")
        if sid:
            return sid
        if self.root is None:
            raise ValueError("document has no styles part")
        sid = f"Heading{level}"
        while sid in self.by_id:
            sid += "x"
        size, color = HEADING_TEMPLATE.get(level, (12.0, "1F3763"))
        base = self.default_para
        xml = (
            f'<w:style xmlns:w="{W_NS}" w:type="paragraph" w:styleId="{sid}">'
            f'<w:name w:val="heading {level}"/>'
            + (f'<w:basedOn w:val="{base}"/><w:next w:val="{base}"/>' if base else "")
            + '<w:uiPriority w:val="9"/><w:qFormat/>'
            f'<w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="240" w:after="60"/>'
            f'<w:outlineLvl w:val="{level - 1}"/></w:pPr>'
            f'<w:rPr><w:b/><w:bCs/><w:color w:val="{color}"/>'
            f'<w:sz w:val="{int(size * 2)}"/><w:szCs w:val="{int(size * 2)}"/></w:rPr>'
            "</w:style>"
        )
        st = etree.fromstring(xml)
        last = None
        for last in self.root.iter(wtag("style")):
            pass
        if last is not None:
            last.addnext(st)
        else:
            self.root.append(st)
        self.by_id[sid] = st
        self.modified = True
        return sid


# --------------------------------------------------------------------------- #
# numbering

BULLET_FORMATS = {"bullet"}


class Numbering:
    def __init__(self, root):
        self.root = root                  # numbering.xml root or None
        self.created: dict[str, str] = {}  # kind -> numId created this session

    def _abstract_for(self, num_id: str):
        if self.root is None:
            return None
        for num in self.root.iter(wtag("num")):
            if num.get(wtag("numId")) == num_id:
                an = num.find(wtag("abstractNumId"))
                aid = None if an is None else an.get(wtag("val"))
                for ab in self.root.iter(wtag("abstractNum")):
                    if ab.get(wtag("abstractNumId")) == aid:
                        return ab
        return None

    def num_format(self, num_id: str, ilvl: int) -> str:
        ab = self._abstract_for(num_id)
        if ab is None:
            return "decimal"
        for lvl in ab.iter(wtag("lvl")):
            if lvl.get(wtag("ilvl")) == str(ilvl):
                fmt = lvl.find(wtag("numFmt"))
                return "decimal" if fmt is None else fmt.get(wtag("val"), "decimal")
        return "decimal"

    def ensure(self, kind: str) -> str:
        """numId of a list of the given kind ('bullet' or 'number')."""
        if kind in self.created:
            return self.created[kind]
        if self.root is None:
            raise ValueError("no numbering part")
        abs_ids = [int(a.get(wtag("abstractNumId"), "0")) for a in self.root.iter(wtag("abstractNum"))]
        num_ids = [int(n.get(wtag("numId"), "0")) for n in self.root.iter(wtag("num"))]
        aid = str(max(abs_ids, default=-1) + 1)
        nid = str(max(num_ids, default=0) + 1)
        levels = []
        for lvl in range(9):
            ind = 720 * (lvl + 1)
            if kind == "bullet":
                fmt, text = "bullet", "•◦▪"[lvl % 3]
            else:
                fmt, text = ("decimal", "lowerLetter", "lowerRoman")[lvl % 3], f"%{lvl + 1}."
            levels.append(
                f'<w:lvl w:ilvl="{lvl}"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/>'
                f'<w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/>'
                f'<w:pPr><w:ind w:left="{ind}" w:hanging="360"/></w:pPr></w:lvl>'
            )
        abstract = etree.fromstring(
            f'<w:abstractNum xmlns:w="{W_NS}" w:abstractNumId="{aid}">'
            '<w:multiLevelType w:val="hybridMultilevel"/>' + "".join(levels) + "</w:abstractNum>"
        )
        num = etree.fromstring(
            f'<w:num xmlns:w="{W_NS}" w:numId="{nid}"><w:abstractNumId w:val="{aid}"/></w:num>'
        )
        # schema: all abstractNum before all num
        abstracts = list(self.root.iter(wtag("abstractNum")))
        nums = list(self.root.iter(wtag("num")))
        if abstracts:
            abstracts[-1].addnext(abstract)
        elif nums:
            nums[0].addprevious(abstract)
        else:
            cleanup = self.root.find(wtag("numIdMacAtCleanup"))
            if cleanup is not None:          # must stay the last child
                cleanup.addprevious(abstract)
            else:
                self.root.append(abstract)
        nums = list(self.root.iter(wtag("num")))
        if nums:
            nums[-1].addnext(num)
        else:
            abstract.addnext(num)
        self.created[kind] = nid
        return nid


def empty_numbering_root():
    return etree.fromstring(f'<w:numbering xmlns:w="{W_NS}" xmlns:r="{R_NS}"/>')

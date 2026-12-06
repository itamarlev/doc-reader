"""Plain-text extraction from legacy binary Word files (.doc / .dot, Word 97-2003).

Implements the "Retrieving Text" algorithm of the [MS-DOC] specification:
FIB -> table stream -> Clx -> Pcdt -> PlcPcd -> pieces of text in the
WordDocument stream.  Only the text is recovered (no formatting), which is
enough to read and copy the content.
"""

from __future__ import annotations

import struct

import olefile


class DocFormatError(Exception):
    """The file is not a readable Word 97-2003 document."""


class DocEncryptedError(DocFormatError):
    """The document is password protected."""


# Offsets inside the FIB (File Information Block), per [MS-DOC] 2.5.
_FIB_WIDENT = 0x0000          # magic 0xA5EC
_FIB_NFIB = 0x0002
_FIB_FLAGS = 0x000A           # fEncrypted = 0x0100, fWhichTblStm = 0x0200
_FIB_CCPTEXT = 0x004C         # FibRgLw97.ccpText (main document length in CPs)
_FIB_FCCLX = 0x01A2           # FibRgFcLcb97.fcClx
_FIB_LCBCLX = 0x01A6          # FibRgFcLcb97.lcbClx

_F_ENCRYPTED = 0x0100
_F_WHICH_TBL = 0x0200
_F_OBFUSCATED = 0x8000


def _read_pieces(clx: bytes, word6: bool = False) -> list[tuple[int, int, int, bool]]:
    """Parse a Clx structure, returning (cp_start, cp_end, fc, compressed).
    In Word 6/95 files fc is a plain byte offset of 8-bit text."""
    pos = 0
    while pos < len(clx):
        clxt = clx[pos]
        if clxt == 0x01:                      # Prc: skip property modifiers
            cb = struct.unpack_from("<h", clx, pos + 1)[0]
            pos += 3 + cb
        elif clxt == 0x02:                    # Pcdt: the piece table
            lcb = struct.unpack_from("<I", clx, pos + 1)[0]
            plc = clx[pos + 5: pos + 5 + lcb]
            n = (lcb - 4) // 12               # n+1 CPs (4 bytes) + n PCDs (8 bytes)
            if n <= 0:
                raise DocFormatError("Empty piece table")
            cps = struct.unpack_from(f"<{n + 1}I", plc, 0)
            pieces = []
            for i in range(n):
                fc_compressed = struct.unpack_from("<I", plc, 4 * (n + 1) + 8 * i + 2)[0]
                if word6:
                    pieces.append((cps[i], cps[i + 1], fc_compressed, True))
                    continue
                compressed = bool(fc_compressed & 0x40000000)
                fc = fc_compressed & 0x3FFFFFFF
                if compressed:
                    fc //= 2
                pieces.append((cps[i], cps[i + 1], fc, compressed))
            return pieces
        else:
            raise DocFormatError("Corrupt Clx structure")
    raise DocFormatError("Piece table not found")


# Word 6.0 / 95 FIB (wIdent 0xA5DC, nFib 0x65..0x68).  Text is 8-bit in the
# document's code page and the piece table lives in the WordDocument stream.
_FIB6_FCMIN = 0x0018
_FIB6_CCPTEXT = 0x0034
_FIB6_FCCLX = 0x0160
_F6_COMPLEX = 0x0004

# Windows language id -> ANSI code page, for 8-bit text in old files.
_LID_CODEPAGE = {
    0x040D: "cp1255",  # Hebrew
    0x0401: "cp1256",  # Arabic
    0x0429: "cp1256",  # Farsi
    0x0419: "cp1251",  # Russian
    0x0422: "cp1251",  # Ukrainian
    0x0402: "cp1251",  # Bulgarian
    0x0408: "cp1253",  # Greek
    0x041F: "cp1254",  # Turkish
    0x0405: "cp1250",  # Czech
    0x0415: "cp1250",  # Polish
    0x040E: "cp1250",  # Hungarian
    0x041E: "cp874",   # Thai
}


def _word6_text(wd: bytes) -> str:
    if len(wd) < _FIB6_FCCLX + 8:
        raise DocFormatError("Word document header is truncated")
    flags = struct.unpack_from("<H", wd, _FIB_FLAGS)[0]
    if flags & _F_ENCRYPTED:
        raise DocEncryptedError("The document is password protected")
    lid = struct.unpack_from("<H", wd, 0x0006)[0]
    codepage = _LID_CODEPAGE.get(lid, "cp1252")
    ccp_text = struct.unpack_from("<i", wd, _FIB6_CCPTEXT)[0]

    if not flags & _F6_COMPLEX:
        fc_min = struct.unpack_from("<I", wd, _FIB6_FCMIN)[0]
        return wd[fc_min: fc_min + ccp_text].decode(codepage, errors="replace")

    fc_clx, lcb_clx = struct.unpack_from("<II", wd, _FIB6_FCCLX)
    if lcb_clx == 0 or fc_clx + lcb_clx > len(wd):
        raise DocFormatError("Piece table location is invalid")
    out = []
    for cp_start, cp_end, fc, _ in _read_pieces(wd[fc_clx: fc_clx + lcb_clx], word6=True):
        if cp_start >= ccp_text:
            break
        count = min(cp_end, ccp_text) - cp_start
        if count > 0:
            out.append(wd[fc: fc + count].decode(codepage, errors="replace"))
    return "".join(out)


def _raw_text(ole: olefile.OleFileIO) -> str:
    if not ole.exists("WordDocument"):
        raise DocFormatError("Not a Word document (no WordDocument stream)")
    wd = ole.openstream("WordDocument").read()
    if len(wd) < 4:
        raise DocFormatError("Word document header is truncated")

    wident, nfib = struct.unpack_from("<HH", wd, _FIB_WIDENT)
    if wident == 0xA5DC or (wident == 0xA5EC and nfib < 0x00C1):
        return _word6_text(wd)
    if wident != 0xA5EC:
        raise DocFormatError("Unsupported Word version (unknown file signature)")
    if len(wd) < _FIB_LCBCLX + 4:
        raise DocFormatError("Word document header is truncated")

    flags = struct.unpack_from("<H", wd, _FIB_FLAGS)[0]
    if flags & _F_ENCRYPTED:            # fObfuscated only matters when this is set
        raise DocEncryptedError("The document is password protected")

    table_name = "1Table" if flags & _F_WHICH_TBL else "0Table"
    if not ole.exists(table_name):
        raise DocFormatError(f"Missing {table_name} stream")
    table = ole.openstream(table_name).read()

    ccp_text = struct.unpack_from("<i", wd, _FIB_CCPTEXT)[0]
    fc_clx, lcb_clx = struct.unpack_from("<II", wd, _FIB_FCCLX)
    if lcb_clx == 0 or fc_clx + lcb_clx > len(table):
        raise DocFormatError("Piece table location is invalid")

    pieces = _read_pieces(table[fc_clx: fc_clx + lcb_clx])

    out: list[str] = []
    for cp_start, cp_end, fc, compressed in pieces:
        if cp_start >= ccp_text:
            break
        cp_end = min(cp_end, ccp_text)
        count = cp_end - cp_start
        if count <= 0:
            continue
        if compressed:
            chunk = wd[fc: fc + count]
            out.append(chunk.decode("cp1252", errors="replace"))
        else:
            chunk = wd[fc: fc + 2 * count]
            out.append(chunk.decode("utf-16-le", errors="replace"))
    return "".join(out)


def _clean(raw: str) -> str:
    """Turn Word's special control characters into readable plain text."""
    # Fields: \x13 code \x14 result \x15  -> keep only the result.
    result: list[str] = []
    depth_stack: list[bool] = []   # True while inside the "code" part of a field
    for ch in raw:
        if ch == "\x13":
            depth_stack.append(True)
            continue
        if ch == "\x14":
            if depth_stack:
                depth_stack[-1] = False
            continue
        if ch == "\x15":
            if depth_stack:
                depth_stack.pop()
            continue
        if any(depth_stack):
            continue
        result.append(ch)
    text = "".join(result)

    # Table rows end with a cell mark followed by the row mark.
    text = text.replace("\x07\x07", "\n")
    text = text.replace("\x07", "\t")
    replacements = {
        "\r": "\n",          # paragraph mark
        "\x0b": "\n",        # manual line break
        "\x0c": "\n",        # page / section break
        "\x0e": "\n",        # column break
        "\x1e": "-",         # non-breaking hyphen
        "\x1f": "",          # optional hyphen
        "\x01": "",          # picture anchor
        "\x08": "",          # drawing object anchor
        "\x02": "",          # auto-numbered footnote reference
        "\x05": "",          # annotation reference
        "\x00": "",
    }
    for src, dst in replacements.items():
        text = text.replace(src, dst)
    return text.strip("\n")


def extract_text(data: bytes) -> str:
    """Return the main body text of a Word 97-2003 document."""
    try:
        ole = olefile.OleFileIO(data)
    except Exception as exc:  # olefile raises plain OSError / ValueError
        raise DocFormatError(f"Cannot open file: {exc}") from exc
    try:
        return _clean(_raw_text(ole))
    finally:
        ole.close()

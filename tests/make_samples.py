"""Generate sample documents for manual/automated testing (tests/samples/)."""

import shutil
import struct
import zlib
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Inches

OUT = Path(__file__).parent / "samples"
OUT.mkdir(exist_ok=True)


def png(width=300, height=120) -> bytes:
    rows = b""
    for y in range(height):
        rows += b"\x00" + bytes(
            c for x in range(width) for c in ((x * 255 // width), (y * 255 // height), 160)
        )

    def chunk(tag, data):
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data))

    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(rows)) + chunk(b"IEND", b""))


def set_rtl(paragraph):
    ppr = paragraph._p.get_or_add_pPr()
    bidi = OxmlElement("w:bidi")
    ppr.append(bidi)
    for run in paragraph.runs:
        rpr = run._r.get_or_add_rPr()
        rpr.append(OxmlElement("w:rtl"))


def main():
    img = OUT / "gradient.png"
    img.write_bytes(png())

    d = Document()
    d.add_heading("Sample Document", 0)
    d.add_heading("Introduction", 1)
    p = d.add_paragraph("This paragraph has ")
    p.add_run("bold").bold = True
    p.add_run(", ")
    p.add_run("italic").italic = True
    p.add_run(" and ")
    p.add_run("underlined").underline = True
    p.add_run(" text.")
    d.add_paragraph("First bullet", style="List Bullet")
    d.add_paragraph("Second bullet", style="List Bullet")
    d.add_paragraph("Step one", style="List Number")
    d.add_paragraph("Step two", style="List Number")

    d.add_heading("A table", 2)
    t = d.add_table(rows=3, cols=3)
    t.style = "Table Grid"
    for r in range(3):
        for c in range(3):
            t.cell(r, c).text = f"Row {r + 1}, Col {c + 1}"

    d.add_heading("An image", 2)
    d.add_picture(str(img), width=Inches(3))

    d.add_heading("עברית", 2)
    for text in (
        "זוהי פסקה בעברית. היא צריכה להיות מיושרת לימין.",
        "שורה שנייה עם מילה באנגלית: Microsoft Word ומספר 2026.",
    ):
        para = d.add_paragraph(text)
        para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        set_rtl(para)

    para = d.add_paragraph("Word הוא מעבד תמלילים, והפסקה הזו מתחילה במילה באנגלית.")
    para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    set_rtl(para)

    # Right-to-left table: column "א" must appear on the RIGHT, as in Word.
    t = d.add_table(rows=3, cols=3)
    t.style = "Table Grid"
    t._tbl.tblPr.append(OxmlElement("w:bidiVisual"))
    for c, h in enumerate(["א - ראשונה", "ב - שנייה", "ג - שלישית"]):
        t.cell(0, c).text = h
    merged = t.cell(1, 0).merge(t.cell(2, 0))
    merged.text = "ממוזג (א)"
    for r in (1, 2):
        t.cell(r, 1).text = f"ב{r}"
        t.cell(r, 2).text = f"ג{r}"

    d.add_paragraph("Final English paragraph after the Hebrew section.")
    d.save(OUT / "sample.docx")

    # Same content under the other modern extensions (content-sniffing test).
    shutil.copy(OUT / "sample.docx", OUT / "sample.dotx")
    shutil.copy(OUT / "sample.docx", OUT / "sample with spaces – שם.docm")

    # RTF (with Hebrew via \u escapes)
    bs = "\\"
    rtf = (
        "{" + bs + "rtf1" + bs + "ansi" + bs + "ansicpg1252" + bs + "deff0{" + bs + "fonttbl{" + bs + "f0 Calibri;}}"
        + bs + "f0" + bs + "fs22 Hello from an " + bs + "b RTF" + bs + "b0  file." + bs + "par "
        + "Second line." + bs + "par "
        + "".join(f"{bs}u{ord(c)}?" for c in "שלום עולם") + bs + "par }"
    )
    (OUT / "sample.rtf").write_bytes(rtf.encode("ascii"))
    # RTF disguised as .doc
    shutil.copy(OUT / "sample.rtf", OUT / "rtf_named_as.doc")
    # Garbage
    (OUT / "not_a_word_file.docx").write_bytes(b"hello, I am plain text")
    (OUT / "empty.doc").write_bytes(b"")
    print("samples written to", OUT)


if __name__ == "__main__":
    main()

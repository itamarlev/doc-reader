"""Create docreader/templates/blank.docx (the starting point for File > New).

Built from python-docx's default template, which has a full style set
(Normal, Heading 1-9, lists) and a numbering part.  The sample paragraph
python-docx leaves out is fine: the body is emptied to one paragraph.
"""

import re
import zipfile
from pathlib import Path

from docx import Document
from docx.shared import Cm

out = Path(__file__).resolve().parent.parent / "docreader" / "templates" / "blank.docx"
out.parent.mkdir(exist_ok=True)
d = Document()
sec = d.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)          # A4
sec.left_margin = sec.right_margin = Cm(2.5)
sec.top_margin = sec.bottom_margin = Cm(2.5)
d.save(out)

z = zipfile.ZipFile(out)
print([(i.filename, i.file_size) for i in z.infolist()])
styles = z.read("word/styles.xml").decode()
print(re.findall(r"<w:docDefaults>.*?</w:docDefaults>", styles, re.S)[0][:700])
print(len(re.findall("w:styleId=", styles)), "styles;",
      re.findall(r'w:styleId="(Heading\d|Normal|ListBullet|ListNumber)"', styles))
print(z.read("word/document.xml").decode()[-600:])

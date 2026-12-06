"""Load every file given (or every sample) and print what the viewer would get."""

import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from docreader.loaders import LoadError, load_file  # noqa: E402

paths = [Path(p) for p in sys.argv[1:]] or sorted((Path(__file__).parent / "samples").iterdir())
for path in paths:
    if path.suffix.lower() == ".png":
        continue
    try:
        doc = load_file(path)
    except LoadError as exc:
        print(f"[REFUSED] {path.name}: {exc}")
        continue
    text = re.sub(r"<[^>]+>", " ", doc.html)
    text = re.sub(r"\s+", " ", text).strip()
    print(f"[OK] {path.name}: {doc.kind}, images={len(doc.images)}, text_only={doc.text_only}")
    for n in doc.notices:
        print(f"      notice: {n}")
    print(f"      text: {text[:300]}")

"""Load every Word file under the given folders; report failures only (and a
count of RTL marks inserted), without printing document content."""

import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from docreader.loaders import WORD_EXTENSIONS, LoadError, load_file  # noqa: E402

ok = refused = crashed = 0
for root in sys.argv[1:]:
    for p in Path(root).rglob("*"):
        if (p.suffix.lower() not in WORD_EXTENSIONS or p.name.startswith("~$")
                or ".venv" in p.parts or not p.is_file()):
            continue
        t = time.perf_counter()
        try:
            doc = load_file(p)
            ok += 1
            dt = time.perf_counter() - t
            print(f"OK      {dt:5.2f}s rlm={doc.html.count(chr(0x200f)):4d} {doc.kind[:22]:22} {p.name[:50]}")
        except LoadError as exc:
            refused += 1
            print(f"REFUSED {p.name[:50]}: {str(exc).splitlines()[0]}")
        except Exception as exc:
            crashed += 1
            print(f"CRASH   {p.name[:50]}: {exc!r}")
print(f"\nopened={ok} refused={refused} crashed={crashed}")

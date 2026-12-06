"""Write a document to disk without ever leaving a half-written file.

1. write to a temporary file in the same folder
2. re-open it with the validator (raises if the result is unreadable)
3. optionally copy the existing file to the backup folder
4. atomically replace the target
"""

from __future__ import annotations

import os
import secrets
import shutil
import time
from pathlib import Path
from typing import Callable
from .i18n import tr

BACKUP_DIR = Path(os.environ.get("LOCALAPPDATA", Path.home())) / "DocReader" / "backups"


class WriteError(Exception):
    pass


def backup_copy(path: Path) -> Path:
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    stamp = time.strftime("%Y-%m-%d %H%M%S")
    dest = BACKUP_DIR / f"{path.stem} (before edit {stamp}){path.suffix}"
    shutil.copy2(path, dest)
    return dest


def write_document(path: Path, data: bytes, validate: Callable[[bytes], None],
                   backup: bool) -> Path | None:
    """Returns the backup path (if one was made)."""
    path = Path(path)
    tmp = path.with_name(f".{path.stem}.{secrets.token_hex(4)}.docreader-tmp")
    try:
        tmp.write_bytes(data)
        validate(tmp.read_bytes())
    except PermissionError as exc:
        _remove(tmp)
        raise WriteError(tr("Windows doesn't allow writing in this folder:\n{folder}", folder=path.parent)) from exc
    except OSError as exc:
        _remove(tmp)
        raise WriteError(tr("Could not write the file: {error}", error=exc)) from exc
    except Exception as exc:
        _remove(tmp)
        raise WriteError(tr("The saved document failed its check, so nothing was changed.\n\n{error}", error=repr(exc))) from exc

    backup_path = None
    try:
        if backup and path.exists():
            backup_path = backup_copy(path)
        os.replace(tmp, path)
    except PermissionError as exc:
        _remove(tmp)
        raise WriteError(
            tr("“{name}” is open in another program (for example Word), so it can't be "
               "replaced. Close it there and save again, or use Save As.", name=path.name)
        ) from exc
    except OSError as exc:
        _remove(tmp)
        raise WriteError(tr("Could not save: {error}", error=exc)) from exc
    return backup_path


def _remove(p: Path) -> None:
    try:
        p.unlink()
    except OSError:
        pass


def disk_stamp(path: Path) -> tuple[float, int] | None:
    try:
        st = Path(path).stat()
        return (st.st_mtime, st.st_size)
    except OSError:
        return None

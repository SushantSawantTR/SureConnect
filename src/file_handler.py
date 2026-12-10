"""
Document discovery, file-name sanitising and safe archiving.

Nothing in this module deletes files. Processed documents are moved into an
Archive folder so every run can be audited and failed binders can be retried.
"""

from __future__ import annotations

import errno
import logging
import re
import shutil
from pathlib import Path
from typing import Dict, Iterable, List, Tuple

from config import ALLOWED_UPLOAD_EXTENSIONS

logger = logging.getLogger(__name__)

FORBIDDEN_CHARS = r'[~#%&*\\:<>?/|"\']'
ARCHIVE_DIR_NAME = "Archive"


def sanitize_filename(filename: str) -> str:
    """Apply SurePrep's file-name rules: drop ~#%&*\\:<>?/|"' and stray dots/space, max 255."""
    cleaned = re.sub(FORBIDDEN_CHARS, "", filename).strip().strip(".")
    cleaned = re.sub(r"\.{2,}", ".", cleaned)
    if len(cleaned) > 255:
        stem, dot, ext = cleaned.rpartition(".")
        if dot:
            cleaned = f"{stem[: 255 - len(ext) - 1]}.{ext}"
        else:
            cleaned = cleaned[:255]
    return cleaned


def find_documents(folder: Path, locator_no: str) -> List[Path]:
    """Top-level files named '{locator_no}_*' with a supported extension (case-insensitive)."""
    if not folder.is_dir():
        return []
    prefix = f"{locator_no}_".lower()
    matches = [
        p
        for p in folder.iterdir()
        if p.is_file()
        and p.suffix.lower() in ALLOWED_UPLOAD_EXTENSIONS
        and p.name.lower().startswith(prefix)
        and not p.name.startswith("~$")  # Office lock files
    ]
    return sorted(matches, key=lambda p: p.name.lower())


def is_server_output(name: str) -> bool:
    """Results / retry / template workbooks written or shipped by this server - never client documents."""
    lower = name.lower()
    return lower.endswith((".xlsx", ".xlsm", ".xls")) and (
        " - results " in lower or lower == "results.xlsx" or lower.startswith("retry - ")
        or lower.startswith("bulk binder creation"))


def excel_files(folder: Path) -> List[str]:
    if not folder.is_dir():
        return []
    return sorted(p.name for p in folder.iterdir() if p.is_file() and p.suffix.lower() in (".xlsx", ".xlsm", ".xls")
                  and not p.name.startswith("~$"))


def find_orphan_documents(folder: Path, locators: Iterable[str], exclude: Iterable[Path] = ()) -> List[Path]:
    """Supported documents in the folder that no locator in the Excel will pick up."""
    if not folder.is_dir():
        return []
    prefixes = tuple(f"{loc}_".lower() for loc in locators if loc)
    excluded = {p.resolve() for p in exclude}
    orphans = []
    for p in folder.iterdir():
        if not p.is_file() or p.suffix.lower() not in ALLOWED_UPLOAD_EXTENSIONS or p.name.startswith("~$"):
            continue
        if p.resolve() in excluded or is_server_output(p.name):
            continue
        if not p.name.lower().startswith(prefixes):
            orphans.append(p)
    return sorted(orphans, key=lambda p: p.name.lower())


def folder_snapshot(folder: Path) -> Dict[str, Tuple[int, int]]:
    """{file name: (size, mtime_ns)} for top-level files - compared across a wait to detect copying/syncing."""
    snapshot: Dict[str, Tuple[int, int]] = {}
    for p in folder.iterdir():
        try:
            if p.is_file():
                st = p.stat()
                snapshot[p.name] = (st.st_size, st.st_mtime_ns)
        except OSError:
            snapshot[p.name] = (-1, -1)
    return snapshot


def office_lock_present(path: Path) -> bool:
    """Excel creates '~$<name>' next to a workbook while it is open."""
    return (path.parent / f"~${path.name}").exists() or (path.parent / f"~${path.name[2:]}").exists()


def move_into(path: Path, destination_dir: Path) -> Path:
    """
    Move a file into a sub-folder, never overwriting. Uses an atomic rename
    (archive folders live on the same drive), so a locked file raises an error
    and stays exactly where it was - never a half copy.
    """
    destination_dir.mkdir(parents=True, exist_ok=True)
    target = destination_dir / path.name
    counter = 1
    while target.exists():
        target = destination_dir / f"{path.stem} ({counter}){path.suffix}"
        counter += 1
    try:
        path.rename(target)
    except OSError as exc:
        if getattr(exc, "errno", None) != errno.EXDEV:  # anything but "different drive"
            raise
        shutil.copy2(str(path), str(target))
        path.unlink()
    logger.info("Moved %s -> %s", path.name, target)
    return target

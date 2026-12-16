"""
v2.13 Open a binder from the chat in the SurePrep desktop app (SPbinder / SmartWorkPapers).

SurePrep's DownloadBinderPBFX makes a small .pbfx file for the user's own SurePrep login (Mapped_Id = their email).
Opening it starts the desktop app on that binder and signs the user in, so the file is treated like a password:
  * written to a private temporary folder of this Windows user (never the project, Downloads or OneDrive),
  * opened at once with the app Windows has for .pbfx files,
  * deleted after DELETE_AFTER_SECONDS (and any leftovers older than that are removed on the next use),
  * never shown, attached or logged.
SurePrep only makes it when the user may open the binder: 1111 (email is not an active user of the domain),
1120 (no 7216 consent for that user), 1110 (binder status does not allow it), 1147 (deleted).
"""

from __future__ import annotations

import asyncio
import logging
import os
import sys
import tempfile
import time
import uuid
from pathlib import Path
from typing import Callable, Optional

import final_documents

logger = logging.getLogger("sureprep_mcp.open_binder")

DELETE_AFTER_SECONDS = 120
FOLDER_PREFIX = "sureprep-open-"
HINTS = {
    "1111": "the email is not an active SurePrep user of this domain - check it is YOUR SurePrep login email",
    "1120": "SurePrep has no 7216 consent for that user",
    "1110": "the binder's status does not allow opening it yet (SurePrep allows it in verification, verified or with a firm status)",
    "1147": "the binder was deleted",
    "401": "this login may not open that binder (another domain?)",
}


def default_opener(path: Path) -> None:
    if sys.platform != "win32":
        raise OSError("Opening .pbfx files needs Windows with the SurePrep desktop app")
    os.startfile(str(path))  # type: ignore[attr-defined]  # raises OSError when no app is set for .pbfx


def private_folder(base: Optional[Path] = None) -> Path:
    """A new folder only this Windows user can read (the user's own temp folder)."""
    return Path(tempfile.mkdtemp(prefix=FOLDER_PREFIX, dir=str(base) if base else None))


def clean_leftovers(base: Optional[Path] = None, older_than: float = DELETE_AFTER_SECONDS) -> int:
    root = Path(base) if base else Path(tempfile.gettempdir())
    removed = 0
    try:
        candidates = list(root.glob(FOLDER_PREFIX + "*"))
    except OSError:
        return 0
    for folder in candidates:
        try:
            if folder.is_dir() and time.time() - folder.stat().st_mtime >= older_than:
                remove_folder(folder)
                removed += 1
        except OSError:
            continue
    return removed


def remove_folder(folder: Path) -> None:
    for item in folder.glob("*"):
        try:
            item.unlink()
        except OSError:
            pass
    try:
        folder.rmdir()
    except OSError:
        pass


def file_name(served: Optional[str], binder_id: int) -> str:
    name = final_documents.safe_name(Path((served or "").replace("\\", "/")).name) if served else ""
    if not name or not name.lower().endswith(".pbfx"):
        name = f"binder-{int(binder_id)}-{uuid.uuid4().hex[:6]}.pbfx"
    return name


def explain(error_code: Optional[str], message: str) -> str:
    hint = HINTS.get(str(error_code or ""))
    return f"{message} ({hint})" if hint else message


async def open_in_desktop_app(client, binder_id: int, email: str, *, opener: Callable[[Path], None] = default_opener,
                              base: Optional[Path] = None, delete_after: float = DELETE_AFTER_SECONDS):
    """(ok, message). Never returns the file path or content."""
    clean_leftovers(base, delete_after)
    result = await client.download_binder_pbfx(binder_id, email)
    if not result.success:
        return False, explain(result.error_code, result.message)
    folder = private_folder(base)
    path = folder / file_name(result.data.get("file_name"), binder_id)
    try:
        path.write_bytes(result.data["content"])
        opener(path)
    except OSError as exc:
        remove_folder(folder)
        logger.warning("Could not open the binder file for binder %s: %s", binder_id, type(exc).__name__)
        return False, ("SurePrep made the file, but Windows could not open it - is the SurePrep desktop app (SPbinder) "
                       "installed and set to open .pbfx files? The file was deleted again.")
    logger.info("Binder %s opened in the desktop app (file removed after %ss)", binder_id, int(delete_after))
    try:
        asyncio.get_running_loop().call_later(delete_after, remove_folder, folder)
    except RuntimeError:
        pass  # no loop (tests): the next use removes it via clean_leftovers
    return True, "opened"

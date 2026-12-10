"""
Cross-process locks, so the MCP server and the background worker never step on
each other (same folder processed twice, run history or ledger written at once).

Uses operating-system file locks on an open handle (msvcrt on Windows, flock
elsewhere). The OS releases them automatically if the process dies or is
killed, so there is no stale-lock detection, no PID-reuse problem and no
takeover race. A second acquire - from another process OR another task in the
same process - fails until the holder releases.

Who holds a lock is written to a separate "<lock>.info" file for messages.
"""

from __future__ import annotations

import hashlib
import json
import os
import time
from contextlib import contextmanager
from pathlib import Path
from typing import Dict, Iterator, Optional

if os.name == "nt":
    import msvcrt
else:
    import fcntl

_HELD: Dict[str, int] = {}  # lock path -> open file descriptor


class LockBusy(RuntimeError):
    pass


def _os_lock(fd: int) -> bool:
    try:
        if os.name == "nt":
            os.lseek(fd, 0, os.SEEK_SET)
            msvcrt.locking(fd, msvcrt.LK_NBLCK, 1)
        else:
            fcntl.flock(fd, fcntl.LOCK_EX | fcntl.LOCK_NB)
        return True
    except OSError:
        return False


def _os_unlock(fd: int) -> None:
    try:
        if os.name == "nt":
            os.lseek(fd, 0, os.SEEK_SET)
            msvcrt.locking(fd, msvcrt.LK_UNLCK, 1)
        else:
            fcntl.flock(fd, fcntl.LOCK_UN)
    except OSError:
        pass


def try_acquire(path: Path, stale_after: float = 0, purpose: str = "") -> bool:
    """Non-blocking. `stale_after` is accepted for compatibility and ignored (the OS handles dead holders)."""
    key = str(path)
    if key in _HELD:
        return False
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        fd = os.open(key, os.O_RDWR | os.O_CREAT, 0o644)
    except OSError:
        return False
    if not _os_lock(fd):
        os.close(fd)
        return False
    _HELD[key] = fd
    try:
        info = Path(key + ".info")
        info.write_text(json.dumps({"pid": os.getpid(), "at": time.time(), "purpose": purpose}), encoding="utf-8")
    except OSError:
        pass
    return True


def release(path: Path) -> None:
    fd = _HELD.pop(str(path), None)
    if fd is None:
        return
    try:
        Path(str(path) + ".info").unlink()
    except OSError:
        pass
    _os_unlock(fd)
    os.close(fd)


@contextmanager
def locked(path: Path, timeout: float = 10.0, stale_after: float = 0, purpose: str = "") -> Iterator[None]:
    """Blocking lock for short critical sections (history / ledger / jobs file writes)."""
    deadline = time.time() + timeout
    while not try_acquire(path, purpose=purpose):
        if time.time() > deadline:
            raise LockBusy(f"Timed out waiting for {path.name}")
        time.sleep(0.02)
    try:
        yield
    finally:
        release(path)


def folder_lock_path(lock_dir: Path, folder: Path) -> Path:
    """Lock file for a watched folder, kept out of the user's folder."""
    key = hashlib.sha1(str(folder.resolve()).lower().encode("utf-8")).hexdigest()[:16]
    return lock_dir / f"folder-{key}.lock"


def lock_owner(path: Path) -> Optional[dict]:
    try:
        return json.loads(Path(str(path) + ".info").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None

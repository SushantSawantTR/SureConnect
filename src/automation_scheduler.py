"""
Folder-watching automation.

Every N minutes, if '<folder>/Bulk Binder Creation.xlsx' exists:
  1. skip if Excel has it open (~$ lock file) or any file in the folder is still
     changing (sizes/timestamps compared across SUREPREP_FILE_STABLE_SECONDS)
  2. request a FRESH token - a real network call - so bad credentials or an
     outage never consume the Excel
  3. run the bulk pipeline with archiving (Excel claimed before the first call)
Nothing is deleted. Stopping is cooperative: the binder in progress finishes,
remaining rows go to the retry workbook.
"""

from __future__ import annotations

import asyncio
import logging
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Dict, Optional

from file_handler import folder_snapshot, office_lock_present
from file_lock import folder_lock_path, lock_owner, release, try_acquire
from processor import BinderProcessor, RunReport

logger = logging.getLogger(__name__)

MAX_CONSECUTIVE_AUTH_FAILURES = 3


class AutomationScheduler:
    def __init__(self, processor: BinderProcessor, notifier=None, source: str = "Claude Desktop automation") -> None:
        self.processor = processor
        self.settings = processor.settings
        self.notifier = notifier
        self.source = source
        self._last_notified_error: Optional[str] = None
        self.task: Optional[asyncio.Task] = None
        self.folder: Optional[Path] = None
        self.interval_minutes = 0
        self.started_at: Optional[datetime] = None
        self.last_check: Optional[datetime] = None
        self.next_check: Optional[datetime] = None
        self.last_error: Optional[str] = None
        self.last_report: Optional[RunReport] = None
        self.stopped_reason: Optional[str] = None
        self._auth_failures = 0
        self._stopping = False
        self.stats = {"checks": 0, "runs": 0, "binders_submitted": 0, "binders_failed": 0}

    @property
    def is_running(self) -> bool:
        return self.task is not None and not self.task.done()

    def start(self, folder: Path, interval_minutes: int) -> bool:
        if self.is_running:
            return False
        self.folder, self.interval_minutes = folder, interval_minutes
        self.started_at, self.stopped_reason, self.last_error = datetime.now(), None, None
        self._auth_failures, self._stopping = 0, False
        self.task = asyncio.create_task(self._loop(), name="sureprep-automation")
        logger.info("Automation started on %s every %d min (%s)", folder, interval_minutes, self.settings.label)
        return True

    def stop(self, reason: str = "stopped by user") -> bool:
        """Cooperative stop: a run in progress finishes its current binder first."""
        if not self.is_running:
            return False
        self.stopped_reason, self._stopping = reason, True
        if not self.processor.lock.locked():
            self.task.cancel()  # idle, or checking before any claim - safe to cancel
        # Otherwise a run is in progress (ours, or another run we are queued behind): our own stop flag
        # ends ours after the current binders, and a queued run returns at once without processing.
        logger.info("Automation stopping: %s", reason)
        return True

    async def wait_stopped(self, timeout: float) -> None:
        if self.task is not None:
            try:
                await asyncio.wait_for(asyncio.shield(self.task), timeout)
            except (asyncio.TimeoutError, asyncio.CancelledError):
                pass

    async def _loop(self) -> None:
        try:
            while not self._stopping:
                await self.run_once()
                if self._stopping or self.stopped_reason:
                    return
                self.next_check = datetime.now() + timedelta(minutes=self.interval_minutes)
                await asyncio.sleep(self.interval_minutes * 60)
        except asyncio.CancelledError:
            pass

    async def run_once(self) -> Optional[RunReport]:
        """One check of the folder. Public so tests can drive it."""
        self.stats["checks"] += 1
        self.last_check = datetime.now()
        assert self.folder is not None
        excel = self.folder / self.settings.excel_file_name
        try:
            if not excel.exists():
                return None
            if office_lock_present(excel):
                self.last_error = f"'{excel.name}' is open in Excel - waiting until it is closed."
                return None
            before = folder_snapshot(self.folder)
            if self.settings.file_stable_seconds > 0:
                await asyncio.sleep(self.settings.file_stable_seconds)
            if folder_snapshot(self.folder) != before:
                logger.info("Files in %s are still changing; will check again next cycle", self.folder)
                return None

            # Cross-process lock: the MCP server and the background worker never process one folder at once.
            lock = folder_lock_path(self.settings.lock_dir, self.folder)
            if not try_acquire(lock, purpose=f"{self.source}: {self.folder}"):
                owner = lock_owner(lock) or {}
                self.last_error = f"Another process is processing this folder ({owner.get('purpose', 'unknown')})."
                return None
            try:
                return await self._authenticated_run(excel)
            finally:
                release(lock)
        except asyncio.CancelledError:
            raise
        except Exception as exc:  # keep the loop alive
            self.last_error = f"{type(exc).__name__}: {exc}"
            logger.exception("Automation cycle error")
            await self._notify_error(self.last_error)
            return None

    async def _authenticated_run(self, excel: Path) -> Optional[RunReport]:
        auth = await self.processor.client.authenticate(force=True)  # real call = preflight
        if not auth.success:
            if auth.http_status is None and "Network error" in (auth.error_desc or ""):
                self.last_error = f"SurePrep unreachable - will retry next cycle: {auth.message}"
                logger.warning(self.last_error)
                return None
            self._auth_failures += 1
            self.last_error = f"Authentication failed ({self._auth_failures}x): {auth.message}"
            logger.error(self.last_error)
            if self._auth_failures >= MAX_CONSECUTIVE_AUTH_FAILURES:
                # _loop() sees stopped_reason and exits, so is_running becomes False.
                self.stopped_reason = "stopped after repeated authentication failures - fix credentials and re-enable"
                await self._notify_error(f"Automation STOPPED for {self.folder}: {auth.message}", level="error")
            return None
        self._auth_failures = 0

        report = await self.processor.run_bulk(excel, self.folder, trigger="automation", archive=True,
                                               should_stop=lambda: self._stopping)
        self.last_report = report
        if not report.consumed:
            self.last_error = report.fatal_error
            await self._notify_error(report.fatal_error)
        else:
            self.last_error = None
            self._last_notified_error = None
            self.stats["runs"] += 1
            self.stats["binders_submitted"] += report.submitted
            self.stats["binders_failed"] += report.failed
            logger.info("Automation run %s: submitted=%d failed=%d", report.run_id, report.submitted, report.failed)
            if self.notifier:
                title, lines, level = self.notifier.run_message(report, f"{self.source} - {self.folder}")
                await self.notifier.notify(title, lines, level)
        return report

    async def _notify_error(self, message: Optional[str], level: str = "warning") -> None:
        """Alert once per distinct problem, not every cycle."""
        if not self.notifier or not message or message == self._last_notified_error:
            return
        self._last_notified_error = message
        env = self.settings.profile.display if self.settings.profile else ""
        await self.notifier.notify(f"{env} automation problem".strip(),
                                   [f"Source: {self.source}", f"Folder: {self.folder}", message], level)

    def status(self) -> Dict[str, Any]:
        return {
            "running": self.is_running,
            "environment": self.settings.label,
            "folder": str(self.folder) if self.folder else None,
            "interval_minutes": self.interval_minutes,
            "watching_for": self.settings.excel_file_name,
            "started_at": self.started_at.isoformat(timespec="seconds") if self.started_at else None,
            "last_check": self.last_check.isoformat(timespec="seconds") if self.last_check else None,
            "next_check": self.next_check.isoformat(timespec="seconds") if self.next_check and self.is_running else None,
            "last_error": self.last_error,
            "stopped_reason": self.stopped_reason,
            "stats": dict(self.stats),
            "last_run": self.last_report.history_record() if self.last_report else None,
        }

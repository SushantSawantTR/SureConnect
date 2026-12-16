#!/usr/bin/env python3
"""
SurePrep Binder background worker - runs folder automation without Claude Desktop.

Start it with scripts\\install_worker.ps1 (Windows Task Scheduler, at logon, restarts
on failure) or in a console with scripts\\start_worker.bat for troubleshooting.

What it does
  * reads worker/jobs.json - each job is a folder plus the environment (STAGE/PROD)
    the user chose in chat when creating the job (add_background_job tool)
  * runs the same safe pipeline as chat automation for every enabled job, each with
    its own environment, credentials and token (several folders at once)
  * checks each folder every job.check_seconds (default 60 s)
  * picks up job changes (added / paused / removed) within a few seconds
  * writes worker/status.json (heartbeat + per-job state) for list_background_jobs
  * sends Teams / email notifications if configured
  * exits cleanly when worker/stop.request appears (current binders finish first)

Only one worker runs per computer (worker.lock).
"""

from __future__ import annotations

import asyncio
import logging
import os
import sys
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Dict, Optional

sys.path.insert(0, str(Path(__file__).resolve().parent))
# v2.16: one-click (.mcpb) installs ship their Python packages in <root>/lib (no venv).
_BUNDLED_LIB = Path(__file__).resolve().parent.parent / "lib"
if _BUNDLED_LIB.is_dir():
    sys.path.insert(1, str(_BUNDLED_LIB))

from automation_scheduler import AutomationScheduler  # noqa: E402
from config import Settings, load_settings  # noqa: E402
from credentials import load_credentials  # noqa: E402
from file_lock import release, try_acquire  # noqa: E402
from jobs import JobStore, is_folder_job  # noqa: E402
from logging_setup import setup_logging  # noqa: E402
from notifier import Notifier  # noqa: E402
from processor import BinderProcessor  # noqa: E402
from status_watch import StatusWatch  # noqa: E402
from sureprep_client import SurePrepV7Client  # noqa: E402

__version__ = "2.16.0-v7"
logger = logging.getLogger("sureprep_worker")


class JobRunner:
    """One watched folder in one environment, with its own client, token and processor."""

    def __init__(self, job: Dict[str, Any], client_factory: Callable[[Settings], SurePrepV7Client],
                 notifier_factory: Callable[[Settings], Optional[Notifier]]) -> None:
        self.job = dict(job)
        self.error: Optional[str] = None
        self.settings = load_settings()
        env = job["environment"]
        if env not in self.settings.allowed_environments:
            self.error = f"Environment '{env}' is not enabled on this computer (SUREPREP_ALLOWED_ENVS)."
            self.scheduler = None
            return
        self.settings.apply_environment(self.settings.profiles[env], job.get("domain", ""))
        self.client = client_factory(self.settings)
        self.processor = BinderProcessor(self.client, self.settings)
        self.scheduler = AutomationScheduler(self.processor, notifier_factory(self.settings),
                                             source=f"Background worker job {job['id']}")

    def start(self) -> None:
        folder = Path(self.job["folder"])
        if self.scheduler is None:
            return
        if not folder.is_dir():
            self.error = f"Folder not found: {folder}"
            return
        self.error = None
        self.scheduler.start(folder, interval_minutes=max(15, int(self.job.get("check_seconds", 60))) / 60)

    def stop(self, reason: str) -> None:
        if self.scheduler:
            self.scheduler.stop(reason)

    @property
    def running(self) -> bool:
        return bool(self.scheduler and self.scheduler.is_running)

    async def close(self, timeout: float = 900) -> None:
        """Wait for the binders in progress to finish; never close the client under a running batch."""
        if self.scheduler:
            await self.scheduler.wait_stopped(timeout=timeout)
            if not self.scheduler.is_running:
                await self.client.aclose()

    def status(self) -> Dict[str, Any]:
        data = {"job": self.job, "error": self.error, "stats": {"runs": 0, "binders_submitted": 0, "binders_failed": 0},
                "run_in_progress": False}
        if self.scheduler:
            data.update(self.scheduler.status())
            data["run_in_progress"] = self.processor.lock.locked()
        return data


class WatchRunner:
    """v2.12: status alerts / morning digest for one environment + domain (read-only), same interface as JobRunner."""

    def __init__(self, job: Dict[str, Any], client_factory: Callable[[Settings], SurePrepV7Client],
                 notifier_factory: Callable[[Settings], Optional[Notifier]]) -> None:
        self.job = dict(job)
        self.error: Optional[str] = None
        self.watch: Optional[StatusWatch] = None
        self._task: Optional[asyncio.Task] = None
        self._stop = asyncio.Event()
        self.settings = load_settings()
        env = job["environment"]
        if env not in self.settings.allowed_environments:
            self.error = f"Environment '{env}' is not enabled on this computer (SUREPREP_ALLOWED_ENVS)."
            return
        self.settings.apply_environment(self.settings.profiles[env], job.get("domain", ""))
        self.client = client_factory(self.settings)
        self.processor = BinderProcessor(self.client, self.settings)
        self.watch = StatusWatch(self.job, self.settings, self.client, self.processor, notifier_factory(self.settings))

    def start(self) -> None:
        if self.watch is None or self.running:
            return
        self._stop.clear()
        self._task = asyncio.get_running_loop().create_task(self._loop())

    async def _loop(self) -> None:
        interval = max(300, int(self.job.get("check_seconds", 900)))
        while not self._stop.is_set():
            try:
                await self.watch.check_once()
                self.error = self.watch.last_error
            except Exception:  # one bad round must not end the watch
                logger.exception("Status watch %s round failed", self.job["id"])
                self.error = "The last status check failed - see worker.log"
            try:
                await asyncio.wait_for(self._stop.wait(), timeout=interval)
            except asyncio.TimeoutError:
                pass

    def stop(self, reason: str) -> None:
        self._stop.set()

    @property
    def running(self) -> bool:
        return bool(self._task and not self._task.done())

    async def close(self, timeout: float = 60) -> None:
        if self._task:
            try:
                await asyncio.wait_for(asyncio.shield(self._task), timeout=timeout)
            except (asyncio.TimeoutError, Exception):
                pass
        if self.watch is not None and not self.running:
            await self.client.aclose()

    def status(self) -> Dict[str, Any]:
        data = {"job": self.job, "error": self.error, "run_in_progress": False}
        if self.watch is not None:
            data.update(self.watch.status())
        return data


def default_client_factory(settings: Settings) -> SurePrepV7Client:
    env, domain = settings.environment, settings.domain
    # Remembered logins only - nobody is there to answer a login window.
    return SurePrepV7Client(settings, lambda: load_credentials(env, domain, include_session=False))


def default_notifier_factory(settings: Settings) -> Optional[Notifier]:
    notifier = Notifier(settings)
    return notifier if notifier.channels() else None


class Worker:
    def __init__(self, settings: Settings, client_factory=default_client_factory,
                 notifier_factory=default_notifier_factory, tick_seconds: float = 5.0) -> None:
        self.settings = settings
        self.store = JobStore(settings.worker_dir, settings.lock_dir)
        self.client_factory = client_factory
        self.notifier_factory = notifier_factory
        self.tick = tick_seconds
        self.runners: Dict[str, Any] = {}  # JobRunner (folder jobs) or WatchRunner (status alerts)
        self.started = datetime.now()
        self._jobs_mtime: Optional[float] = None

    def sync_jobs(self) -> None:
        """Start new/resumed jobs, stop paused/removed/changed ones."""
        wanted = {j["id"]: j for j in self.store.load() if j.get("enabled", True)}
        for job_id, runner in list(self.runners.items()):
            job = wanted.get(job_id)
            if job is None or job != runner.job:
                runner.stop("job paused, removed or changed")
                if not runner.running:
                    self.runners.pop(job_id)
                    asyncio.get_running_loop().create_task(runner.close())
        for job_id, job in wanted.items():
            if job_id not in self.runners:
                runner_class = JobRunner if is_folder_job(job) else WatchRunner
                runner = runner_class(job, self.client_factory, self.notifier_factory)
                runner.start()
                self.runners[job_id] = runner
                logger.info("Job %s started: %s on %s", job_id, job["folder"] or "status alerts", job["environment"].upper())
            elif (is_folder_job(job) and not self.runners[job_id].running and self.runners[job_id].error
                  and Path(job["folder"]).is_dir()):
                self.runners[job_id].start()  # folder came back (e.g. OneDrive finished syncing)

    def status(self, state: str = "running") -> Dict[str, Any]:
        return {
            "state": state,
            "pid": os.getpid(),
            "version": __version__,
            "started": self.started.isoformat(timespec="seconds"),
            "heartbeat": datetime.now().isoformat(timespec="seconds"),
            # So the MCP server can detect the worker running with different settings (e.g. a value only in
            # the Claude Desktop config, which the worker cannot see).
            "paths": {"data_dir": str(self.settings.data_dir), "log_dir": str(self.settings.log_dir),
                      "lock_dir": str(self.settings.lock_dir), "worker_dir": str(self.settings.worker_dir)},
            "urls": {name: p.base_url for name, p in self.settings.profiles.items()},
            "jobs": {job_id: r.status() for job_id, r in self.runners.items()},
        }

    async def run(self, max_ticks: Optional[int] = None) -> None:
        lock = self.settings.lock_dir / "worker.lock"
        if not try_acquire(lock, stale_after=10 ** 9, purpose="background worker"):
            logger.error("Another background worker is already running on this computer - exiting.")
            return
        try:
            if self.store.stop_file.exists():
                self.store.stop_file.unlink()  # stale request from an earlier stop
            logger.info("Background worker %s started (pid %s)", __version__, os.getpid())
            ticks = 0
            while True:
                if self.store.stop_file.exists():
                    logger.info("Stop requested - finishing in-flight binders")
                    break
                try:
                    self.sync_jobs()
                    self.store.write_status(self.status())
                except Exception:  # one bad tick (file in use, bad jobs.json ...) must not kill the worker
                    logger.exception("Worker tick failed - continuing")
                ticks += 1
                if max_ticks is not None and ticks >= max_ticks:
                    break
                await asyncio.sleep(self.tick)
        finally:
            for runner in self.runners.values():
                runner.stop("worker stopping")
            self.store.write_status(self.status(state="stopping"))
            await asyncio.gather(*(runner.close() for runner in self.runners.values()), return_exceptions=True)
            self.store.write_status(self.status(state="stopped"))
            try:
                self.store.stop_file.unlink()
            except OSError:
                pass
            release(lock)
            logger.info("Background worker stopped")


def main() -> None:
    settings = load_settings()
    setup_logging(settings.log_dir, "worker.log", settings.log_level, stderr=sys.stderr is not None)
    try:
        asyncio.run(Worker(settings).run())
    except KeyboardInterrupt:
        pass
    except Exception:
        logger.exception("Background worker crashed")  # pythonw has no console - make sure it reaches worker.log
        raise


if __name__ == "__main__":
    main()

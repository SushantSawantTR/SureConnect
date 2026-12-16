"""
Background-job store shared by the MCP server (control panel) and the worker.

  worker/jobs.json     the jobs: one watched folder + the environment the user chose for it, or (v2.12,
                       kind "status_watch") status alerts / morning digest for one environment + domain
  worker/status.json   written by the worker every few seconds (heartbeat + per-job state)
  worker/stop.request  created to ask the worker to finish in-flight binders and exit

No secrets are stored here.
"""

from __future__ import annotations

import json
import time
import uuid
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

from file_lock import locked

HEARTBEAT_STALE_SECONDS = 90
WATCH_KIND = "status_watch"


def is_folder_job(job: Dict[str, Any]) -> bool:
    return job.get("kind", "folder") == "folder"


def _now() -> str:
    return datetime.now().isoformat(timespec="seconds")


def _same_folder(a: str, b: str) -> bool:
    try:
        return Path(a).resolve() == Path(b).resolve() or str(Path(a).resolve()).lower() == str(Path(b).resolve()).lower()
    except OSError:
        return a.lower() == b.lower()


class JobStore:
    def __init__(self, worker_dir: Path, lock_dir: Path) -> None:
        self.worker_dir = worker_dir
        self.jobs_file = worker_dir / "jobs.json"
        self.status_file = worker_dir / "status.json"
        self.stop_file = worker_dir / "stop.request"
        self._lock = lock_dir / "jobs.lock"

    # ------------------------------------------------------------------ jobs
    def load(self) -> List[Dict[str, Any]]:
        try:
            data = json.loads(self.jobs_file.read_text(encoding="utf-8"))
            return data.get("jobs", []) if isinstance(data, dict) else []
        except (OSError, ValueError):
            return []

    def _save(self, jobs: List[Dict[str, Any]]) -> None:
        self.worker_dir.mkdir(parents=True, exist_ok=True)
        tmp = self.jobs_file.with_suffix(".tmp")
        tmp.write_text(json.dumps({"jobs": jobs}, indent=2), encoding="utf-8")
        tmp.replace(self.jobs_file)

    def find_by_folder(self, folder: str) -> Optional[Dict[str, Any]]:
        return next((j for j in self.load() if is_folder_job(j) and _same_folder(j["folder"], folder)), None)

    def get(self, job_id: str) -> Optional[Dict[str, Any]]:
        return next((j for j in self.load() if j["id"] == job_id), None)

    def add(self, folder: str, environment: str, check_seconds: int, domain: str = "") -> Dict[str, Any]:
        with locked(self._lock, purpose="jobs"):
            jobs = self.load()
            if any(is_folder_job(j) and _same_folder(j["folder"], folder) for j in jobs):
                raise ValueError("A background job already watches this folder")
            job = {"id": uuid.uuid4().hex[:8], "folder": folder, "environment": environment, "domain": domain,
                   "check_seconds": int(check_seconds), "enabled": True, "created_at": _now(), "updated_at": _now()}
            jobs.append(job)
            self._save(jobs)
            return job

    def add_watch(self, environment: str, domain: str, check_seconds: int, digest_time: str = "",
                  days: int = 30, documents: bool = False) -> Dict[str, Any]:
        """v2.12: status alerts (and an optional daily digest) for one environment + domain - read-only."""
        with locked(self._lock, purpose="jobs"):
            jobs = self.load()
            if any(not is_folder_job(j) and j["environment"] == environment and
                   (j.get("domain") or "").upper() == (domain or "").upper() for j in jobs):
                raise ValueError("Status alerts are already set up for this environment + domain")
            job = {"id": uuid.uuid4().hex[:8], "kind": WATCH_KIND, "folder": "", "environment": environment,
                   "domain": domain, "check_seconds": int(check_seconds), "digest_time": digest_time or "",
                   "days": int(days), "documents": bool(documents), "enabled": True, "created_at": _now(),
                   "updated_at": _now()}
            jobs.append(job)
            self._save(jobs)
            return job

    def update(self, job_id: str, **changes: Any) -> Optional[Dict[str, Any]]:
        with locked(self._lock, purpose="jobs"):
            jobs = self.load()
            for job in jobs:
                if job["id"] == job_id:
                    job.update(changes, updated_at=_now())
                    self._save(jobs)
                    return job
            return None

    def remove(self, job_id: str) -> bool:
        with locked(self._lock, purpose="jobs"):
            jobs = self.load()
            remaining = [j for j in jobs if j["id"] != job_id]
            if len(remaining) == len(jobs):
                return False
            self._save(remaining)
            return True

    # ---------------------------------------------------------------- status
    def write_status(self, status: Dict[str, Any]) -> bool:
        """Best effort: on Windows the replace fails while a reader has the file open - retry, never raise."""
        try:
            self.worker_dir.mkdir(parents=True, exist_ok=True)
            tmp = self.status_file.with_suffix(".tmp")
            tmp.write_text(json.dumps(status, indent=2, default=str), encoding="utf-8")
        except OSError:
            return False
        for _ in range(10):
            try:
                tmp.replace(self.status_file)
                return True
            except OSError:
                time.sleep(0.05)
        return False

    def read_status(self) -> Dict[str, Any]:
        try:
            return json.loads(self.status_file.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return {}

    def worker_alive(self) -> bool:
        status = self.read_status()
        try:
            beat = datetime.fromisoformat(status.get("heartbeat", ""))
        except ValueError:
            return False
        return status.get("state") == "running" and (datetime.now() - beat).total_seconds() < HEARTBEAT_STALE_SECONDS

    def request_stop(self) -> None:
        self.worker_dir.mkdir(parents=True, exist_ok=True)
        self.stop_file.write_text(_now(), encoding="utf-8")

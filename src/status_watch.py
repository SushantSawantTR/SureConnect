"""
Status-change alerts and the morning digest (v2.12) - run by the background worker, read-only.

One "status_watch" job per environment + domain (watch_binder_status tool). Every check_seconds it reads the current
SurePrep status of the binders this tool made there in the last `days` days (newest first, capped), compares it with
the status it saw last time, and sends ONE Teams / email message listing the binders that moved. The first check only
records the starting point (no alert). With digest_time ("HH:MM", this PC's local time) it also sends the attention
briefing once a day, at the first check after that time.

Remembered on disk (worker/status_watch_<scope>.json): binder ID -> last status name/ID and when it was seen, the
date of the last digest and the last problem reported. No names, emails or SSNs. Locators appear in messages only
when SUREPREP_NOTIFY_INCLUDE_LOCATORS=1.
"""

from __future__ import annotations

import asyncio
import json
import logging
from datetime import datetime
from pathlib import Path
from typing import Any, Awaitable, Callable, Dict, List, Optional

import briefing
import final_documents
from sureprep_client import VERIFIED_NO_STATUS

logger = logging.getLogger("sureprep_worker.status_watch")

MAX_BINDERS = 60
DOCUMENT_CHECK_MINUTES = 60  # v2.13: new-final-document checks, at most once an hour per binder


def parse_digest_time(value: Any) -> Optional[str]:
    """'8:30' / '08:30' -> '08:30'; '' -> ''; anything else -> None (invalid)."""
    text = str(value or "").strip()
    if not text:
        return ""
    try:
        hours, minutes = text.split(":")
        h, m = int(hours), int(minutes)
    except ValueError:
        return None
    return f"{h:02d}:{m:02d}" if 0 <= h <= 23 and 0 <= m <= 59 else None


class StatusWatch:
    """The work of one status_watch job (no scheduling - the runner calls check_once)."""

    def __init__(self, job: Dict[str, Any], settings, client, processor, notifier,
                 sleep: Callable[[float], Awaitable[None]] = asyncio.sleep,
                 clock: Callable[[], datetime] = datetime.now) -> None:
        self.job = job
        self.settings = settings
        self.client = client
        self.processor = processor
        self.notifier = notifier
        self.sleep = sleep
        self.clock = clock
        self.state_file: Path = settings.worker_dir / f"status_watch_{settings.scope}.json"
        self.last_check: Optional[str] = None
        self.last_error: Optional[str] = None
        self.alerts_sent = 0
        self.digests_sent = 0
        self.document_alerts = 0

    # ---------------------------------------------------------------- state
    def load_state(self) -> Dict[str, Any]:
        try:
            data = json.loads(self.state_file.read_text(encoding="utf-8"))
            return data if isinstance(data, dict) else {}
        except (OSError, ValueError):
            return {}

    def save_state(self, state: Dict[str, Any]) -> None:
        try:
            self.state_file.parent.mkdir(parents=True, exist_ok=True)
            tmp = self.state_file.with_suffix(".tmp")
            tmp.write_text(json.dumps(state, indent=2), encoding="utf-8")
            tmp.replace(self.state_file)
        except OSError as exc:
            logger.warning("Could not save %s: %s", self.state_file.name, type(exc).__name__)

    # ---------------------------------------------------------------- binders
    def binders(self) -> List[Dict[str, Any]]:
        rows, _ = self.processor.export_rows(days=int(self.job.get("days") or 30), env=self.settings.environment)
        domain = (self.settings.domain or "").upper()
        seen, found = set(), []
        for r in rows:
            bid = r.get("Binder ID")
            if bid and str(r.get("Domain") or "").upper() == domain and int(bid) not in seen:
                seen.add(int(bid))
                found.append({"binder_id": int(bid), "locator": r.get("Locator_No")})
        return found[:MAX_BINDERS]

    def _who(self, binder_id: int, locator: Optional[str]) -> str:
        return f"{binder_id}" + (f" ({locator})" if locator and self.settings.notify_include_locators else "")

    @staticmethod
    def next_step(binder_id: int, status_name: str) -> str:
        if "review" in status_name.lower() or status_name == VERIFIED_NO_STATUS:
            return f"ask Claude: \"open the review wizard for binder {binder_id}\""
        if briefing.is_final(status_name):
            return "finished"
        return f"ask Claude: \"tell me everything about binder {binder_id}\""

    async def _notify(self, title: str, lines: List[str], level: str = "info") -> None:
        if self.notifier is None:
            return
        try:
            await self.notifier.notify(title, lines, level=level)
        except Exception as exc:  # a channel problem never stops the watch
            logger.warning("Notification failed: %s", type(exc).__name__)

    # ---------------------------------------------------------------- check
    async def check_once(self) -> List[Dict[str, Any]]:
        """One round: returns the status changes found (also notified)."""
        state = self.load_state()
        known: Dict[str, Any] = state.setdefault("binders", {})
        first_round = not state.get("baseline_done")
        changes: List[Dict[str, Any]] = []
        failures: List[str] = []
        targets = self.binders()
        for target in targets:
            bid = target["binder_id"]
            result = await self.client.get_status(bid)
            await self.sleep(self.settings.briefing_pause_seconds)
            if not result.success:
                failures.append(result.message)
                continue
            name = str(result.data.get("status") or "unknown")
            previous = known.get(str(bid))
            if previous and previous.get("status") != name and not first_round:
                changes.append({"binder_id": bid, "locator": target["locator"], "from": previous.get("status"), "to": name})
            known.setdefault(str(bid), {}).update({"status": name, "status_id": result.data.get("status_id"),
                                                   "seen": self.clock().isoformat(timespec="seconds")})
        state["baseline_done"] = True
        now = self.clock()
        self.last_check = now.isoformat(timespec="seconds")
        where = self.settings.label.split(" (")[0]

        # One problem message per distinct problem (e.g. the remembered login stopped working), not every round.
        problem = None
        if targets and len(failures) == len(targets):
            problem = f"Could not read any binder status on {where}: {failures[0]}"
        self.last_error = problem
        if problem and state.get("last_problem") != problem:
            await self._notify(f"Status alerts paused - {where}", [problem, "Fix the login (say 're-enter credentials' in "
                                                                          "Claude, with 'Remember' ticked); checks continue."],
                               level="warning")
        state["last_problem"] = problem

        if changes:
            title = f"{len(changes)} binder{'s' if len(changes) != 1 else ''} changed status - {where}"
            lines = [f"{self._who(c['binder_id'], c['locator'])}: {c['from']} → {c['to']} - {self.next_step(c['binder_id'], c['to'])}"
                     for c in changes]
            await self._notify(title, lines, level="info")
            self.alerts_sent += 1

        if self.job.get("documents"):
            await self._check_documents(targets, known, where, now)

        digest = parse_digest_time(self.job.get("digest_time"))
        today = now.date().isoformat()
        if digest and now.strftime("%H:%M") >= digest and state.get("digest_date") != today:
            brief = await briefing.build(self.client, self.processor, self.settings, days=int(self.job.get("days") or 30),
                                         pause=self.settings.briefing_pause_seconds, sleep=self.sleep)
            await self._notify(f"Morning briefing - {where}",
                               briefing.notification_lines(brief, self.settings.notify_include_locators), level="info")
            state["digest_date"] = today
            self.digests_sent += 1
        self.save_state(state)
        return changes

    async def _check_documents(self, targets: List[Dict[str, Any]], known: Dict[str, Any], where: str,
                               now: datetime) -> None:
        """v2.13: one message listing binders with NEW final documents. The first look at a binder only records what
        it has (no message); deleted binders are skipped. Type + version only - names can contain client names."""
        found: List[str] = []
        for target in targets:
            bid = target["binder_id"]
            entry = known.get(str(bid))
            if not entry or str(entry.get("status_id")) == "5":
                continue
            last = entry.get("docs_checked")
            if last:
                try:
                    if (now - datetime.fromisoformat(last)).total_seconds() < DOCUMENT_CHECK_MINUTES * 60:
                        continue
                except ValueError:
                    pass
            result = await self.client.get_documents(bid)
            await self.sleep(self.settings.briefing_pause_seconds)
            if not result.success and str(result.error_code) != final_documents.NO_DOCUMENTS_CODE:
                continue
            docs = final_documents.parse(result.data) if result.success else []
            ids = sorted(d.document_id for d in docs)
            if "docs" in entry:
                new = [d for d in docs if d.document_id not in set(entry["docs"])]
                if new:
                    found += final_documents.new_document_lines(bid, self._who(bid, target["locator"]), new)
            entry["docs"] = ids
            entry["docs_checked"] = now.isoformat(timespec="seconds")
        if found:
            await self._notify(f"New final documents - {where}", found, level="success")
            self.document_alerts += 1

    def status(self) -> Dict[str, Any]:
        return {"last_check": self.last_check, "last_error": self.last_error,
                "stats": {"alerts_sent": self.alerts_sent, "digests_sent": self.digests_sent,
                          "document_alerts": self.document_alerts},
                "notifications": bool(self.notifier)}

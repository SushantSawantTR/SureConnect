"""
Attention briefing (v2.12): "What needs my attention today?" - read-only.

Looks at the binders this tool created or added to in the logged-in environment + domain (run history, last N days)
and sorts them by what to do next:

  ⚠️ needs fixing        rows that failed in a run (not created, or upload/submit failed)
  👀 ready for review    SurePrep status name contains "review"
  📨 waiting on client   open client requests (documents to upload / sign), from GetBinderPendingItems
  🐢 no recent activity  newest audit-log entry is STUCK_DAYS or more old
  ⏳ in progress         everything else that is not finished
  ✅ finished            status name looks final (completed, closed, delivered, ...) - counted only

SurePrep calls per binder: GetStatus; for binders that are not finished also GetBinderAuditLog, GetBinderDetails and
GetBinderPendingItems (capped by max_deep). Calls are made one at a time with a short pause, because SurePrep's rate
limits are not published. Status names are SurePrep's own (they differ per domain); nothing is guessed beyond the
keyword buckets above.
"""

from __future__ import annotations

import asyncio
import logging
from dataclasses import dataclass, field
from datetime import datetime, timezone
from typing import Any, Awaitable, Callable, Dict, List, Optional

import binder360
import dashboard
from sureprep_client import VERIFIED_NO_STATUS, is_verified_no_status

logger = logging.getLogger("sureprep_mcp.briefing")

FINAL_WORDS = ("complete", "final", "closed", "delivered", "cancel", "delete", "archiv")
FAILED = {"INVALID", "NO_DOCUMENTS", "CREATE_FAILED", "UPLOAD_FAILED", "SUBMIT_FAILED", "NOT_PROCESSED", "UNKNOWN"}
BUCKETS = [("fix", "⚠️ Needs fixing"), ("review", "👀 Ready for review"), ("client", "📨 Waiting on the client"),
           ("quiet", "🐢 No recent activity"), ("progress", "⏳ In progress"), ("unread", "❓ Could not read")]


def is_final(status_name: str, status_id: Any = None) -> bool:
    if is_verified_no_status(status_id) or status_name == VERIFIED_NO_STATUS:
        return False  # verified by SurePrep, waiting for the firm - not finished
    name = (status_name or "").lower()
    return any(word in name for word in FINAL_WORDS) or str(status_id) == "5"


@dataclass
class Item:
    bucket: str
    binder_id: Optional[int]
    locator: Optional[str]
    status: str = ""
    reason: str = ""
    next_step: str = ""


@dataclass
class Briefing:
    scope_label: str
    days: int
    items: List[Item] = field(default_factory=list)
    finished: int = 0
    checked: int = 0
    skipped_deep: int = 0
    skipped_binders: int = 0
    statuses: Dict[str, int] = field(default_factory=dict)

    def bucket(self, key: str) -> List[Item]:
        return [i for i in self.items if i.bucket == key]

    def counts(self) -> Dict[str, int]:
        return {key: len(self.bucket(key)) for key, _ in BUCKETS}

    @property
    def headline(self) -> str:
        c = self.counts()
        parts = [f"{c['review']} ready for review", f"{c['client']} waiting on the client", f"{c['quiet']} with no recent activity",
                 f"{c['fix']} need fixing"]
        return f"{self.checked} binder{'s' if self.checked != 1 else ''} checked: " + ", ".join(parts) + f", {self.finished} finished."


async def _no_sleep(_seconds: float) -> None:
    return None


async def build(client, processor, settings, days: int = 30, max_binders: int = 40, max_deep: int = 25,
                pause: float = 0.25, sleep: Callable[[float], Awaitable[None]] = asyncio.sleep,
                now: Optional[datetime] = None) -> Briefing:
    now = now or datetime.now(timezone.utc)
    where = settings.label.split(" (")[0]
    brief = Briefing(where, days)
    rows, _ = processor.export_rows(days=days, env=settings.environment)
    domain = (settings.domain or "").upper()
    rows = [r for r in rows if str(r.get("Domain") or "").upper() == domain]

    # 1. Rows that never became a binder (newest first, one line per locator). A locator that got a binder in a
    #    LATER run (fixed and processed again) is not listed.
    fixed_later: Dict[str, int] = {}
    for index, r in enumerate(rows):
        loc = str(r.get("Locator_No") or "").lower()
        if loc and r.get("Binder ID") and loc not in fixed_later:
            fixed_later[loc] = index  # rows are newest first: the first hit is the newest binder for the locator
    seen_failed = set()
    for index, r in enumerate(rows):
        if r.get("Binder ID") or str(r.get("Status")) not in FAILED:
            continue
        key = str(r.get("Locator_No") or r.get("Run ID"))
        if key in seen_failed or fixed_later.get(key.lower(), len(rows)) < index:
            continue
        seen_failed.add(key)
        brief.items.append(Item("fix", None, r.get("Locator_No"), str(r.get("Status")),
                                dashboard.problem_key(r.get("Error")),
                                "fix the row in the Failed folder's retry sheet and process it again"))

    # 2. Binders, newest first, each once (its latest history entry decides "submit failed").
    latest: Dict[int, Dict[str, Any]] = {}
    for r in rows:
        if r.get("Binder ID") and int(r["Binder ID"]) not in latest:
            latest[int(r["Binder ID"])] = r
    binder_ids = list(latest)
    brief.skipped_binders = max(0, len(binder_ids) - max_binders)
    deep_done = 0
    for binder_id in binder_ids[:max_binders]:
        row = latest[binder_id]
        locator = row.get("Locator_No")
        brief.checked += 1
        status = await client.get_status(binder_id)
        await sleep(pause)
        if not status.success:
            brief.items.append(Item("unread", binder_id, locator, "", status.message,
                                    f"\"tell me everything about binder {binder_id}\""))
            continue
        name = str(status.data.get("status") or "unknown")
        brief.statuses[name] = brief.statuses.get(name, 0) + 1
        if str(row.get("Status")) in ("SUBMIT_FAILED", "UPLOAD_FAILED"):
            brief.items.append(Item("fix", binder_id, locator, name, f"{row.get('Status')} in run {row.get('Run ID')}",
                                    f"retry: \"add these documents to binder {binder_id}\" (no new documents = submit only)"))
            continue
        if is_final(name, status.data.get("status_id")):
            brief.finished += 1
            continue
        waiting = quiet_days = None
        if deep_done < max_deep:
            deep_done += 1
            audit = await client.get_audit_log(binder_id)
            await sleep(pause)
            if audit.success:
                quiet_days = binder360.days_since_activity(audit.data, now)
            details = await client.get_binder_details(binder_id)
            await sleep(pause)
            d = details.data if details.success and isinstance(details.data, dict) else {}
            client_id, tax_year = binder360._ci(d, "ClientID"), binder360._ci(d, "TaxYear")
            if client_id and tax_year:
                pending = await client.get_pending_items(int(tax_year), str(client_id))
                await sleep(pause)
                if pending.success:
                    counts = binder360.pending_counts(pending.data)
                    waiting = counts.get("client documents waiting for upload", 0) + \
                        counts.get("client documents waiting for signature", 0)
        else:
            brief.skipped_deep += 1
        if is_verified_no_status(status.data.get("status_id")):
            brief.items.append(Item("review", binder_id, locator, name, "SurePrep verification done",
                                    f"\"open the review wizard for binder {binder_id}\""))
        elif "review" in name.lower():
            brief.items.append(Item("review", binder_id, locator, name, "",
                                    f"\"open the review wizard for binder {binder_id}\""))
        elif waiting:
            brief.items.append(Item("client", binder_id, locator, name,
                                    f"{waiting} request{'s' if waiting != 1 else ''} open with the client",
                                    f"\"draft the follow-up for binder {binder_id}\""))
        elif quiet_days is not None and quiet_days >= binder360.STUCK_DAYS:
            brief.items.append(Item("quiet", binder_id, locator, name, f"no recorded activity for {quiet_days} days",
                                    f"\"tell me everything about binder {binder_id}\""))
        else:
            brief.items.append(Item("progress", binder_id, locator, name, ""))
    logger.info("Briefing for %s: %s", settings.scope, brief.counts())
    return brief


def _who(item: Item, include_locator: bool = True) -> str:
    if item.binder_id is None:
        return f"row {item.locator}" if include_locator and item.locator else "a row"
    return f"{item.binder_id}" + (f" ({item.locator})" if include_locator and item.locator else "")


def render(brief: Briefing) -> List[str]:
    """Chat answer."""
    lines = [f"🗓️ What needs your attention - {brief.scope_label}, binders made with this tool in the last {brief.days} days",
             brief.headline, ""]
    if not brief.checked and not brief.items:
        return lines[:1] + [f"No binders made with this tool in the last {brief.days} days here. "
                            "Ask for a longer period (e.g. 90 days), or another environment / domain."]
    for key, title in BUCKETS:
        items = brief.bucket(key)
        if not items:
            continue
        if key == "progress":
            lines.append(f"{title} ({len(items)}): " + ", ".join(f"{_who(i)} {i.status}" for i in items[:15])
                         + (" …" if len(items) > 15 else ""))
            continue
        lines.append(f"{title} ({len(items)})")
        for i in items[:20]:
            bits = [_who(i)] + [x for x in (i.status, i.reason) if x]
            lines.append("  • " + " · ".join(bits) + (f" → {i.next_step}" if i.next_step else ""))
        if len(items) > 20:
            lines.append(f"  … and {len(items) - 20} more")
    if brief.finished:
        lines.append(f"✅ Finished ({brief.finished}) - not listed.")
    notes = []
    if brief.skipped_binders:
        notes.append(f"{brief.skipped_binders} older binders were not checked (limit reached) - ask for fewer days")
    if brief.skipped_deep:
        notes.append(f"{brief.skipped_deep} binders got a status check only (activity and client requests were skipped "
                     "to keep the number of SurePrep calls low)")
    if notes:
        lines += ["", "Note: " + "; ".join(notes) + "."]
    lines += ["", "Read live from SurePrep (status, audit log, pending items); nothing was changed. "
              "Binders made in FileRoom or on other PCs are not included."]
    return lines


def notification_lines(brief: Briefing, include_locators: bool = False) -> List[str]:
    """For the morning digest (Teams / email): no client names; locators only when allowed."""
    lines = [brief.headline]
    for key, title in BUCKETS:
        if key == "progress":
            continue
        items = brief.bucket(key)
        if items:
            shown = ", ".join(_who(i, include_locators) for i in items[:10]) + (" …" if len(items) > 10 else "")
            lines.append(f"{title}: {shown}")
    lines.append("Ask Claude \"what needs my attention today?\" for the details and next steps.")
    return lines

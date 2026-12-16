"""
Binder 360 (v2.11): everything about ONE binder in a single answer - read-only.

Sources (each read independently; a section SurePrep refuses is shown as "not available", the rest still shows):
  * BinderInfo/GetBinderDetails/{id}     client, owner, members, office, service, template, tax year, dates
  * Binder/GetStatus                     current status and since when (same call as get_binder_status)
  * Binder/GetBindersStatusWithStates    states and localities
  * Binder/GetBinderAuditLog             who did what and when (the last actions show where it stopped)
  * BinderInfo/GetBinderPendingItems     uncleared notes, unreviewed items, open client requests (per client + tax year)
  * this tool's own run history          when it was created here, documents uploaded, Additive, time taken

Nothing is guessed: a value SurePrep did not return is left out. Answers are shown in chat only and never logged.
"""

from __future__ import annotations

import logging
from dataclasses import dataclass, field
from datetime import datetime, timezone
from typing import Any, Dict, List, Optional

from sureprep_client import is_verified_no_status

logger = logging.getLogger("sureprep_mcp.binder360")

STUCK_DAYS = 5  # "no activity for N days" (latest audit-log entry) is pointed out from this many days on
AUDIT_LINES = 5


def _ci(record: Dict[str, Any], *names: str) -> Any:
    lowered = {str(k).lower(): v for k, v in record.items()}
    for name in names:
        if name.lower() in lowered:
            return lowered[name.lower()]
    return None


def _blank(value: Any) -> bool:
    return value is None or (isinstance(value, str) and not value.strip()) or (isinstance(value, (list, dict)) and not value)


def _parse_time(value: Any) -> Optional[datetime]:
    if _blank(value):
        return None
    text = str(value).strip().replace("Z", "+00:00")
    for candidate in (text, text.replace(" ", "T", 1)):
        try:
            parsed = datetime.fromisoformat(candidate)
            return parsed if parsed.tzinfo else parsed.replace(tzinfo=timezone.utc)
        except ValueError:
            continue
    for fmt in ("%m/%d/%Y %I:%M:%S %p", "%m/%d/%Y %H:%M:%S", "%m/%d/%Y"):
        try:
            return datetime.strptime(str(value).strip(), fmt).replace(tzinfo=timezone.utc)
        except ValueError:
            continue
    return None


def _short_time(value: Any) -> str:
    parsed = _parse_time(value)
    return parsed.strftime("%Y-%m-%d %H:%M") if parsed else str(value)


def _count(items: Any, key: str = "ResultCount") -> int:
    total = 0
    for item in items or []:
        if isinstance(item, dict):
            try:
                total += int(_ci(item, key) or 0)
            except (TypeError, ValueError):
                continue
    return total


@dataclass
class Section:
    data: Any = None
    error: Optional[str] = None

    @property
    def ok(self) -> bool:
        return self.error is None


@dataclass
class Binder360:
    binder_id: int
    details: Section = field(default_factory=Section)
    status: Section = field(default_factory=Section)
    states: Section = field(default_factory=Section)
    audit: Section = field(default_factory=Section)
    pending: Section = field(default_factory=Section)
    history: List[Dict[str, Any]] = field(default_factory=list)

    @property
    def found(self) -> bool:
        """False when SurePrep answered GetBinderDetails with its empty object (unknown ID / another domain)."""
        if not self.details.ok or not isinstance(self.details.data, dict):
            return True  # unknown - other sections decide
        return bool(_ci(self.details.data, "BinderID"))


def _why(result) -> str:
    if result.http_status in (401, 403):
        return f"not permitted for this API application (HTTP {result.http_status})"
    if result.http_status == 404:
        return "this SurePrep environment does not offer it (HTTP 404)"
    return result.message


async def gather(client, binder_id: int, history: Optional[List[Dict[str, Any]]] = None) -> Binder360:
    """Read every section for one binder. Calls are made one after another (a handful per binder)."""
    view = Binder360(int(binder_id), history=list(history or []))

    result = await client.get_binder_details(binder_id)
    view.details = Section(result.data) if result.success else Section(error=_why(result))
    if result.success and isinstance(result.data, list):  # tolerate a one-item list
        view.details.data = result.data[0] if result.data and isinstance(result.data[0], dict) else {}

    result = await client.get_status(binder_id)
    view.status = Section(result.data) if result.success else Section(error=_why(result))

    result = await client.get_status_with_states(binder_id)
    view.states = Section(result.data) if result.success else Section(error=_why(result))

    result = await client.get_audit_log(binder_id)
    view.audit = Section(result.data) if result.success else Section(error=_why(result))

    details = view.details.data if view.details.ok and isinstance(view.details.data, dict) else {}
    client_id = _ci(details, "ClientID")
    tax_year = _ci(details, "TaxYear")
    if _blank(client_id) or not tax_year:
        view.pending = Section(error="needs the binder's client ID and tax year from the binder details")
    else:
        result = await client.get_pending_items(int(tax_year), str(client_id))
        view.pending = Section(result.data) if result.success else Section(error=_why(result))
    return view


# ----------------------------------------------------------------------------- rendering
def _detail_lines(d: Dict[str, Any]) -> List[str]:
    def val(*names):
        v = _ci(d, *names)
        return None if _blank(v) else v

    lines = []
    client = " · ".join(str(x) for x in (val("ClientName"), val("ClientID") and f"client ID {val('ClientID')}",
                                          val("UniqueIdentifier") and f"unique ID {val('UniqueIdentifier')}") if x)
    if client:
        lines.append(f"Client: {client}")
    kind = " · ".join(str(x) for x in (val("TaxYear"), val("BinderType") and f"{val('BinderType')} binder",
                                        val("TaxSoftware"), val("Service")) if x)
    if kind:
        lines.append(f"Binder: {kind}")
    owner = val("Owner")
    if owner or val("OwnerEmail"):
        lines.append("Owner: " + " ".join(str(x) for x in (owner, val("OwnerEmail") and f"({val('OwnerEmail')})") if x))
    members = [str(m).strip() for m in (val("AssignedMembersList") or []) if not _blank(m)]
    if members:
        lines.append(f"Assigned members: {', '.join(members)}")
    extras = []
    for label, names in (("office", ("OfficeLocation",)), ("leadsheets", ("Leadsheets",)), ("pages", ("Pages",)),
                         ("custom field", ("CustomField",)), ("7216 consent", ("Is7216ConsentReceived",)),
                         ("expedite", ("Expedite",)), ("source", ("SubmissionSourceType",))):
        v = val(*names)
        if v not in (None, 0, "0"):
            extras.append(f"{label} {v}")
    if extras:
        lines.append("Also: " + " · ".join(extras))
    dates = []
    for label, name in (("submitted", "SubmitedOn"), ("last modified", "ModifiedOn"), ("due", "DueDate"),
                        ("downloaded", "DownloadedOn")):
        v = val(name)
        if v:
            dates.append(f"{label} {_short_time(v)}")
    if dates:
        lines.append("Dates: " + " · ".join(dates))
    code, message = val("ErrorCode"), val("ErrorMessage")
    if code not in (None, "0") or message:
        lines.append(f"⚠️ SurePrep reports: {' '.join(str(x) for x in (code, message) if x)}")
    return lines


def _states_line(data: Any) -> Optional[str]:
    detail = _ci(data, "Binderdetail", "BinderDetail") if isinstance(data, dict) else None
    entry = detail[0] if isinstance(detail, list) and detail and isinstance(detail[0], dict) else None
    states = _ci(entry, "States") if entry else None
    if not states:
        return None
    names = []
    for s in states:
        if not isinstance(s, dict) or _blank(_ci(s, "State")):
            continue
        localities = [str(x) for x in (_ci(s, "Localities") or []) if not _blank(x)]
        names.append(str(_ci(s, "State")) + (f" ({', '.join(localities)})" if localities else ""))
    return ("States: " + ", ".join(names)) if names else None


def _audit_lines(entries: Any) -> List[str]:
    if not isinstance(entries, list) or not entries:
        return ["No audit entries were returned."]
    rows = [e for e in entries if isinstance(e, dict)]
    rows.sort(key=lambda e: _parse_time(_ci(e, "EventTime")) or datetime.min.replace(tzinfo=timezone.utc), reverse=True)
    newest = _parse_time(_ci(rows[0], "EventTime")) if rows else None
    lines = [f"{len(rows)} entr{'y' if len(rows) == 1 else 'ies'}; latest first"
             + (f" (last activity {newest.strftime('%Y-%m-%d')})" if newest else "") + ":"]
    for e in rows[:AUDIT_LINES]:
        what = " - ".join(str(x) for x in (_ci(e, "Event"), _ci(e, "EventDescription")) if not _blank(x)) or "event"
        who = _ci(e, "LoginUserName")
        status = _ci(e, "EventStatus")
        lines.append(f"  • {_short_time(_ci(e, 'EventTime'))} · {what}"
                     + (f" ({status})" if not _blank(status) else "") + (f" · by {who}" if not _blank(who) else ""))
    return lines


def pending_counts(data: Any) -> Dict[str, int]:
    if not isinstance(data, dict):
        return {}
    counts = {
        "uncleared notes": _count(_ci(data, "UnclearedNotes")),
        "unreviewed tick marks (TR stamps)": _count(_ci(data, "UnReviewdTRStamps")),
        "unreviewed sticky notes": _count(_ci(data, "UnReviewdStickyNotes")),
    }
    for level in (1, 2, 3, 4):
        counts[f"workpapers not reviewed at level {level}"] = _count(_ci(data, f"UnReviewdWorkPapersbyL{level}"))
    counts["client documents waiting for upload"] = _count(_ci(data, "RequestedDocumentPendingUpload"), "resultCount")
    counts["client documents waiting for review"] = _count(_ci(data, "RequestedDocumentPendingReview"), "resultCount")
    counts["client documents waiting for signature"] = _count(_ci(data, "RequestedDocumentPendingSignature"), "resultCount")
    return counts


def _history_lines(history: List[Dict[str, Any]]) -> List[str]:
    lines = []
    for h in history:
        mode = "added documents" if h.get("mode") == "add" else "created"
        bits = [f"{_short_time(h.get('when'))} · {mode} (run {h.get('run_id')}) · {h.get('status')}"]
        uploaded = h.get("uploaded_count")
        if uploaded is None and isinstance(h.get("uploaded"), list):
            uploaded = len(h["uploaded"])
        if uploaded:
            bits.append(f"{uploaded} document{'s' if uploaded != 1 else ''} uploaded")
        if h.get("additive") is not None:
            bits.append(f"Additive {'on' if int(h['additive']) else 'off'}")
        if h.get("seconds") is not None:
            bits.append(f"{float(h['seconds']):.1f} s")
        lines.append("  • " + " · ".join(bits))
    return lines


def days_since_activity(audit: Any, now: Optional[datetime] = None) -> Optional[int]:
    """Days since the newest audit-log entry. (GetStatus's Date is refreshed by SurePrep - it moved between two reads
    of an unchanged binder on Stage - so it cannot tell how long a binder has been in its status.)"""
    if not isinstance(audit, list):
        return None
    times = [t for t in (_parse_time(_ci(e, "EventTime")) for e in audit if isinstance(e, dict)) if t]
    if not times:
        return None
    return max(0, ((now or datetime.now(timezone.utc)) - max(times)).days)


def next_steps(view: Binder360, now: Optional[datetime] = None) -> List[str]:
    """Suggestions that are one sentence away - only from facts SurePrep returned."""
    steps = []
    status = view.status.data if view.status.ok else None
    name = str((status or {}).get("status") or "").lower()
    counts = pending_counts(view.pending.data) if view.pending.ok else {}
    waiting = counts.get("client documents waiting for upload", 0) + counts.get("client documents waiting for signature", 0)
    if waiting:
        steps.append(f"{waiting} request{'s are' if waiting != 1 else ' is'} open with the client - follow up with them.")
    verified = is_verified_no_status((status or {}).get("status_id"))
    if verified:
        steps.append("SurePrep has finished verification; nobody has set a firm status yet. To start the review: "
                     f"\"open the review wizard for binder {view.binder_id}\".")
    elif "review" in name:
        steps.append(f"It is in review: say \"open the review wizard for binder {view.binder_id}\".")
    days = days_since_activity(view.audit.data, now) if view.audit.ok else None
    if days is not None and days >= STUCK_DAYS and "complete" not in name and not verified:
        steps.append(f"No recorded activity for {days} days (latest audit entry) - check with the owner if it should "
                     "have moved on.")
    if not steps:
        steps.append(f"To add late documents: \"add these documents to binder {view.binder_id}\".")
    return steps


def render(view: Binder360, now: Optional[datetime] = None) -> List[str]:
    lines = [f"🔎 Binder 360 - binder {view.binder_id} (read live from SurePrep; nothing was changed)", ""]
    if not view.found:
        return lines + [f"❌ SurePrep returned no binder {view.binder_id} in this environment + domain. "
                        "Check the ID, or log in to the domain the binder belongs to."]

    lines.append("📄 Details")
    if view.details.ok:
        lines.extend("  " + line for line in (_detail_lines(view.details.data or {}) or ["(no details returned)"]))
    else:
        lines.append(f"  not available - {view.details.error}")

    lines.append("📍 Status")
    if view.status.ok:
        s = view.status.data or {}
        lines.append(f"  {s.get('status') or '?'}" + (f" (status {s['status_id']})" if s.get("status_id") not in (None, "") else "")
                     )
    else:
        lines.append(f"  not available - {view.status.error}")
    if view.states.ok:
        states = _states_line(view.states.data)
        if states:
            lines.append(f"  {states}")

    lines.append("🕑 Audit log")
    if view.audit.ok:
        lines.extend("  " + line if not line.startswith("  ") else line for line in _audit_lines(view.audit.data))
    else:
        lines.append(f"  not available - {view.audit.error}")

    lines.append("📌 Pending items (for this client and tax year)")
    if view.pending.ok:
        counts = {k: v for k, v in pending_counts(view.pending.data).items() if v}
        lines.extend([f"  • {v} {k}" for k, v in counts.items()] or ["  Nothing pending."])
    else:
        lines.append(f"  not available - {view.pending.error}")

    lines.append("🧾 Created with this tool")
    lines.extend(_history_lines(view.history) or ["  Not in this tool's run history (made in FileRoom or on another PC)."])

    lines.append("")
    lines.append("➡️ Next step")
    lines.extend(f"  • {s}" for s in next_steps(view, now))
    return lines

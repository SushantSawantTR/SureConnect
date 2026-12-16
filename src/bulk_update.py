"""
v2.15 Bulk updates: change status, owner, office location or project ID of up to MAX_ROWS binders.

Always two steps:
  1. preview (build_plan) - reads every binder (GetBinderDetails + GetStatus), checks each change against SurePrep's own
     rules and shows current -> new. Nothing is changed. The plan gets an ID and is kept for PLAN_MINUTES.
  2. run (run_plan) - only a previewed plan, once, in the same environment + domain; one binder at a time.
Every change is written to a local journal with the old value, so a plan can be turned back (revert_changes), where
SurePrep allows it.

SurePrep rules this follows (from the V7 API and database code):
  * Status (ChangeBinderStatus): only after SurePrep's verification (status 0 or a firm status > 100) and only to one of
    the domain's own statuses; it can never be set back to "no firm status". A successful change also starts the
    domain's print / delivery workflow.
  * Owner (UpdateOwnerMember): the member list sent REPLACES the binder's members, and SurePrep adds the old owner to
    it. So the current members are always sent along (minus the new owner) and the binder is read again afterwards to
    report anyone who was dropped.
  * Office (UpdateOwnerMember LocationID): one of the domain's office locations.
  * Project ID (UpdateProjectID): overwritten; 1-256 characters; client ID, binder type and tax year come from the binder.
"""

from __future__ import annotations

import asyncio
import json
import logging
import re
import time
import uuid
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Awaitable, Callable, Dict, List, Optional, Tuple

logger = logging.getLogger("sureprep_mcp.bulk_update")

MAX_ROWS = 50
PLAN_MINUTES = 30
ACTION_ALIASES = {
    "status": "status", "change status": "status", "binder status": "status",
    "owner": "owner", "change owner": "owner", "owner email": "owner",
    "office": "office", "location": "office", "office location": "office", "change office": "office",
    "project": "project_id", "project id": "project_id", "projectid": "project_id", "project_id": "project_id",
    "ps project": "project_id", "custom field": "project_id", "custom_field": "project_id",
}
ACTION_WORDS = {"status": "status", "owner": "owner", "office": "office location", "project_id": "project ID (custom field)"}
EMAIL = re.compile(r"^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,10}$")


def _ci(record: Any, key: str) -> Any:
    if not isinstance(record, dict):
        return None
    for k, v in record.items():
        if str(k).lower() == key.lower():
            return v
    return None


def _norm(text: Any) -> str:
    return re.sub(r"\s+", " ", str(text or "").strip().lower())


def _status_choices(data: Any) -> List[Tuple[int, str]]:
    rows = data if isinstance(data, list) else []
    out = []
    for r in rows:
        try:
            sid = int(_ci(r, "Id"))
        except (TypeError, ValueError):
            continue
        name = str(_ci(r, "Name") or "").strip()
        if name:
            out.append((sid, name))
    return out


# ------------------------------------------------------------------ input
@dataclass
class Change:
    row: int
    binder_id: int
    action: str
    value: str


def parse_changes(items: List[Dict[str, Any]]) -> Tuple[List[Change], List[str]]:
    changes, errors = [], []
    for n, item in enumerate(items or [], start=1):
        raw_id = _ci(item, "Binder_Id") or _ci(item, "Binder_ID") or _ci(item, "BinderID") or _ci(item, "binder")
        action = ACTION_ALIASES.get(_norm(_ci(item, "action") or _ci(item, "change")))
        value = _ci(item, "value")
        if value is None:
            value = _ci(item, "new_value") or _ci(item, "New Value") or ""
        try:
            binder_id = int(str(raw_id).strip())
        except (TypeError, ValueError):
            errors.append(f"row {n}: '{raw_id}' is not a binder ID")
            continue
        if not action:
            errors.append(f"row {n}: unknown change '{_ci(item, 'action')}' (use status, owner, office or project ID)")
            continue
        changes.append(Change(n, binder_id, action, str(value).strip()))
    return changes, errors


def read_excel(path: Path) -> List[Dict[str, Any]]:
    """Rows of a sheet with the columns Binder_ID, Action, New_Value (header names are matched loosely)."""
    from openpyxl import load_workbook

    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()
    if not rows:
        return []
    keys = {"binderid": "Binder_Id", "binder": "Binder_Id", "action": "action", "change": "action",
            "newvalue": "value", "value": "value", "new": "value"}
    header = [keys.get(re.sub(r"[^a-z]", "", str(h or "").lower())) for h in rows[0]]
    out = []
    for r in rows[1:]:
        if not any(v not in (None, "") for v in r):
            continue
        out.append({h: ("" if v is None else v) for h, v in zip(header, r) if h})
    return out


# ------------------------------------------------------------------ plan
@dataclass
class PlanRow:
    change: Change
    current: str = ""
    new_label: str = ""
    new_id: Optional[int] = None
    problem: Optional[str] = None
    warnings: List[str] = field(default_factory=list)
    context: Dict[str, Any] = field(default_factory=dict)

    @property
    def ok(self) -> bool:
        return self.problem is None


@dataclass
class Plan:
    plan_id: str
    environment: str
    domain: str
    created: float
    rows: List[PlanRow]
    input_errors: List[str] = field(default_factory=list)
    revert_of: Optional[str] = None
    used: bool = False
    login_email: Optional[str] = None

    @property
    def runnable(self) -> List[PlanRow]:
        return [r for r in self.rows if r.ok]


PLANS: Dict[str, Plan] = {}


def store(plan: Plan) -> None:
    now = time.time()
    for key in [k for k, p in PLANS.items() if now - p.created > PLAN_MINUTES * 60]:
        PLANS.pop(key, None)
    PLANS[plan.plan_id] = plan


def take(plan_id: str, environment: str, domain: str) -> Tuple[Optional[Plan], Optional[str]]:
    plan = PLANS.get(str(plan_id or "").strip())
    if plan is None:
        return None, "No such preview (or it is older than 30 minutes / the server was restarted). Make a new preview."
    if time.time() - plan.created > PLAN_MINUTES * 60:
        PLANS.pop(plan.plan_id, None)
        return None, "That preview is older than 30 minutes. Make a new preview so the current values are shown."
    if (plan.environment, (plan.domain or "").upper()) != (environment, (domain or "").upper()):
        return None, "That preview was made for another environment or domain. Make a new preview here."
    if plan.used:
        return None, "That preview was already run. Make a new preview for further changes."
    return plan, None


async def build_plan(client, changes: List[Change], environment: str, domain: str, login_email: Optional[str],
                     input_errors: Optional[List[str]] = None, revert_of: Optional[str] = None,
                     sleep: Callable[[float], Awaitable[None]] = asyncio.sleep, pause: float = 0.25) -> Plan:
    plan = Plan(uuid.uuid4().hex[:8], environment, domain, time.time(), [], list(input_errors or []), revert_of,
                login_email=login_email)
    statuses: Optional[List[Tuple[int, str]]] = None
    status_problem: Optional[str] = None
    offices: Optional[List[Tuple[int, str]]] = None
    binders: Dict[int, Tuple[Dict[str, Any], Dict[str, Any], Optional[str]]] = {}
    seen = set()
    for change in changes[:MAX_ROWS]:
        row = PlanRow(change)
        plan.rows.append(row)
        key = (change.binder_id, change.action)
        if key in seen:
            row.problem = "this binder has the same kind of change twice in the list"
            continue
        seen.add(key)
        if change.binder_id not in binders:
            details = await client.get_binder_details(change.binder_id)
            await sleep(pause)
            status = await client.get_status(change.binder_id)
            await sleep(pause)
            d = details.data if details.success and isinstance(details.data, dict) else {}
            problem = None
            if not details.success:
                problem = f"could not read the binder: {details.message}"
            elif not _ci(d, "BinderID") and not _ci(d, "ClientID"):
                problem = "SurePrep returned no such binder in this environment + domain"
            binders[change.binder_id] = (d, status.data if status.success else {}, problem)
        d, st, problem = binders[change.binder_id]
        if problem:
            row.problem = problem
            continue
        if change.action == "status":
            if statuses is None:
                res = await client.lookup("Lookup/BinderStatusList")
                # The list also holds SurePrep's own statuses 0-4; ChangeBinderStatus accepts only the firm's (> 100).
                statuses = [s for s in _status_choices(res.data) if s[0] > 100] if res.success else []
                if not res.success:
                    status_problem = f"could not read your domain's status list from SurePrep: {res.message}"
                elif not statuses:
                    status_problem = ("your domain has no statuses of its own in SurePrep, so there is nothing to change "
                                      "the status to")
            if status_problem:
                row.current = str(st.get("status") or "?")
                row.problem = status_problem
                continue
            _plan_status(row, d, st, statuses)
        elif change.action == "owner":
            _plan_owner(row, d, login_email)
        elif change.action == "office":
            if offices is None:
                res = await client.lookup("Lookup/OfficeLocations")
                offices = _status_choices(res.data) if res.success else []
            _plan_office(row, d, offices, login_email)
        else:
            _plan_project(row, d)
    if len(changes) > MAX_ROWS:
        plan.input_errors.append(f"only the first {MAX_ROWS} changes are taken per run ({len(changes)} were given)")
    store(plan)
    return plan


def _match(choices: List[Tuple[int, str]], value: str) -> Optional[Tuple[int, str]]:
    wanted = _norm(value)
    for sid, name in choices:
        if _norm(name) == wanted or str(sid) == wanted:
            return sid, name
    return None


def _plan_status(row: PlanRow, d: Dict[str, Any], st: Dict[str, Any], statuses: List[Tuple[int, str]]) -> None:
    current_name = str(st.get("status") or _ci(d, "Status") or "?")
    current_id = st.get("status_id")
    row.current = current_name
    row.context["old_status_id"] = current_id
    try:
        cid = int(current_id)
    except (TypeError, ValueError):
        cid = None
    if cid is None or not (cid == 0 or cid > 100):
        row.problem = (f"it is '{current_name}' - SurePrep allows a status change only after its verification "
                       "(verified, or one of your firm's statuses)")
        return
    found = _match(statuses, row.change.value)
    if not found:
        names = ", ".join(n for _, n in statuses[:12]) + (" ..." if len(statuses) > 12 else "")
        row.problem = f"'{row.change.value}' is not one of this domain's statuses ({names})"
        return
    row.new_id, row.new_label = found
    if cid == row.new_id:
        row.problem = f"it is already '{row.new_label}'"
        return
    row.warnings.append("SurePrep may start your domain's print / delivery workflow for this status")
    if cid == 0:
        row.warnings.append("it cannot be set back to 'no firm status' afterwards")


def _members(d: Dict[str, Any]) -> List[str]:
    raw = _ci(d, "AssignedMembersList") or []
    if isinstance(raw, str):
        raw = raw.split(",")
    return [str(m).strip() for m in raw if str(m or "").strip()]


def _plan_owner(row: PlanRow, d: Dict[str, Any], login_email: Optional[str]) -> None:
    current = str(_ci(d, "OwnerEmail") or "").strip()
    row.current = current or str(_ci(d, "Owner") or "(no owner)")
    row.context["old_owner"] = current
    new = row.change.value
    if not login_email:
        row.problem = "your own SurePrep login email is needed to make this change"
        return
    if not EMAIL.match(new):
        row.problem = f"'{new}' is not an email address"
        return
    if current and current.lower() == new.lower():
        row.problem = "this person is already the owner"
        return
    row.new_label = new
    members = _members(d)
    keep = [m for m in members if m.lower() != new.lower()]
    row.context["members_before"] = members
    row.context["keep"] = keep
    if current:
        row.warnings.append(f"the old owner {current} stays on the binder as a member (SurePrep does this)")
    if keep:
        row.warnings.append(f"the {len(keep)} current member(s) are kept")
    if len(keep) < len(members):
        row.warnings.append("the new owner is removed from the member list (an owner cannot also be a member)")


def _plan_office(row: PlanRow, d: Dict[str, Any], offices: List[Tuple[int, str]], login_email: Optional[str]) -> None:
    row.current = str(_ci(d, "OfficeLocation") or "(none)")
    row.context["old_office"] = row.current if _ci(d, "OfficeLocation") else ""
    if not login_email:
        row.problem = "your own SurePrep login email is needed to make this change"
        return
    if not offices:
        row.problem = "could not read your domain's office locations from SurePrep"
        return
    found = _match(offices, row.change.value)
    if not found:
        row.problem = f"'{row.change.value}' is not one of this domain's office locations"
        return
    row.new_id, row.new_label = found
    if _norm(row.current) == _norm(row.new_label):
        row.problem = f"it is already in '{row.new_label}'"


def _plan_project(row: PlanRow, d: Dict[str, Any]) -> None:
    current = str(_ci(d, "CustomField") or _ci(d, "EngagementCode") or "").strip()
    row.current = current or "(empty)"
    row.context["old_project"] = current
    new = row.change.value
    if not new or len(new) > 256 or re.search(r"[\x00-\x1f]", new):
        row.problem = "the project ID must be 1-256 characters (no line breaks)"
        return
    if new == current:
        row.problem = "it already has this project ID"
        return
    client_id, binder_type, tax_year = _ci(d, "ClientID"), _ci(d, "BinderType"), _ci(d, "TaxYear")
    if not client_id or not binder_type or not tax_year:
        row.problem = "SurePrep did not return the binder's client ID, binder type and tax year, which this change needs"
        return
    row.new_label = new
    row.context.update(client_id=str(client_id), binder_type=str(binder_type), tax_year=int(tax_year))
    if current:
        row.warnings.append("the current project ID is overwritten")


def render_plan(plan: Plan, banner_prod: bool = False) -> List[str]:
    ok, bad = plan.runnable, [r for r in plan.rows if not r.ok]
    title = "↩️ Undo preview" if plan.revert_of else "📝 Bulk update preview"
    lines = [f"{title} {plan.plan_id} - {len(ok)} change(s) ready, {len(bad)} will be skipped (nothing was changed yet)", ""]
    for r in plan.rows:
        c = r.change
        head = f"{'✅' if r.ok else '⛔'} {c.binder_id} · {ACTION_WORDS[c.action]}: {r.current or '?'} → {r.new_label or c.value or '?'}"
        lines.append(head)
        if r.problem:
            lines.append(f"    skipped: {r.problem}")
        lines += [f"    ⚠️ {w}" for w in r.warnings]
    lines += [f"⛔ {e}" for e in plan.input_errors]
    lines.append("")
    if ok:
        lines.append(f"Nothing happens until the user confirms. To run exactly these {len(ok)} change(s): bulk_update_binders "
                     f"with run_plan_id={plan.plan_id}" + (" and confirm_production=true." if banner_prod else ".")
                     + f" The preview is valid for {PLAN_MINUTES} minutes.")
    else:
        lines.append("Nothing can be run from this list.")
    return lines


# ------------------------------------------------------------------ run
@dataclass
class RowResult:
    row: PlanRow
    ok: bool
    message: str = ""
    unknown: bool = False
    notes: List[str] = field(default_factory=list)


async def run_plan(client, plan: Plan, login_email: Optional[str], journal: Path,
                   sleep: Callable[[float], Awaitable[None]] = asyncio.sleep, pause: float = 0.25) -> List[RowResult]:
    plan.used = True
    results: List[RowResult] = []
    for r in plan.runnable:
        c = r.change
        if c.action == "status":
            res = await client.change_binder_status(c.binder_id, r.new_id)
        elif c.action == "owner":
            res = await client.update_owner_member(c.binder_id, login_email, owner_email=r.new_label,
                                                   assign_members=r.context.get("keep", []))
        elif c.action == "office":
            res = await client.update_owner_member(c.binder_id, login_email, location_id=r.new_id)
        else:
            res = await client.update_project_id(c.binder_id, r.new_label, r.context["client_id"], r.context["binder_type"],
                                                 r.context["tax_year"])
        await sleep(pause)
        result = RowResult(r, res.success, "done" if res.success else res.message, bool(res.outcome_unknown))
        if c.action == "owner" and (res.success or res.data):
            await _check_members(client, r, result)
        results.append(result)
        _journal(journal, plan, r, result)
    return results


async def _check_members(client, r: PlanRow, result: RowResult) -> None:
    after = await client.get_binder_details(r.change.binder_id)
    if not after.success or not isinstance(after.data, dict):
        result.notes.append("could not re-read the members afterwards - check the binder")
        return
    now = {m.lower() for m in _members(after.data)}
    expected = {m.lower() for m in r.context.get("keep", [])}
    dropped = sorted(m for m in expected if m not in now)
    if dropped:
        result.notes.append("⚠️ SurePrep removed these members: " + ", ".join(dropped) + " - add them back in FileRoom")
    owner = str(_ci(after.data, "OwnerEmail") or "").strip()
    if result.ok and owner and owner.lower() != str(r.new_label).lower():
        result.notes.append(f"⚠️ SurePrep still shows {owner} as the owner")


def _journal(path: Path, plan: Plan, r: PlanRow, result: RowResult) -> None:
    entry = {"time": datetime.now().isoformat(timespec="seconds"), "plan_id": plan.plan_id, "revert_of": plan.revert_of,
             "environment": plan.environment, "domain": plan.domain, "binder_id": r.change.binder_id,
             "action": r.change.action, "old": r.current, "new": r.new_label, "context": {
                 k: v for k, v in r.context.items() if k in ("old_status_id", "old_owner", "old_office", "old_project")},
             "ok": result.ok, "unknown": result.unknown, "message": result.message}
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        with path.open("a", encoding="utf-8") as fh:
            fh.write(json.dumps(entry) + "\n")
    except OSError as exc:
        logger.warning("Could not write the bulk update journal: %s", type(exc).__name__)


def render_results(plan: Plan, results: List[RowResult]) -> List[str]:
    done = [x for x in results if x.ok]
    failed = [x for x in results if not x.ok]
    lines = [f"🛠️ Bulk update {plan.plan_id}: {len(done)} done, {len(failed)} failed", ""]
    for x in results:
        c = x.row.change
        icon = "✅" if x.ok else ("❓" if x.unknown else "❌")
        lines.append(f"{icon} {c.binder_id} · {ACTION_WORDS[c.action]}: {x.row.current} → {x.row.new_label}"
                     + ("" if x.ok else f" - {x.message}"))
        if x.unknown:
            lines.append("    the answer did not arrive - check this binder before trying again")
        lines += [f"    {n}" for n in x.notes]
    if done:
        lines += ["", f"The old values are saved on this PC. To change them back: \"undo bulk update {plan.plan_id}\" "
                      "(where SurePrep allows it)."]
    return lines


# ------------------------------------------------------------------ revert
def revert_changes(journal: Path, plan_id: str, environment: str, domain: str) -> Tuple[List[Change], List[str]]:
    """Changes that put back the old values of the successful rows of a run (newest first)."""
    entries = []
    try:
        for line in journal.read_text(encoding="utf-8").splitlines():
            try:
                e = json.loads(line)
            except ValueError:
                continue
            if e.get("plan_id") == plan_id and e.get("ok"):
                entries.append(e)
    except OSError:
        return [], [f"no saved changes found for {plan_id}"]
    if not entries:
        return [], [f"no successful changes saved for {plan_id}"]
    if (entries[0]["environment"], str(entries[0]["domain"] or "").upper()) != (environment, (domain or "").upper()):
        return [], [f"{plan_id} was run on {entries[0]['environment'].upper()} / {entries[0]['domain'] or '-'} - log in there to undo it"]
    changes, notes = [], []
    for n, e in enumerate(entries, start=1):
        ctx, bid, action = e.get("context") or {}, int(e["binder_id"]), e["action"]
        if action == "status":
            try:
                old_id = int(ctx.get("old_status_id"))
            except (TypeError, ValueError):
                old_id = None
            if old_id is None or old_id <= 100:
                notes.append(f"{bid}: the status cannot be set back to '{e.get('old')}' (SurePrep only sets the firm's own statuses)")
                continue
            changes.append(Change(n, bid, "status", str(old_id)))
        elif action == "owner":
            if not ctx.get("old_owner"):
                notes.append(f"{bid}: there was no owner before - nothing to put back")
                continue
            changes.append(Change(n, bid, "owner", ctx["old_owner"]))
        elif action == "office":
            if not ctx.get("old_office"):
                notes.append(f"{bid}: there was no office location before - SurePrep cannot clear it")
                continue
            changes.append(Change(n, bid, "office", ctx["old_office"]))
        elif action == "project_id":
            if not ctx.get("old_project"):
                notes.append(f"{bid}: the project ID was empty before - SurePrep cannot clear it")
                continue
            changes.append(Change(n, bid, "project_id", ctx["old_project"]))
    return changes, notes

"""
v2.16 Season roll-forward: a pre-filled Bulk Binder Creation Excel for the next tax year.

Sources (both read-only):
  * SurePrep - every binder of the logged-in domain for the source tax year (BinderInfo/GetBinderDetails with ClientID
    "0", 500 per page), so binders made in FileRoom are included too;
  * this tool's archived Excel files of earlier runs in the same environment + domain (already on this PC), which
    carry what SurePrep does not return - above all the client email that CreateBinder requires.

For each client + binder type of the source year it fills: locator, unique ID, client email (archive), names and
other details (archive), service type and office (by name, so the drop-downs show them) and the NEW year's template
(same template name as last year's, or the only one for that binder type + tax software). Clients that already have
a binder of that type in the target year are skipped. SSNs, the client password and trust EIN are NOT copied unless
asked for. Nothing is created: the file goes through the usual validate -> dry run -> create steps.
"""

from __future__ import annotations

import asyncio
import json
import logging
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Awaitable, Callable, Dict, List, Optional, Tuple

from binder_fields import is_blank, lookup as field_lookup

logger = logging.getLogger("sureprep_mcp.roll_forward")

PAGE_SIZE = 500
MAX_PAGES = 10
MAX_ROWS = 1000  # rows the domain Excel offers drop-downs for
SENSITIVE_KEYS = {"TaxPayer_SSN", "Spouse_SSN", "Locator_Pwd", "TrustEIN"}
YEAR_SPECIFIC_KEYS = {"Binder_Id", "Template_Id", "BinderTypeId", "Tax_Client_Version"}
REQUIRED = ("Unique_Identifier", "Email", "Locator_No", "Service_Type_Id", "Template_Id", "Office_Location_Id")


def _ci(record: Any, key: str) -> Any:
    if not isinstance(record, dict):
        return None
    for k, v in record.items():
        if str(k).lower() == key.lower():
            return v
    return None


def _norm(text: Any) -> str:
    return re.sub(r"\s+", " ", str(text or "").strip().lower())


@dataclass
class RollRow:
    locator: str
    binder_type: str
    source_binder: int
    values: Dict[str, Any] = field(default_factory=dict)  # field key -> value written to Sheet1
    notes: List[str] = field(default_factory=list)
    from_archive: bool = False

    def missing(self) -> List[str]:
        return [k for k in REQUIRED if is_blank(self.values.get(k))]


@dataclass
class RollPlan:
    source_year: int
    target_year: int
    rows: List[RollRow] = field(default_factory=list)
    skipped_existing: List[str] = field(default_factory=list)
    skipped_filter: int = 0
    duplicates: int = 0
    truncated: int = 0
    problems: List[str] = field(default_factory=list)
    source_count: int = 0


# ------------------------------------------------------------------ SurePrep
async def list_year(client, tax_year: int, sleep: Callable[[float], Awaitable[None]] = asyncio.sleep,
                    pause: float = 0.25) -> Tuple[List[Dict[str, Any]], Optional[str]]:
    rows: List[Dict[str, Any]] = []
    for page in range(1, MAX_PAGES + 1):
        result = await client.list_binders(tax_year, page, PAGE_SIZE)
        await sleep(pause)
        if not result.success:
            if page == 1:
                return [], result.message
            break
        batch = [r for r in (result.data if isinstance(result.data, list) else []) if isinstance(r, dict)]
        batch = [r for r in batch if str(_ci(r, "ErrorCode") or "").strip() in ("", "0")]
        rows += batch
        if len(batch) < PAGE_SIZE:
            break
    return rows, None


# ------------------------------------------------------------------ archive
def archived_rows(processor, environment: str, domain: str) -> Dict[str, Dict[str, Any]]:
    """Locator -> field values of the newest archived Excel row for it (this environment + domain only)."""
    found: Dict[str, Dict[str, Any]] = {}
    history = getattr(processor, "history_file", None)
    if not history or not Path(history).exists():
        return found
    from excel_io import read_rows

    for line in reversed(Path(history).read_text(encoding="utf-8").splitlines()):
        try:
            record = json.loads(line)
        except ValueError:
            continue
        if record.get("dry_run") or not record.get("archive_dir"):
            continue
        env = (record.get("env") or str(record.get("environment", "")).split(" ")[0]).lower()
        if env != environment.lower() or str(record.get("domain") or "").upper() != (domain or "").upper():
            continue
        folder = Path(record["archive_dir"])
        if not folder.is_dir():
            continue
        for excel in sorted(folder.glob("*.xls*")):
            lower = excel.name.lower()
            if lower.startswith(("~$", "retry - ")) or " - results " in lower or lower == "results.xlsx":
                continue  # the server's own results / retry files, or an Excel lock file
            try:
                _, rows = read_rows(excel)
            except Exception:
                continue
            for _, raw in rows:
                values = {}
                for column, value in raw.items():
                    spec = field_lookup(column)
                    if spec is not None and not is_blank(value):
                        values[spec.key] = value
                locator = str(values.get("Locator_No") or "").strip()
                if locator and locator.upper() not in found:
                    found[locator.upper()] = values
    return found


# ------------------------------------------------------------------ build
def _choice(choices, wanted: Any):
    w = _norm(wanted)
    if not w:
        return None
    for c in choices:
        if _norm(c.label) == w or _norm(c.label).startswith(w + " [") or str(c.id) == w:
            return c
    return None


def _template_name_of(templates, value: Any) -> Optional[str]:
    """Last year's template (an ID or a drop-down label) -> its plain name."""
    if is_blank(value):
        return None
    for t in templates:
        if str(t.id) == str(value).strip() or _norm(t.label) == _norm(value):
            return str(t.detail.get("Name") or "").strip() or None
    return None


def pick_template(templates, target_year: int, binder_type: str, tax_software: str, last_name: Optional[str]):
    """(template choice or None, note)."""
    pool = [t for t in templates if str(t.detail.get("TaxYear")) == str(target_year)
            and _norm(t.detail.get("BinderType")) == _norm(binder_type)
            and (not tax_software or _norm(t.detail.get("TaxSoftware")) == _norm(tax_software))]
    if not pool:
        return None, f"no {target_year} template for {binder_type} / {tax_software or 'this tax software'} yet - pick one later"
    if last_name:
        same = [t for t in pool if _norm(t.detail.get("Name")) == _norm(last_name)]
        if len(same) == 1:
            return same[0], ""
    if len(pool) == 1:
        return pool[0], ""
    return None, f"{len(pool)} possible {target_year} templates - pick one"


async def build(client, processor, lists, environment: str, domain: str, source_year: int, target_year: int,
                binder_type: str = "", owner_email: str = "", office: str = "", include_sensitive: bool = False,
                sleep: Callable[[float], Awaitable[None]] = asyncio.sleep, pause: float = 0.25) -> RollPlan:
    plan = RollPlan(source_year, target_year)
    source, problem = await list_year(client, source_year, sleep, pause)
    if problem:
        plan.problems.append(f"Could not list the {source_year} binders: {problem}")
        return plan
    target, problem = await list_year(client, target_year, sleep, pause)
    if problem:
        plan.problems.append(f"Could not check which clients already have a {target_year} binder ({problem}) - "
                             "the dry run will still refuse duplicates (error 1088)")
    existing = {(_norm(_ci(r, "ClientID")), _norm(_ci(r, "BinderType"))) for r in target}
    archive = archived_rows(processor, environment, domain)
    plan.source_count = len(source)

    newest: Dict[Tuple[str, str], Dict[str, Any]] = {}
    for r in source:
        locator = str(_ci(r, "ClientID") or "").strip()
        if not locator:
            continue
        if str(_ci(r, "Status") or "").lower().startswith("delete"):
            continue
        if binder_type and _norm(_ci(r, "BinderType")) != _norm(binder_type):
            plan.skipped_filter += 1
            continue
        if owner_email and _norm(_ci(r, "OwnerEmail")) != _norm(owner_email):
            plan.skipped_filter += 1
            continue
        if office and _norm(_ci(r, "OfficeLocation")) != _norm(office):
            plan.skipped_filter += 1
            continue
        key = (_norm(locator), _norm(_ci(r, "BinderType")))
        if key in newest:
            plan.duplicates += 1
            if int(_ci(r, "BinderID") or 0) < int(_ci(newest[key], "BinderID") or 0):
                continue
        newest[key] = r

    for key, r in sorted(newest.items()):
        locator = str(_ci(r, "ClientID")).strip()
        btype = str(_ci(r, "BinderType") or "").strip()
        if key in existing:
            plan.skipped_existing.append(f"{locator} ({btype})")
            continue
        if len(plan.rows) >= MAX_ROWS:
            plan.truncated += 1
            continue
        row = RollRow(locator, btype, int(_ci(r, "BinderID") or 0))
        old = archive.get(locator.upper())
        if old:
            row.from_archive = True
            for k, v in old.items():
                if k in YEAR_SPECIFIC_KEYS or (k in SENSITIVE_KEYS and not include_sensitive):
                    continue
                row.values[k] = v
        row.values["Locator_No"] = locator
        uid = str(_ci(r, "UniqueIdentifier") or "").strip()
        if uid:
            row.values["Unique_Identifier"] = uid
        service = _choice(lists.service_types, _ci(r, "Service"))
        if service:
            row.values["Service_Type_Id"] = service.label
        elif not _choice(lists.service_types, row.values.get("Service_Type_Id")):
            row.values.pop("Service_Type_Id", None)
            row.notes.append(f"service type '{_ci(r, 'Service') or '?'}' is not in this domain's list - pick one")
        office_choice = _choice(lists.offices, _ci(r, "OfficeLocation"))
        if office_choice:
            row.values["Office_Location_Id"] = office_choice.label
        elif not _choice(lists.offices, row.values.get("Office_Location_Id")):
            row.values.pop("Office_Location_Id", None)
            row.notes.append(f"office '{_ci(r, 'OfficeLocation') or '?'}' is not in this domain's list - pick one")
        last_name = _template_name_of(lists.templates, old.get("Template_Id")) if old else None
        template, note = pick_template(lists.templates, target_year, btype, str(_ci(r, "TaxSoftware") or ""), last_name)
        if template:
            row.values["Template_Id"] = template.label
        if note:
            row.notes.append(note)
        if is_blank(row.values.get("Email")):
            row.notes.append("client email needed (SurePrep does not return it)")
        plan.rows.append(row)
    return plan


def review_lines(plan: RollPlan) -> List[List[Any]]:
    """Rows of the 'Roll-forward review' sheet (locator, binder type, last year's binder, what to check)."""
    out = [["Locator_No", "Binder type", f"{plan.source_year} binder", "From this tool's archive", "Missing required", "Check"]]
    for r in plan.rows:
        out.append([r.locator, r.binder_type, r.source_binder, "yes" if r.from_archive else "no",
                    ", ".join(r.missing()) or "-", "; ".join(r.notes) or "-"])
    return out


def render(plan: RollPlan, target: Optional[Path]) -> List[str]:
    lines = [f"🔁 Season roll-forward {plan.source_year} → {plan.target_year} (read-only - no binder was created)"]
    lines += [f"❌ {p}" for p in plan.problems if not plan.rows and "Could not list" in p]
    if not plan.rows and any("Could not list" in p for p in plan.problems):
        return lines
    complete = [r for r in plan.rows if not r.missing()]
    lines.append(f"{plan.source_count} binder(s) found for {plan.source_year}; {len(plan.rows)} row(s) in the file "
                 f"({len(complete)} complete, {len(plan.rows) - len(complete)} need something filled in).")
    if plan.skipped_existing:
        shown = ", ".join(plan.skipped_existing[:10]) + (" ..." if len(plan.skipped_existing) > 10 else "")
        lines.append(f"Skipped {len(plan.skipped_existing)} client(s) that already have a {plan.target_year} binder: {shown}")
    if plan.duplicates:
        lines.append(f"{plan.duplicates} older duplicate binder(s) of the same client + type were left out (newest kept).")
    if plan.skipped_filter:
        lines.append(f"{plan.skipped_filter} binder(s) left out by your filter.")
    if plan.truncated:
        lines.append(f"⚠️ {plan.truncated} more client(s) did not fit (max {MAX_ROWS} rows) - narrow it with a filter.")
    lines += [f"⚠️ {p}" for p in plan.problems]
    needs = {}
    for r in plan.rows:
        for n in r.notes:
            kind = n.split(" - ")[0] if "template" in n else n
            needs[kind] = needs.get(kind, 0) + 1
    for kind, count in sorted(needs.items(), key=lambda x: -x[1])[:6]:
        lines.append(f"  • {count} row(s): {kind}")
    if target:
        lines += [f"✅ File: {target}",
                  "Yellow cells still need a value (see the 'Roll-forward review' sheet). Check every row, remove clients "
                  "who are not coming back, then save it as the bulk file in the drop folder and ask for a dry run - "
                  "nothing is created before that."]
    return lines

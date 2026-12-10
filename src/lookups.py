"""
Domain lists from the SurePrep V7 Lookup API, and name -> ID resolution for the bulk Excel file.

  POST /V7/Lookup/ServiceTypes          -> [{Id, Name}]
  POST /V7/Lookup/OfficeLocations       -> [{Id, Name}]
  POST /V7/Lookup/BinderTemplateList    -> [{TaxSoftware, TaxSoftwareId, TaxYear, BinderType, BinderTypeId,
                                             Error, ErrorCode, Id, Name}]

These calls only READ data. They run with the login of the environment + domain currently selected, so the
lists - and the IDs behind them - belong to that domain only.

In the Excel file the user picks NAMES from drop-downs:
  service_Type_ID     "Outsource Offshore"
  office_Location_ID  "Irvine"
  template_ID         "<TaxSoftware>-<TaxYear>-<Name>", e.g. "GoSystem Tax RS-2025-1041 - SurePrep Predefined"
Before anything is sent, every name is matched (case-insensitive) against a FRESH lookup and replaced by its ID.
Numeric IDs are left exactly as they are, so existing files keep working without any lookup call.
"""

from __future__ import annotations

import difflib
import logging
import re
from dataclasses import dataclass, field
from datetime import datetime, timezone
from typing import Any, Dict, List, Optional, Tuple

from binder_fields import is_blank, lookup as field_lookup

logger = logging.getLogger(__name__)

LOOKUP_ENDPOINTS = {
    "service_types": "Lookup/ServiceTypes",
    "offices": "Lookup/OfficeLocations",
    "templates": "Lookup/BinderTemplateList",
}

# V7 field key -> (list attribute, word used in messages, Excel column name)
NAMED_FIELDS = {
    "Service_Type_Id": ("service_types", "service type", "service_Type_ID"),
    "Template_Id": ("templates", "template", "template_ID"),
    "Office_Location_Id": ("offices", "office location", "office_Location_ID"),
}


def _ci(record: Dict[str, Any], *names: str) -> Any:
    lowered = {str(k).lower(): v for k, v in record.items()}
    for name in names:
        if name.lower() in lowered:
            return lowered[name.lower()]
    return None


def _norm(text: Any) -> str:
    return re.sub(r"\s+", " ", str(text)).strip().lower()


def _as_int(value: Any) -> Optional[int]:
    if isinstance(value, bool):
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, float) and value.is_integer():
        return int(value)
    if isinstance(value, str) and value.strip().isdigit():
        return int(value.strip())
    return None


def is_numeric_id(value: Any) -> bool:
    return _as_int(value) is not None


@dataclass(frozen=True)
class Choice:
    label: str  # what the drop-down shows
    id: int
    binder_type_id: Optional[int] = None  # templates only
    detail: Dict[str, Any] = field(default_factory=dict, compare=False, hash=False)


@dataclass
class DomainLists:
    environment: str
    domain: str
    scope: str
    service_types: List[Choice]
    offices: List[Choice]
    templates: List[Choice]
    skipped: int = 0  # entries left out (error code, no id/name)
    fetched_utc: str = field(default_factory=lambda: datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC"))

    def items(self, kind: str) -> List[Choice]:
        return getattr(self, kind)

    def counts(self) -> str:
        return (f"{len(self.service_types)} service types, {len(self.offices)} office locations, "
                f"{len(self.templates)} templates")


# --------------------------------------------------------------------------- parsing
def _records(data: Any) -> List[Dict[str, Any]]:
    if isinstance(data, list):
        return [r for r in data if isinstance(r, dict)]
    if isinstance(data, dict):  # tolerate a wrapper object: the first list inside it
        for value in data.values():
            if isinstance(value, list):
                return [r for r in value if isinstance(r, dict)]
    return []


def _usable(record: Dict[str, Any]) -> bool:
    code = _ci(record, "ErrorCode")
    error = _ci(record, "Error")
    if code not in (None, 0, "0", "") or (error not in (None, "") and str(error).strip()):
        return False
    return _as_int(_ci(record, "Id")) is not None and not is_blank(_ci(record, "Name"))


def _unique_labels(choices: List[Choice]) -> List[Choice]:
    """Two entries with the same label get their ID appended, so a label never points to two IDs."""
    seen: Dict[str, int] = {}
    for c in choices:
        seen[_norm(c.label)] = seen.get(_norm(c.label), 0) + 1
    out = []
    for c in choices:
        if seen[_norm(c.label)] > 1:
            c = Choice(f"{c.label} [{c.id}]", c.id, c.binder_type_id, c.detail)
        out.append(c)
    return out


def parse_simple(data: Any) -> Tuple[List[Choice], int]:
    records = _records(data)
    usable = [r for r in records if _usable(r)]
    choices = [Choice(str(_ci(r, "Name")).strip(), _as_int(_ci(r, "Id"))) for r in usable]
    choices.sort(key=lambda c: _norm(c.label))
    return _unique_labels(choices), len(records) - len(usable)


def template_label(record: Dict[str, Any]) -> str:
    parts = [str(p).strip() for p in (_ci(record, "TaxSoftware"), _ci(record, "TaxYear")) if not is_blank(p)]
    return "-".join(parts + [str(_ci(record, "Name")).strip()])


def parse_templates(data: Any) -> Tuple[List[Choice], int]:
    records = _records(data)
    usable = [r for r in records if _usable(r)]
    choices = []
    for r in usable:
        detail = {"TaxSoftware": _ci(r, "TaxSoftware"), "TaxYear": _ci(r, "TaxYear"), "Name": _ci(r, "Name"),
                  "BinderType": _ci(r, "BinderType")}
        choices.append(Choice(template_label(r), _as_int(_ci(r, "Id")), _as_int(_ci(r, "BinderTypeId")), detail))

    def sort_key(c: Choice):
        year = _as_int(c.detail.get("TaxYear")) or 0
        return (_norm(c.detail.get("TaxSoftware") or ""), -year, _norm(c.detail.get("Name") or ""))

    choices.sort(key=sort_key)
    return _unique_labels(choices), len(records) - len(usable)


async def fetch_domain_lists(client, settings) -> Tuple[Optional[DomainLists], Optional[str]]:
    """Call the three lookups with the current login. Returns (lists, None) or (None, error message)."""
    raw: Dict[str, Any] = {}
    for kind, endpoint in LOOKUP_ENDPOINTS.items():
        result = await client.lookup(endpoint)
        if not result.success:
            return None, f"Could not read {endpoint.split('/')[-1]} from SurePrep: {result.message}"
        raw[kind] = result.data
    services, s1 = parse_simple(raw["service_types"])
    offices, s2 = parse_simple(raw["offices"])
    templates, s3 = parse_templates(raw["templates"])
    lists = DomainLists(settings.environment or "", settings.domain, settings.scope, services, offices, templates,
                        skipped=s1 + s2 + s3)
    logger.info("Domain lists for %s: %s (%d skipped)", settings.scope, lists.counts(), lists.skipped)
    return lists, None


# --------------------------------------------------------------------------- resolution
def named_cells(raw: Dict[str, Any]) -> List[Tuple[str, str]]:
    """(excel column, V7 key) of the service type / template / office cells that hold a NAME (not a number)."""
    found = []
    for column, value in raw.items():
        spec = field_lookup(column)
        if spec is None or spec.key not in NAMED_FIELDS or is_blank(value) or is_numeric_id(value):
            continue
        found.append((column, spec.key))
    return found


def rows_need_lookup(rows: List[Tuple[int, Dict[str, Any]]]) -> bool:
    return any(named_cells(raw) for _, raw in rows)


def _match(choices: List[Choice], value: Any) -> Optional[Choice]:
    wanted = _norm(value)
    for c in choices:
        if _norm(c.label) == wanted:
            return c
    # "<label> [id]" typed or pasted for a label that is unique - or the bare label of a de-duplicated entry: no guess.
    m = re.match(r"^(.*)\s\[(\d+)\]$", wanted)
    if m:
        for c in choices:
            if c.id == int(m.group(2)) and _norm(c.label).startswith(m.group(1)):
                return c
    return None


def _is_add_row(raw: Dict[str, Any]) -> bool:
    return any((s := field_lookup(c)) is not None and s.key == "Binder_Id" and not is_blank(v) for c, v in raw.items())


@dataclass
class RowResolution:
    row: Dict[str, Any]  # names replaced by IDs; a name that did not match is kept as typed
    notes: List[str] = field(default_factory=list)  # "template 'X' -> 123"
    errors: List[str] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)
    failed: List[Tuple[str, str]] = field(default_factory=list)  # (excel column, V7 key) left unresolved

    def planning_row(self) -> Dict[str, Any]:
        """The row to plan with: unresolved names removed, so they are reported once (here), not again as 'not a number'."""
        drop = {column for column, _ in self.failed}
        return {k: v for k, v in self.row.items() if k not in drop}


def resolve_row(raw: Dict[str, Any], lists: DomainLists, where: str) -> RowResolution:
    """
    Replace names with IDs in a copy of the row.
    BinderTypeId is filled from a template chosen by name when the row leaves it blank.
    In a row that ADDS documents (Binder_Id), these fields are not used - an unknown name is only a warning there.
    """
    res = RowResolution(dict(raw))
    adding = _is_add_row(raw)
    chosen_template: Optional[Choice] = None
    for column, key in named_cells(raw):
        kind, word, _ = NAMED_FIELDS[key]
        choices = lists.items(kind)
        match = _match(choices, raw[column])
        if match is None:
            labels = {_norm(c.label): c.label for c in choices}
            close = difflib.get_close_matches(_norm(raw[column]), list(labels), n=3, cutoff=0.6)
            hint = f" Did you mean: {', '.join(repr(labels[c]) for c in close)}?" if close else ""
            article = "an" if word[0] in "aeiou" else "a"
            message = (f"{column} '{raw[column]}' is not {article} {word} in {where}.{hint} "
                       "Pick it from the drop-down, or ask for a new file for this domain.")
            res.failed.append((column, key))
            (res.warnings if adding else res.errors).append(message + (" (ignored: documents are added to an existing binder)" if adding else ""))
            continue
        res.row[column] = match.id
        res.notes.append(f"{word} '{match.label}' → {match.id}")
        if key == "Template_Id":
            chosen_template = match
    if chosen_template is not None and chosen_template.binder_type_id is not None and not adding:
        bt_column = next((c for c in raw if (s := field_lookup(c)) is not None and s.key == "BinderTypeId"), None)
        if bt_column is None or is_blank(raw.get(bt_column)):
            res.row[bt_column or "BinderTypeId"] = chosen_template.binder_type_id
            res.notes.append(f"BinderTypeId {chosen_template.binder_type_id} (from the template)")
    return res

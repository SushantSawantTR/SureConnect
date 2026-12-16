"""
v2.16 Smart document intake - option A: everything stays on this PC.

The documents in the drop folder that no Excel row will pick up (no "<Locator_No>_" prefix) are matched to the rows of
the bulk Excel by reading the PDF's own text ON THIS PC (pypdf) and looking for that row's values:
  * the taxpayer / spouse SSN (full, or the last 4 digits as printed on masked forms), a trust EIN  - strong
  * the locator / client ID                                                                  - strong
  * first + last name together (or last name alone, weaker), also in the file name
A document is suggested for a row only when one row clearly wins; otherwise it is listed as "unsure" (with the two
closest locators) or "no text" (a scan or a picture - there is no OCR here). Nothing is renamed until the user confirms
the exact preview, files are never overwritten, and every rename can be undone.

Privacy: the extracted text never leaves this module - it is not returned, shown, logged or sent anywhere. The preview
contains file names, locators and the KIND of match ("SSN", "name"), never the values.
"""

from __future__ import annotations

import json
import logging
import re
import time
import uuid
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

from binder_fields import is_blank, lookup as field_lookup
from file_handler import find_orphan_documents, sanitize_filename

logger = logging.getLogger("sureprep_mcp.smart_intake")

MAX_PAGES = 30
MAX_CHARS = 300_000
MAX_DOCUMENTS = 200
PLAN_MINUTES = 30
STRONG = 60       # a suggestion needs at least this score ...
MARGIN = 25       # ... and this much more than the next row
DOC_TYPES = [  # (label used in the new name, patterns) - first match wins
    ("K-1", [r"schedule\s*k-?1\b", r"\bk-1\b"]),
    ("W-2", [r"\bw-?2\b.*wage", r"wage and tax statement", r"\bform\s*w-?2\b"]),
    ("1099-INT", [r"1099-?int\b"]), ("1099-DIV", [r"1099-?div\b"]), ("1099-B", [r"1099-?b\b"]),
    ("1099-R", [r"1099-?r\b"]), ("1099-NEC", [r"1099-?nec\b"]), ("1099-MISC", [r"1099-?misc\b"]),
    ("1099-G", [r"1099-?g\b"]), ("1099-K", [r"1099-?k\b"]), ("1098-T", [r"1098-?t\b"]), ("1098", [r"\b1098\b"]),
    ("1095-A", [r"1095-?a\b"]), ("SSA-1099", [r"ssa-?1099"]),
]


def _digits(value: Any) -> str:
    return re.sub(r"\D", "", str(value or ""))


def _words(text: str) -> str:
    return " " + re.sub(r"[^a-z0-9]+", " ", text.lower()) + " "


# ------------------------------------------------------------------ reading
def pdf_text(path: Path) -> Optional[str]:
    """The PDF's own text, read locally; None when it has none (scan/picture) or cannot be read."""
    try:
        from pypdf import PdfReader
    except ImportError:
        raise RuntimeError("the pypdf package is not installed (run: venv\\Scripts\\pip install pypdf)")
    try:
        reader = PdfReader(str(path))
        if reader.is_encrypted:
            try:
                reader.decrypt("")
            except Exception:
                return None
        parts, size = [], 0
        for page in reader.pages[:MAX_PAGES]:
            chunk = page.extract_text() or ""
            parts.append(chunk)
            size += len(chunk)
            if size > MAX_CHARS:
                break
        text = "\n".join(parts)
        return text if len(re.sub(r"\s", "", text)) >= 20 else None
    except Exception as exc:  # damaged or unusual PDF: treated like "no text"
        logger.info("Could not read text of a document: %s", type(exc).__name__)
        return None


def doc_type(text: str) -> Optional[str]:
    lower = text.lower()
    for label, patterns in DOC_TYPES:
        if any(re.search(p, lower) for p in patterns):
            return label
    return None


# ------------------------------------------------------------------ rows
@dataclass
class Client:
    row: int
    locator: str
    first: str = ""
    last: str = ""
    spouse_first: str = ""
    spouse_last: str = ""
    ssns: List[str] = field(default_factory=list)
    eins: List[str] = field(default_factory=list)
    other_ids: List[str] = field(default_factory=list)
    trust: str = ""


def clients_from_rows(rows: List[Tuple[int, Dict[str, Any]]]) -> List[Client]:
    out = []
    for row_no, raw in rows:
        values = {}
        for column, value in raw.items():
            spec = field_lookup(column)
            if spec is not None and not is_blank(value):
                values[spec.key] = str(value).strip()
        locator = values.get("Locator_No", "")
        if not locator:
            continue
        out.append(Client(row_no, locator, values.get("First_Name", ""), values.get("Last_Name", ""),
                          values.get("SpouseFirstName", ""), values.get("SpouseLastName", ""),
                          [d for d in (_digits(values.get("TaxPayer_SSN")), _digits(values.get("Spouse_SSN"))) if len(d) == 9],
                          [d for d in (_digits(values.get("TrustEIN")),) if len(d) == 9],
                          [v for v in (values.get("Client_Id"), values.get("Unique_Identifier")) if v and len(v) >= 4],
                          values.get("TrustName", "")))
    return out


def score(client: Client, text: str, file_name: str) -> Tuple[int, List[str]]:
    signals: List[str] = []
    points = 0
    digits_only = _digits(text)
    words = _words(text)
    for ssn in client.ssns:
        if ssn in digits_only:
            points += 100
            signals.append("full SSN")
            break
    else:
        for ssn in client.ssns:
            if re.search(r"(?:x{3}|\*{3}|\d{3})[-\s]?(?:x{2}|\*{2}|\d{2})[-\s]?" + ssn[-4:] + r"\b", text, re.I):
                points += 45
                signals.append("SSN last 4")
                break
    if any(ein in digits_only for ein in client.eins):
        points += 100
        signals.append("trust EIN")
    ids = [client.locator] + client.other_ids
    if any(f" {i.lower()} " in words or i.lower() in file_name.lower() for i in ids if len(i) >= 4):
        points += 60
        signals.append("locator / client ID")
    pairs = [(f, l) for f, l in ((client.first, client.last), (client.spouse_first, client.spouse_last)) if l]
    if any(f and f" {f.lower()} " in words and f" {l.lower()} " in words for f, l in pairs):
        points += 40
        signals.append("first + last name")
    elif any(f" {l.lower()} " in words for _, l in pairs):
        points += 15
        signals.append("last name")
    if client.trust and _words(client.trust).strip() in words:
        points += 40
        signals.append("trust name")
    fname_words = _words(file_name)
    if client.last and f" {client.last.lower()} " in fname_words and "first + last name" not in signals:
        points += 20
        signals.append("name in file name")
    return points, signals


# ------------------------------------------------------------------ plan
@dataclass
class Suggestion:
    path: Path
    size: int
    mtime: int
    kind: str  # "match" | "unsure" | "no text" | "not a PDF"
    locator: str = ""
    new_name: str = ""
    signals: List[str] = field(default_factory=list)
    doc_type: Optional[str] = None
    candidates: List[str] = field(default_factory=list)


@dataclass
class IntakePlan:
    plan_id: str
    folder: Path
    created: float
    items: List[Suggestion]
    skipped_over_limit: int = 0
    used: bool = False

    @property
    def matches(self) -> List[Suggestion]:
        return [s for s in self.items if s.kind == "match"]


PLANS: Dict[str, IntakePlan] = {}


def new_name(locator: str, original: str, kind: Optional[str]) -> str:
    stem = f"{locator}_{kind} - {original}" if kind else f"{locator}_{original}"
    return sanitize_filename(stem)


def build_plan(folder: Path, rows: List[Tuple[int, Dict[str, Any]]], excel: Optional[Path] = None,
               reader: Callable[[Path], Optional[str]] = pdf_text) -> IntakePlan:
    clients = clients_from_rows(rows)
    all_locators = [str(field_value) for _, raw in rows for column, field_value in raw.items()
                    if (spec := field_lookup(column)) is not None and spec.key == "Locator_No" and not is_blank(field_value)]
    docs = find_orphan_documents(folder, all_locators, exclude=[excel] if excel else [])
    plan = IntakePlan(uuid.uuid4().hex[:8], folder, time.time(), [], max(0, len(docs) - MAX_DOCUMENTS))
    for path in docs[:MAX_DOCUMENTS]:
        st = path.stat()
        item = Suggestion(path, st.st_size, st.st_mtime_ns, "no text")
        plan.items.append(item)
        if path.suffix.lower() != ".pdf":
            item.kind = "not a PDF"
            continue
        text = reader(path)
        if text is None:
            continue
        item.doc_type = doc_type(text)
        ranked = sorted(((score(c, text, path.name), c) for c in clients), key=lambda x: -x[0][0])
        if not ranked or ranked[0][0][0] == 0:
            item.kind = "unsure"
            continue
        (best_points, best_signals), best = ranked[0]
        second = ranked[1][0][0] if len(ranked) > 1 else 0
        if best_points >= STRONG and best_points - second >= MARGIN:
            item.kind, item.locator, item.signals = "match", best.locator, best_signals
            item.new_name = new_name(best.locator, path.name, item.doc_type)
        else:
            item.kind = "unsure"
            item.candidates = [c.locator for (p, _), c in ranked[:2] if p > 0]
    _store(plan)
    return plan


def _store(plan: IntakePlan) -> None:
    now = time.time()
    for key in [k for k, p in PLANS.items() if now - p.created > PLAN_MINUTES * 60]:
        PLANS.pop(key, None)
    PLANS[plan.plan_id] = plan


def render_plan(plan: IntakePlan) -> List[str]:
    matches = plan.matches
    lines = [f"🗂️ Document sorting preview {plan.plan_id} - {len(plan.items)} unsorted document(s) in {plan.folder}",
             f"{len(matches)} can be named for a client; read on this PC only - nothing was renamed or sent anywhere.", ""]
    for s in plan.items:
        if s.kind == "match":
            lines.append(f"✅ {s.path.name} → {s.new_name}   (matched on: {', '.join(s.signals)})")
        elif s.kind == "unsure":
            lines.append(f"❓ {s.path.name} - not sure" + (f" (closest: {', '.join(s.candidates)})" if s.candidates else
                                                           " (no client of the Excel found in it)") + " - rename it by hand")
        elif s.kind == "no text":
            lines.append(f"🖼️ {s.path.name} - no readable text (a scan or picture) - rename it by hand")
        else:
            lines.append(f"📎 {s.path.name} - not a PDF, so not read - rename it by hand")
    if plan.skipped_over_limit:
        lines.append(f"(only the first {MAX_DOCUMENTS} documents were checked; {plan.skipped_over_limit} more are waiting)")
    lines.append("")
    if matches:
        lines.append(f"Nothing is renamed until the user confirms. To rename exactly these {len(matches)}: sort_documents "
                     f"with apply_plan_id={plan.plan_id} (valid {PLAN_MINUTES} minutes; undo possible).")
    if any(s.doc_type == "K-1" for s in matches):
        lines.append("K-1 documents were found: mark those rows isK1Document=1 in the Excel if they should upload as K-1.")
    return lines


# ------------------------------------------------------------------ apply / undo
def take(plan_id: str) -> Tuple[Optional[IntakePlan], Optional[str]]:
    plan = PLANS.get(str(plan_id or "").strip())
    if plan is None or time.time() - plan.created > PLAN_MINUTES * 60:
        PLANS.pop(str(plan_id or "").strip(), None)
        return None, "No such preview (or it is older than 30 minutes / the server restarted). Make a new preview."
    if plan.used:
        return None, "That preview was already applied. Make a new preview."
    return plan, None


def apply(plan: IntakePlan, journal: Path) -> List[str]:
    plan.used = True
    lines, done = [], 0
    for s in plan.matches:
        try:
            st = s.path.stat()
        except OSError:
            lines.append(f"⏭️ {s.path.name}: no longer there - skipped")
            continue
        if (st.st_size, st.st_mtime_ns) != (s.size, s.mtime):
            lines.append(f"⏭️ {s.path.name}: changed since the preview - skipped")
            continue
        target = s.path.with_name(s.new_name)
        if target.exists():
            lines.append(f"⏭️ {s.path.name}: {s.new_name} already exists - skipped (nothing is overwritten)")
            continue
        try:
            s.path.rename(target)
        except OSError as exc:
            lines.append(f"❌ {s.path.name}: could not rename ({type(exc).__name__})")
            continue
        done += 1
        _journal(journal, plan.plan_id, s.path, target)
        lines.append(f"✅ {s.path.name} → {target.name}")
    return [f"🗂️ Renamed {done} of {len(plan.matches)} document(s) in {plan.folder}", ""] + lines + (
        ["", f"Undo: \"undo document sorting {plan.plan_id}\". Next: validate the folder (dry run)."] if done else [])


def _journal(path: Path, plan_id: str, old: Path, new: Path) -> None:
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        with path.open("a", encoding="utf-8") as fh:
            fh.write(json.dumps({"time": datetime.now().isoformat(timespec="seconds"), "plan_id": plan_id,
                                 "old": str(old), "new": str(new)}) + "\n")
    except OSError as exc:
        logger.warning("Could not write the sorting journal: %s", type(exc).__name__)


def undo(journal: Path, plan_id: str) -> List[str]:
    try:
        entries = [json.loads(x) for x in journal.read_text(encoding="utf-8").splitlines() if x.strip()]
    except (OSError, ValueError):
        entries = []
    entries = [e for e in entries if e.get("plan_id") == plan_id]
    if not entries:
        return [f"❌ No renames saved for {plan_id}."]
    lines, done = [], 0
    for e in reversed(entries):
        old, new = Path(e["old"]), Path(e["new"])
        if not new.exists():
            lines.append(f"⏭️ {new.name}: not there any more (uploaded and archived?) - skipped")
            continue
        if old.exists():
            lines.append(f"⏭️ {new.name}: {old.name} exists again - skipped (nothing is overwritten)")
            continue
        try:
            new.rename(old)
            done += 1
            lines.append(f"↩️ {new.name} → {old.name}")
        except OSError as exc:
            lines.append(f"❌ {new.name}: could not rename back ({type(exc).__name__})")
    return [f"↩️ Undid {done} of {len(entries)} rename(s) of {plan_id}", ""] + lines

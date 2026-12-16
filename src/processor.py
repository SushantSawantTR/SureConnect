"""
Binder processing pipeline shared by single, bulk and automated runs.

Per binder:  find documents -> CreateBinder -> upload every document -> SubmitBinder

Safety rules:
  * a binder is only submitted if EVERY document uploaded successfully
  * no binder is created when a row has no documents (unless LinkBinder=1)
  * a document that would match two rows (e.g. ABC_ and ABC_1_) blocks both rows,
    so one client's documents can never go into another client's binder
  * the same Excel content is never processed twice by accident (fingerprint ledger)
  * automated runs CLAIM the Excel (move it into Archive/<run>/) before the first
    API call, so a crash mid-run can never cause the same rows to run again
  * files are never deleted - they are moved to Archive/<run>/Processed|Failed,
    with Results.xlsx and a retry workbook; results/history are always written
  * if SurePrep becomes unreachable mid-run, remaining rows are not attempted
    and go to the retry workbook

Adding documents to an EXISTING binder (row / call with a Binder_Id), per SurePrep:
  CreateBinder is skipped -> UploadBinderDocuments for each new document -> SubmitBinder once.
  The Additive choice cannot change after the first submission, so the original
  IsProcessedByAdditive value is reused (from run history) or must be supplied.
  Retry workbooks carry the Binder_Id, so a failed row continues the SAME binder
  and documents that already reached SurePrep are not uploaded again.
"""

from __future__ import annotations

import asyncio
import hashlib
import json
import logging
import time
from collections import Counter, defaultdict
from dataclasses import asdict, dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

import domain_rules
import excel_io
import lookups
from binder_fields import build_binder, normalize
from config import Settings
from file_lock import locked
from file_handler import (
    ARCHIVE_DIR_NAME,
    find_documents,
    find_orphan_documents,
    move_into,
    sanitize_filename,
)
from sureprep_client import SurePrepV7Client

logger = logging.getLogger(__name__)

FAILED_STATUSES = {"INVALID", "NO_DOCUMENTS", "CREATE_FAILED", "UPLOAD_FAILED", "SUBMIT_FAILED", "NOT_PROCESSED", "UNKNOWN"}


@dataclass
class BinderOutcome:
    row: Optional[int]
    locator_no: Optional[str]
    unique_identifier: Optional[str]
    status: str = "PENDING"
    binder_id: Optional[int] = None
    documents: List[str] = field(default_factory=list)
    uploaded: List[str] = field(default_factory=list)
    error: Optional[str] = None
    warnings: List[str] = field(default_factory=list)
    mode: str = "create"  # "create" = new binder, "add" = documents added to an existing binder
    upload_flags: Dict[str, int] = field(default_factory=dict)  # isOCR / isK1Document used for this row's uploads
    additive: Optional[int] = None  # IsProcessedByAdditive sent (or to be sent) with SubmitBinder
    resolved: List[str] = field(default_factory=list)  # names picked in the Excel and the IDs they became
    seconds: Optional[float] = None  # wall-clock time from the first API call (create/upload) to the last for this binder
    timing: Dict[str, float] = field(default_factory=dict)  # create / uploads / submit, in seconds

    @property
    def uploaded_count(self) -> int:
        return len(self.uploaded)

    def as_dict(self) -> Dict[str, Any]:
        data = asdict(self)
        data["uploaded_count"] = self.uploaded_count
        return data

    def line(self) -> str:
        icon = {"SUBMITTED": "✅", "READY": "✅", "UPLOADED": "✅"}.get(self.status, "❌" if self.status in FAILED_STATUSES else "•")
        where = f"row {self.row} " if self.row else ""
        if self.status == "READY":  # dry run: say exactly what "go" will do
            action = f"ADD to binder {self.binder_id}" if self.mode == "add" else "NEW binder"
            flags = [f"Additive {self.additive if self.additive is not None else 0}"]
            flags.append(f"OCR {'on' if self.upload_flags.get('isOCR') else 'off'}")
            if self.upload_flags.get("isK1Document"):
                flags.append("K-1 on")
            text = f"{icon} {where}{self.locator_no or '?'}: READY - {action} · {' · '.join(flags)}"
            if self.resolved:
                text += "\n      IDs: " + " · ".join(self.resolved)
            if self.documents:
                shown = ", ".join(self.documents[:5]) + (f" +{len(self.documents) - 5} more" if len(self.documents) > 5 else "")
                text += f"\n      documents ({len(self.documents)}): {shown}"
            if self.error:
                text += f" - {self.error}"
            return text
        binder = f" binder {self.binder_id}" if self.binder_id else ""
        if self.mode == "add":
            binder += " (add documents)"
        docs = f" ({self.uploaded_count}/{len(self.documents)} docs)" if self.documents else ""
        took = f" · {format_seconds(self.seconds)}" if self.seconds is not None else ""
        text = f"{icon} {where}{self.locator_no or '?'}: {self.status}{binder}{docs}{took}"
        if self.error:
            text += f" - {self.error}"
        return text


@dataclass
class RunReport:
    run_id: str
    trigger: str
    environment: str
    excel_file: Optional[str]
    started: str
    finished: Optional[str] = None
    outcomes: List[BinderOutcome] = field(default_factory=list)
    orphan_documents: List[str] = field(default_factory=list)
    fatal_error: Optional[str] = None
    notes: List[str] = field(default_factory=list)
    results_file: Optional[str] = None
    archive_dir: Optional[str] = None
    retry_file: Optional[str] = None
    dry_run: bool = False
    consumed: bool = False  # True when the Excel was processed (claimed / API calls made)
    duration_seconds: Optional[float] = None  # whole run, first binder to last

    @property
    def counts(self) -> Dict[str, int]:
        return dict(Counter(o.status for o in self.outcomes))

    @property
    def submitted(self) -> int:
        return sum(1 for o in self.outcomes if o.status == "SUBMITTED")

    @property
    def failed(self) -> int:
        return sum(1 for o in self.outcomes if o.status in FAILED_STATUSES)

    def summary(self, max_lines: int = 50) -> str:
        title = "🔎 Validation (dry run - nothing sent to SurePrep)" if self.dry_run else "📊 Bulk run"
        lines = [title, f"Environment: {self.environment}", f"Run ID: {self.run_id}"]
        if self.duration_seconds is not None and not self.dry_run:
            processed = [o for o in self.outcomes if o.seconds is not None]
            lines.append(f"Total time: {format_seconds(self.duration_seconds)} for {len(processed)} binder"
                         f"{'s' if len(processed) != 1 else ''} (per binder: see 'Time taken' on each line)")
        if self.excel_file:
            lines.append(f"Excel: {self.excel_file}")
        if self.fatal_error:
            lines.append(f"❌ {self.fatal_error}")
        if self.outcomes:
            lines.append("Totals: " + ", ".join(f"{k}={v}" for k, v in sorted(self.counts.items())))
            lines.append("")
            lines.extend(o.line() for o in self.outcomes[:max_lines])
            if len(self.outcomes) > max_lines:
                lines.append(f"… and {len(self.outcomes) - max_lines} more (see results file)")
        warning_counts = Counter(w for o in self.outcomes for w in dict.fromkeys(o.warnings))
        if warning_counts or self.notes:
            lines.append("")
            lines.append("Notes:")
            lines.extend(f"   ⚠️ {n}" for n in self.notes)
            lines.extend(f"   ⚠️ {w} ({n} row{'s' if n != 1 else ''})" for w, n in warning_counts.most_common(10))
        if self.orphan_documents:
            lines.append("")
            lines.append(f"⚠️ {len(self.orphan_documents)} document(s) match no Locator_No in the Excel and were left untouched:")
            lines.extend(f"   - {name}" for name in self.orphan_documents[:20])
        for label, value in (("Results file", self.results_file), ("Archive folder", self.archive_dir), ("Retry workbook", self.retry_file)):
            if value:
                lines.append(f"{label}: {value}")
        return "\n".join(lines)

    def history_record(self) -> Dict[str, Any]:
        """Run-history entry without personal data (no names, emails or SSNs)."""
        return {
            "run_id": self.run_id,
            "trigger": self.trigger,
            "environment": self.environment,
            "excel_file": self.excel_file,
            "started": self.started,
            "finished": self.finished,
            "dry_run": self.dry_run,
            "counts": self.counts,
            "fatal_error": self.fatal_error,
            "notes": self.notes,
            "results_file": self.results_file,
            "archive_dir": self.archive_dir,
            "duration_seconds": self.duration_seconds,
            "binders": [
                {"row": o.row, "locator_no": o.locator_no, "status": o.status, "binder_id": o.binder_id,
                 "mode": o.mode, "additive": o.additive, "uploaded": o.uploaded, "error": o.error,
                 "seconds": o.seconds, "timing": o.timing}
                for o in self.outcomes
            ],
        }


@dataclass
class PlannedBinder:
    row: Optional[int]
    raw: Dict[str, Any]
    engagement: Dict[str, Any]
    submit: Dict[str, int]
    errors: List[str]
    warnings: List[str]
    documents: List[Path]
    binder_id: Optional[int] = None  # set -> add documents to this existing binder
    upload_options: Dict[str, int] = field(default_factory=dict)  # per-row isOCR / isK1Document
    submit_only: bool = False  # add-mode: nothing left to upload, only SubmitBinder (after a failed submit)
    no_submit: bool = False  # add-mode single tool: upload now, submit later
    resolved: List[str] = field(default_factory=list)  # names from the Excel and the IDs they became

    @property
    def is_add(self) -> bool:
        return self.binder_id is not None

    @property
    def locator(self) -> Optional[str]:
        return self.engagement.get("Locator_No") or _raw_get(self.raw, "locator_no")

    @property
    def unique_identifier(self) -> Optional[str]:
        return self.engagement.get("Unique_Identifier") or _raw_get(self.raw, "unique_identifier")

    @property
    def needs_documents(self) -> bool:
        return self.is_add or self.engagement.get("LinkBinder") != 1


def _raw_get(raw: Dict[str, Any], normalized: str) -> Optional[str]:
    for key, value in raw.items():
        if normalize(key) == normalized.replace("_", "") and value is not None:
            return str(int(value)) if isinstance(value, float) and value.is_integer() else str(value)
    return None


@dataclass
class PreparedRows:
    """Excel rows after names (service type / template / office) were replaced by their IDs."""
    rows: List[Any]
    resolution: Dict[int, Any] = field(default_factory=dict)  # excel row -> lookups.RowResolution
    notes: List[str] = field(default_factory=list)
    fatal_error: Optional[str] = None


def file_fingerprint(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


class BinderProcessor:
    def __init__(self, client: SurePrepV7Client, settings: Settings) -> None:
        self.client = client
        self.settings = settings
        self.lock = asyncio.Lock()
        self.history_file = settings.log_dir / "run_history.jsonl"
        self.domain_rules: Optional[domain_rules.DomainRules] = None  # v2.11: what the logged-in domain requires

    async def refresh_domain_rules(self) -> Optional["domain_rules.DomainRules"]:
        """Read (or reuse) the domain's rules. Never raises: a failure only means the checks are skipped."""
        try:
            self.domain_rules = await domain_rules.get_rules(self.client, self.settings)
        except Exception as exc:  # pragma: no cover - defensive, lookups already return ApiResult
            logger.warning("Domain checks skipped: %s", type(exc).__name__)
            self.domain_rules = None
        return self.domain_rules

    @staticmethod
    def _has_new_binders(rows) -> bool:
        """Domain checks only apply to rows that create a binder; a file that only adds documents needs no lookup."""
        return any(not lookups._is_add_row(raw) for _, raw in rows)

    def _domain_rules_note(self) -> Optional[str]:
        rules = self.domain_rules
        if rules and rules.scope == self.settings.scope and rules.answered:
            return rules.summary()
        return None  # SurePrep answered nothing (e.g. an older API release): stay quiet, nothing was checked

    @property
    def ledger_file(self) -> Path:
        """One processed-files ledger per environment: a Stage run never blocks the same file on Prod."""
        return self.settings.log_dir / f"processed_files_{self.settings.scope}.json"

    def _new_run_id(self) -> str:
        return f"{self.settings.scope.upper()}-{_run_id()}"

    # ------------------------------------------------------- names -> IDs
    def _file_scope_error(self, excel_path: Path) -> Optional[str]:
        """A domain workbook may only be used in the environment + domain it was made for."""
        info = excel_io.read_file_info(excel_path)
        made_for = info.get("scope")
        if not made_for or made_for == self.settings.scope:
            return None
        current = self.settings.label.split(" (")[0]
        return (f"This Excel file was made for {info.get('label', made_for)}, but you are logged in to {current}. "
                "The same name can have a different ID in another domain, so the file was not used. "
                f"Log off and choose {info.get('label', made_for)}, or ask for a new file for {current}.")

    async def prepare_rows(self, excel_path: Path, rows: List[excel_io.Row]) -> PreparedRows:
        """Replace names with IDs using a fresh lookup. Files with numeric IDs only are returned untouched (no API call)."""
        if not lookups.rows_need_lookup(rows):
            return PreparedRows(rows)
        lists, error = await lookups.fetch_domain_lists(self.client, self.settings)
        if error:
            return PreparedRows(rows, fatal_error=(f"The file picks service types / templates / offices by name, but the "
                                                   f"lists could not be read from SurePrep. {error}"))
        where = self.settings.label.split(" (")[0]
        prepared = PreparedRows([], notes=[f"Names matched against the current {where} lists ({lists.counts()})."])
        for row_no, raw in rows:
            if lookups.named_cells(raw):
                res = lookups.resolve_row(raw, lists, where)
                prepared.resolution[row_no] = res
                prepared.rows.append((row_no, res.row))
            else:
                prepared.rows.append((row_no, raw))
        return prepared

    async def validate(self, excel_path: Path, folder: Path, run_options: Optional[Dict[str, int]] = None) -> RunReport:
        """Dry run that also understands names picked from the drop-downs (reads the lists from SurePrep if needed)."""
        try:
            _, rows = excel_io.read_rows(excel_path)
        except Exception:
            return self.validate_file(excel_path, folder, run_options)  # reports the read error
        if self._file_scope_error(excel_path):
            return self.validate_file(excel_path, folder, run_options)
        if self._has_new_binders(rows):
            await self.refresh_domain_rules()
        if not lookups.rows_need_lookup(rows):
            report = self.validate_file(excel_path, folder, run_options)
        else:
            prepared = await self.prepare_rows(excel_path, rows)
            report = self.validate_file(excel_path, folder, run_options, prepared=prepared)
        note = self._domain_rules_note()
        if note and not report.fatal_error:
            report.notes.insert(0, note)
        return report

    # --------------------------------------------------------------- planning
    def plan(self, raw: Dict[str, Any], folder: Path, row: Optional[int] = None) -> PlannedBinder:
        engagement, submit, errors, warnings = build_binder(raw)
        binder_id = submit.pop("Binder_Id", None)
        upload_options = {k: submit.pop(k) for k in ("isOCR", "isK1Document") if k in submit}
        docs = find_documents(folder, engagement["Locator_No"]) if engagement.get("Locator_No") else []
        planned = PlannedBinder(row, raw, engagement, submit, errors, warnings, docs, binder_id=binder_id,
                                upload_options=upload_options)
        empty = [d.name for d in docs if d.stat().st_size == 0]
        if empty:
            planned.errors.append(f"Empty document(s): {', '.join(empty)}")
        if planned.is_add and not errors:
            self._plan_add(planned)
        if not planned.is_add:
            self._apply_7216_consent(planned)
            self._check_required_fields(planned)
            rules = self.domain_rules
            if rules and rules.scope == self.settings.scope:  # never apply one domain's rules to another
                rules.check(planned.engagement, planned.submit, self.settings.additive_default,
                            planned.errors, planned.warnings)
        if not planned.errors and not docs and planned.needs_documents and not planned.submit_only:
            what = "to add to binder %s" % binder_id if planned.is_add else ""
            planned.errors.append(f"No documents named '{planned.locator}_*' {what} found in {folder}".replace("  ", " "))
        return planned

    def _check_required_fields(self, planned: PlannedBinder) -> None:
        """Fields this environment/domain requires (SUREPREP_REQUIRED_FIELDS...), checked before anything is sent."""
        from binder_fields import lookup

        for name in self.settings.required_fields():
            spec = lookup(name)
            key = spec.key if spec else name
            if key not in planned.engagement:
                planned.errors.append(f"{key} is required for {self.settings.label.split(' (')[0]} (SUREPREP_REQUIRED_FIELDS)")

    def _apply_7216_consent(self, planned: PlannedBinder) -> None:
        """SurePrep requires Is7216ConsentReceived on every new binder; it comes from configuration."""
        configured = self.settings.consent_7216_default
        if configured is None:  # SUREPREP_7216_CONSENT=excel - the row must provide it
            if "Is7216ConsentReceived" not in planned.engagement:
                planned.errors.append("is7216ConsentReceived is required (SUREPREP_7216_CONSENT=excel)")
            return
        given = planned.engagement.get("Is7216ConsentReceived")
        if given is not None and int(given) != configured:
            # Never silently attest consent a row explicitly says was not received.
            planned.errors.append(
                f"is7216ConsentReceived={given} in the Excel row conflicts with the configured value {configured} "
                "(SUREPREP_7216_CONSENT). Remove the column/value or change the configuration.")
            return
        planned.engagement["Is7216ConsentReceived"] = configured

    def _plan_add(self, planned: PlannedBinder) -> None:
        """Rules for adding documents to an existing binder."""
        last = self.binder_last_entry(planned.binder_id)
        recorded = last.get("additive") if last else None
        given = planned.submit.get("IsProcessedByAdditive")
        if given is None and recorded is None:
            planned.errors.append(
                f"The Additive setting of binder {planned.binder_id}'s original submission is unknown. "
                "Add IsProcessedByAdditive (0 or 1, the same value used originally) - SurePrep does not allow changing it.")
        elif given is not None and recorded is not None and int(given) != int(recorded):
            planned.errors.append(
                f"IsProcessedByAdditive={given} differs from binder {planned.binder_id}'s original value ({recorded}); "
                "SurePrep does not allow changing it after submission.")
        elif given is None:
            planned.submit["IsProcessedByAdditive"] = int(recorded)
        if not planned.documents and last and last.get("status") == "SUBMIT_FAILED":
            planned.submit_only = True  # every document already uploaded; only the submit is missing
            planned.warnings.append(f"Binder {planned.binder_id}: no new documents - retrying SubmitBinder only")

    def plan_rows(self, rows: List[excel_io.Row], folder: Path,
                  resolution: Optional[Dict[int, Any]] = None) -> List[PlannedBinder]:
        resolution = resolution or {}
        plans = []
        for row, raw in rows:
            res = resolution.get(row)
            if res is None:
                plans.append(self.plan(raw, folder, row))
                continue
            plan = self.plan(res.planning_row(), folder, row)
            failed_keys = {key for _, key in res.failed}
            # An unresolved name is reported once, with its own message - not again as "X is required".
            plan.errors = res.errors + [e for e in plan.errors if not any(e.startswith(f"{k} ") for k in failed_keys)]
            plan.warnings = res.warnings + plan.warnings
            plan.resolved = list(res.notes)
            plans.append(plan)
        # Duplicate identifiers (case-insensitive, like file matching).
        for attr, label in (("locator", "Locator_No"), ("unique_identifier", "Unique_Identifier")):
            seen: Dict[str, int] = {}
            for p in plans:
                value = getattr(p, attr)
                if not value:
                    continue
                key = str(value).lower()
                if key in seen:
                    p.errors.append(f"Duplicate {label} '{value}' (also on row {seen[key]})")
                else:
                    seen[key] = p.row or 0
        # A document claimed by more than one row (e.g. 'ABC_1_W2.pdf' matches ABC and ABC_1).
        claims: Dict[Path, List[PlannedBinder]] = defaultdict(list)
        for p in plans:
            for doc in p.documents:
                claims[doc].append(p)
        for doc, owners in claims.items():
            # Same locator twice is already reported as a duplicate; this is about different locators.
            if len({str(o.locator).lower() for o in owners}) > 1:
                names = ", ".join(str(o.locator) for o in owners)
                for o in owners:
                    o.errors.append(f"'{doc.name}' matches more than one Locator_No ({names}) - rename it")
        return plans

    @staticmethod
    def _invalid_status(plan: PlannedBinder) -> str:
        if len(plan.errors) == 1 and plan.errors[0].startswith("No documents"):
            return "NO_DOCUMENTS"
        return "INVALID"

    # -------------------------------------------------------------- execution
    def effective_upload_flags(self, plan: PlannedBinder, run_options: Optional[Dict[str, int]] = None) -> Dict[str, int]:
        """isOCR / isK1Document for this row: Excel row > run option > .env default."""
        flags = {k: v for k, v in self.settings.upload_defaults.items() if k in ("isOCR", "isK1Document") and v is not None}
        flags.update({k: v for k, v in (run_options or {}).items() if v is not None})
        flags.update(plan.upload_options)
        return {k: int(v) for k, v in flags.items()}

    async def execute(self, plan: PlannedBinder, additive_job_id: Optional[str] = None,
                      on_start: Optional[Callable[[BinderOutcome], None]] = None,
                      run_options: Optional[Dict[str, int]] = None) -> BinderOutcome:
        outcome = BinderOutcome(
            row=plan.row,
            locator_no=plan.locator,
            unique_identifier=plan.unique_identifier,
            documents=[d.name for d in plan.documents],
            warnings=list(plan.warnings),
        )
        if on_start:
            # The caller holds this object from the start, so the binder ID and uploaded documents
            # survive an exception or cancellation part-way through (retry then continues the binder).
            on_start(outcome)
        outcome.mode = "add" if plan.is_add else "create"
        outcome.upload_flags = self.effective_upload_flags(plan, run_options)
        additive = plan.submit.get("IsProcessedByAdditive")
        outcome.additive = int(self.settings.additive_default if additive is None else additive)
        if plan.errors:
            outcome.status = self._invalid_status(plan)
            outcome.error = "; ".join(plan.errors)
            outcome.binder_id = plan.binder_id
            return outcome

        started = time.monotonic()
        try:
            return await self._execute_steps(plan, outcome, additive_job_id)
        finally:
            outcome.seconds = round(time.monotonic() - started, 1)

    async def _execute_steps(self, plan: PlannedBinder, outcome: BinderOutcome, additive_job_id: Optional[str]) -> BinderOutcome:
        if plan.is_add:
            outcome.binder_id = plan.binder_id  # existing binder: CreateBinder is not called
            logger.info("Adding %d document(s) to existing binder %s (%s)", len(plan.documents), plan.binder_id, outcome.locator_no)
            not_submitted = (f"Binder {outcome.binder_id} was NOT submitted. The retry workbook continues this binder "
                             "(documents already uploaded are not sent again).")
        else:
            step = time.monotonic()
            created = await self.client.create_binder(plan.engagement)
            outcome.timing["create"] = round(time.monotonic() - step, 1)
            if not created.success:
                outcome.status = "UNKNOWN" if created.outcome_unknown else "CREATE_FAILED"
                outcome.error = created.message
                return outcome
            outcome.binder_id = created.data
            logger.info("Binder %s created for %s", outcome.binder_id, outcome.locator_no)
            not_submitted = (f"Binder {outcome.binder_id} was created but NOT submitted. The retry workbook continues "
                             "this binder (documents already uploaded are not sent again).")

        step = time.monotonic()
        try:
            for doc in ([] if plan.submit_only else plan.documents):
                upload_name = sanitize_filename(doc.name)
                if upload_name != doc.name:
                    outcome.warnings.append(f"'{doc.name}' uploaded as '{upload_name}'")
                try:
                    uploaded = await self.client.upload_document(outcome.binder_id, doc, upload_name, options=outcome.upload_flags,
                                                                 additive_job_id=additive_job_id)
                except Exception as exc:  # e.g. file locked / OneDrive placeholder could not be read
                    outcome.status = "UPLOAD_FAILED"
                    outcome.error = f"Could not read '{doc.name}': {type(exc).__name__}: {exc}. {not_submitted}"
                    return outcome
                if not uploaded.success:
                    outcome.status = "UNKNOWN" if uploaded.outcome_unknown else "UPLOAD_FAILED"
                    outcome.error = f"Upload of '{doc.name}' failed: {uploaded.message}. {not_submitted}"
                    return outcome
                outcome.uploaded.append(doc.name)
        finally:
            if plan.documents and not plan.submit_only:
                outcome.timing["uploads"] = round(time.monotonic() - step, 1)

        if plan.no_submit:
            outcome.status = "UPLOADED"
            outcome.warnings.append(f"Binder {outcome.binder_id} not submitted yet (submit=false) - submit it when all documents are added.")
            return outcome

        step = time.monotonic()
        submitted = await self.client.submit_binder(
            outcome.binder_id,
            outcome.additive,
            plan.submit.get("IsInHouseProcess"),
            additive_job_id=additive_job_id,
        )
        outcome.timing["submit"] = round(time.monotonic() - step, 1)
        if not submitted.success:
            outcome.status = "UNKNOWN" if submitted.outcome_unknown else "SUBMIT_FAILED"
            outcome.error = submitted.message
            return outcome
        outcome.status = "SUBMITTED"
        return outcome

    async def process_single(self, raw: Dict[str, Any], folder: Path, submit: bool = True,
                             trigger: str = "single", archive_uploaded: bool = False,
                             run_options: Optional[Dict[str, int]] = None) -> BinderOutcome:
        async with self.lock:
            report = RunReport(self._new_run_id(), trigger, self.settings.label, None, _now())
            try:
                if not lookups._is_add_row(raw):
                    await self.refresh_domain_rules()
                plan = self.plan(raw, folder)
                plan.no_submit = plan.is_add and not submit
                outcome = await self.execute(plan, run_options=run_options)
                report.outcomes.append(outcome)
                report.duration_seconds = outcome.seconds
                if archive_uploaded and outcome.uploaded:
                    # Move what reached SurePrep out of the folder so a repeat call cannot upload it twice.
                    target = folder / ARCHIVE_DIR_NAME / report.run_id / "Processed"
                    for doc in plan.documents:
                        if doc.name in outcome.uploaded and doc.exists():
                            try:
                                move_into(doc, target)
                            except Exception as exc:
                                outcome.warnings.append(f"Could not move '{doc.name}' to the archive ({type(exc).__name__}) - "
                                                        "remove it before adding documents again, or it will be uploaded twice.")
                    report.archive_dir = str(target.parent)
                return outcome
            finally:
                report.finished = _now()
                self._append_history(report)

    # ------------------------------------------------------------------- bulk
    def validate_file(self, excel_path: Path, folder: Path, run_options: Optional[Dict[str, int]] = None,
                      prepared: Optional["PreparedRows"] = None) -> RunReport:
        report = RunReport(self._new_run_id(), "validate", self.settings.label, str(excel_path), _now(), dry_run=True)
        try:
            _, rows = excel_io.read_rows(excel_path)
            info_error = self._file_scope_error(excel_path)
            if info_error:
                report.fatal_error = info_error
                return report
        except PermissionError:
            report.fatal_error = "The Excel file is open or locked (close it in Excel / wait for OneDrive) and try again."
            return report
        except Exception as exc:
            report.fatal_error = f"Could not read the Excel file: {exc}"
            return report
        previous = self.already_processed(excel_path)
        if previous:
            report.notes.append(f"This exact file was already processed in run {previous['run_id']} ({previous['at']}).")
        resolution = None
        if prepared is not None:
            if prepared.fatal_error:
                report.fatal_error = prepared.fatal_error
                return report
            rows, resolution = prepared.rows, prepared.resolution
            report.notes.extend(prepared.notes)
        plans = self.plan_rows(rows, folder, resolution)
        for plan in plans:
            additive = plan.submit.get("IsProcessedByAdditive")
            outcome = BinderOutcome(plan.row, plan.locator, plan.unique_identifier,
                                    documents=[d.name for d in plan.documents], warnings=list(plan.warnings),
                                    mode="add" if plan.is_add else "create", binder_id=plan.binder_id,
                                    additive=int(self.settings.additive_default if additive is None else additive),
                                    upload_flags=self.effective_upload_flags(plan, run_options),
                                    resolved=list(plan.resolved))
            if plan.errors:
                outcome.status, outcome.error = self._invalid_status(plan), "; ".join(plan.errors)
            else:
                outcome.status = "READY"
            report.outcomes.append(outcome)
        report.orphan_documents = [p.name for p in find_orphan_documents(folder, [p.locator for p in plans], [excel_path])]
        report.finished = _now()
        return report

    async def run_bulk(self, excel_path: Path, folder: Path, trigger: str, archive: bool,
                       allow_reprocess: bool = False, should_stop: Optional[Callable[[], bool]] = None,
                       run_options: Optional[Dict[str, int]] = None) -> RunReport:
        """should_stop: this run's own stop signal (automation passes its 'disabled' flag), checked between binders."""
        stop = should_stop or (lambda: False)
        async with self.lock:
            if stop():
                report = RunReport(self._new_run_id(), trigger, self.settings.label, str(excel_path), _now())
                report.fatal_error = "Automation was disabled before this run started - nothing was processed."
                report.finished = _now()
                return report
            return await self._run_bulk(excel_path, folder, trigger, archive, allow_reprocess, stop, run_options)

    async def _run_bulk(self, excel_path: Path, folder: Path, trigger: str, archive: bool, allow_reprocess: bool,
                        stop: Callable[[], bool], run_options: Optional[Dict[str, int]] = None) -> RunReport:
        run_id = self._new_run_id()
        report = RunReport(run_id, trigger, self.settings.label, str(excel_path), _now())

        # 1. Read and fingerprint in place. Any failure here leaves every file untouched.
        try:
            fingerprint = file_fingerprint(excel_path)
            headers, rows = excel_io.read_rows(excel_path)
        except PermissionError:
            report.fatal_error = "The Excel file is open or locked (close it in Excel / wait for OneDrive) - nothing was processed."
            report.finished = _now()
            return report
        except Exception as exc:
            report.fatal_error = f"Could not read the Excel file ({type(exc).__name__}: {exc}) - nothing was processed; it was left in place."
            report.finished = _now()
            return report

        previous = self._ledger().get(fingerprint)
        if previous and not allow_reprocess:
            report.fatal_error = (f"This exact Excel file was already processed in run {previous['run_id']} ({previous['at']}). "
                                  "Nothing was sent. Change the file, or (manual tool) pass allow_reprocess=true.")
            report.finished = _now()
            return report

        scope_error = self._file_scope_error(excel_path)
        prepared = await self.prepare_rows(excel_path, rows) if not scope_error else None
        if scope_error or prepared.fatal_error:
            report.fatal_error = (scope_error or prepared.fatal_error) + " Nothing was sent; the file was left in place."
            report.finished = _now()
            return report
        rows = prepared.rows  # names already replaced by IDs (the retry workbook gets the IDs too)
        report.notes.extend(prepared.notes)
        if self._has_new_binders(rows):
            await self.refresh_domain_rules()
            note = self._domain_rules_note()
            if note:
                report.notes.insert(0, note)
        plans = self.plan_rows(rows, folder, prepared.resolution)
        report.orphan_documents = [p.name for p in find_orphan_documents(folder, [p.locator for p in plans], [excel_path])]
        run_dir = folder / ARCHIVE_DIR_NAME / run_id

        # 2. Claim: move the Excel out of the watched spot BEFORE the first API call.
        source_excel = excel_path
        if archive:
            try:
                excel_path = move_into(excel_path, run_dir)
                report.archive_dir = str(run_dir)
                report.excel_file = str(excel_path)
            except Exception as exc:
                report.fatal_error = f"Could not move the Excel into the archive ({type(exc).__name__}: {exc}) - nothing was processed."
                report.finished = _now()
                return report
        self._record_ledger(fingerprint, run_id, source_excel)
        report.consumed = True

        # 3. Process (up to SUREPREP_MAX_CONCURRENCY binders at once). Results and history are always written.
        results: List[Optional[BinderOutcome]] = [None] * len(plans)
        state = {"halted": None}
        semaphore = asyncio.Semaphore(self.settings.max_concurrency)

        async def run_one(index: int, plan: PlannedBinder) -> None:
            async with semaphore:
                if state["halted"] or stop():
                    return  # filled in as NOT_PROCESSED below
                logger.info("Run %s: binder %d/%d (%s)", run_id, index + 1, len(plans), plan.locator)
                try:
                    outcome = await self.execute(plan, on_start=lambda o: results.__setitem__(index, o), run_options=run_options)
                except Exception as exc:  # unexpected - keep what is known (binder ID, uploads) for the retry
                    logger.exception("Run %s: unexpected error on %s", run_id, plan.locator)
                    outcome = results[index]
                    if outcome is not None:
                        outcome.status = "UNKNOWN"
                        outcome.error = (f"Unexpected error ({type(exc).__name__}: {exc}). "
                                         + (f"Check binder {outcome.binder_id} in FileRoom; the retry workbook continues it."
                                            if outcome.binder_id else "Check FileRoom before retrying this row."))
                    return
                if outcome.status in ("CREATE_FAILED", "UNKNOWN") and _is_network_failure(outcome.error) and not state["halted"]:
                    state["halted"] = "Not attempted: SurePrep became unreachable earlier in this run"
                    report.notes.append("SurePrep became unreachable - remaining rows were not attempted.")

        run_started = time.monotonic()
        try:
            logger.info("Run %s: %d row(s) from %s (concurrency %d)", run_id, len(plans), source_excel.name,
                        self.settings.max_concurrency)
            # return_exceptions: one failing binder never cuts the others short.
            await asyncio.gather(*(run_one(i, p) for i, p in enumerate(plans)), return_exceptions=True)
        finally:
            reason = state["halted"] or ("Run stopped before this row" if stop() else "Run interrupted before this row")
            outcomes = []
            for i, p in enumerate(plans):
                o = results[i]
                if o is None:
                    o = BinderOutcome(p.row, p.locator, p.unique_identifier, "NOT_PROCESSED",
                                      documents=[d.name for d in p.documents], error=reason,
                                      mode="add" if p.is_add else "create", binder_id=p.binder_id)
                elif o.status == "PENDING":  # cancelled part-way through this binder
                    o.status = "UNKNOWN"
                    o.error = ("Interrupted while this binder was being processed. "
                               + (f"Check binder {o.binder_id} in FileRoom; the retry workbook continues it."
                                  if o.binder_id else "CreateBinder may have reached SurePrep - check FileRoom before retrying."))
                outcomes.append(o)
            report.outcomes = outcomes
            report.finished = _now()
            report.duration_seconds = round(time.monotonic() - run_started, 1)
            try:
                if archive:
                    self._archive_documents(report, plans, rows, headers, run_dir)
                    results_path = run_dir / "Results.xlsx"
                else:
                    results_path = source_excel.with_name(f"{source_excel.stem} - Results {run_id}.xlsx")
                excel_io.write_results(results_path, [o.as_dict() for o in report.outcomes], self._meta(report))
                report.results_file = str(results_path)
            except Exception as exc:
                report.notes.append(f"Could not write the results file: {exc}")
                logger.exception("Writing results failed")
            self._append_history(report)
        return report

    def _archive_documents(self, report: RunReport, plans: List[PlannedBinder], rows: List[excel_io.Row],
                           headers: List[str], run_dir: Path) -> None:
        processed_dir, failed_dir = run_dir / "Processed", run_dir / "Failed"
        outcome_by_row = {o.row: o for o in report.outcomes}
        failed_rows: List[excel_io.Row] = []
        retry_headers = list(headers)
        for plan, (row_no, record) in zip(plans, rows):
            outcome = outcome_by_row.get(plan.row)
            ok = outcome is not None and outcome.status in ("SUBMITTED", "UPLOADED")
            uploaded = set(outcome.uploaded) if outcome else set()
            if not ok:
                retry_record = dict(record)
                if outcome and outcome.binder_id:
                    # Continue the SAME binder on retry instead of creating a new one.
                    retry_record = self._with_binder(retry_record, retry_headers, outcome.binder_id, outcome.additive)
                failed_rows.append((row_no, retry_record))
            for doc in plan.documents:
                if not doc.exists():
                    continue
                # Documents already in SurePrep go to Processed even if the row failed, so a retry never re-uploads them.
                target = processed_dir if ok or doc.name in uploaded else failed_dir
                try:
                    move_into(doc, target)
                except Exception as exc:  # e.g. open in Acrobat - the run is already safe from re-processing
                    report.notes.append(f"Could not move '{doc.name}' ({type(exc).__name__}); it is still in the folder.")
        if failed_rows and headers:
            try:
                failed_dir.mkdir(parents=True, exist_ok=True)
                retry = failed_dir / f"Retry - {self.settings.excel_file_name}"
                excel_io.write_rows(retry, retry_headers, failed_rows)
                report.retry_file = str(retry)
            except Exception as exc:
                report.notes.append(f"Could not write the retry workbook: {exc}")

    @staticmethod
    def _with_binder(record: Dict[str, Any], headers: List[str], binder_id: int, additive: Optional[int]) -> Dict[str, Any]:
        """Set Binder_Id / IsProcessedByAdditive on a retry row, re-using existing columns whatever their spelling."""
        def column(key: str) -> str:
            for h in headers:
                if normalize(h) == normalize(key):
                    return h
            headers.append(key)
            return key
        record[column("Binder_Id")] = binder_id
        if additive is not None:
            record[column("IsProcessedByAdditive")] = additive
        return record

    def _meta(self, report: RunReport) -> Dict[str, Any]:
        return {
            "Run ID": report.run_id,
            "Trigger": report.trigger,
            "Environment": report.environment,
            "Excel file": report.excel_file,
            "Started": report.started,
            "Finished": report.finished,
            "Totals": ", ".join(f"{k}={v}" for k, v in sorted(report.counts.items())),
            "Unmatched documents (left in folder)": ", ".join(report.orphan_documents) or "none",
            "Notes": " | ".join(report.notes),
            "Fatal error": report.fatal_error or "",
        }

    # ----------------------------------------------------------------- ledger
    def _ledger(self) -> Dict[str, Dict[str, Any]]:
        try:
            return json.loads(self.ledger_file.read_text(encoding="utf-8"))
        except Exception:
            return {}

    def _record_ledger(self, fingerprint: str, run_id: str, excel: Path) -> None:
        try:
            with locked(self.settings.lock_dir / f"{self.ledger_file.name}.lock", purpose="ledger"):
                ledger = self._ledger()
                ledger[fingerprint] = {"run_id": run_id, "excel": excel.name, "at": _now()}
                self.ledger_file.parent.mkdir(parents=True, exist_ok=True)
                tmp = self.ledger_file.with_suffix(".tmp")
                tmp.write_text(json.dumps(ledger, indent=1), encoding="utf-8")
                tmp.replace(self.ledger_file)
        except Exception as exc:
            logger.warning("Could not update processed-files ledger: %s", exc)

    def processed_entry(self, key: str) -> Optional[Dict[str, Any]]:
        """Ledger entry for a non-file key (e.g. a binder request pasted in chat), or None."""
        return self._ledger().get(key)

    def record_processed(self, key: str, run_id: str, label: Path) -> None:
        self._record_ledger(key, run_id, label)

    def already_processed(self, excel_path: Path) -> Optional[Dict[str, Any]]:
        try:
            return self._ledger().get(file_fingerprint(excel_path))
        except OSError:
            return None

    # ---------------------------------------------------------------- history
    def _append_history(self, report: RunReport) -> None:
        try:
            record = report.history_record()
            record["env"] = self.settings.environment
            record["domain"] = self.settings.domain
            self.history_file.parent.mkdir(parents=True, exist_ok=True)
            with locked(self.settings.lock_dir / "run_history.lock", purpose="history"):
                with self.history_file.open("a", encoding="utf-8") as fh:
                    fh.write(json.dumps(record, default=str) + "\n")
        except Exception as exc:  # history must never break a run
            logger.warning("Could not write run history: %s", exc)

    def _binder_entries(self):
        """Newest-first binder entries from run history for the CURRENT environment only."""
        if not self.history_file.exists():
            return
        env, domain = self.settings.environment, self.settings.domain
        for line in reversed(self.history_file.read_text(encoding="utf-8").splitlines()):
            try:
                record = json.loads(line)
            except json.JSONDecodeError:
                continue
            if record.get("env") != env or (record.get("domain") or "") != domain or record.get("dry_run"):
                continue
            for entry in reversed(record.get("binders") or []):
                if entry.get("binder_id"):
                    yield record, entry

    def binder_last_entry(self, binder_id: int) -> Optional[Dict[str, Any]]:
        """Latest status/additive recorded for a binder in this environment (None if never seen)."""
        for _, entry in self._binder_entries():
            if int(entry["binder_id"]) == int(binder_id):
                return entry
        return None

    def binder_history(self, binder_id: int) -> List[Dict[str, Any]]:
        """Every run in this environment + domain that touched a binder (creation and later additions), oldest first."""
        found = [dict(entry, run_id=record.get("run_id"), when=record.get("finished") or record.get("started"),
                      trigger=record.get("trigger"))
                 for record, entry in self._binder_entries() if int(entry["binder_id"]) == int(binder_id)]
        return list(reversed(found))

    def latest_run_binders(self) -> Tuple[Optional[Dict[str, Any]], List[Dict[str, Any]]]:
        """The newest run in this environment + domain that produced binder IDs, and those binders (Excel order)."""
        current_run, entries = None, []
        for record, entry in self._binder_entries():
            if current_run is None:
                current_run = record
            if record.get("run_id") != current_run.get("run_id"):
                break
            entries.append(entry)
        return current_run, list(reversed(entries))

    def latest_binder_for_locator(self, locator: str) -> Optional[Dict[str, Any]]:
        """Most recent binder created/updated for a Locator_No in this environment."""
        for record, entry in self._binder_entries():
            if str(entry.get("locator_no") or "").lower() == str(locator).lower():
                return dict(entry, run_id=record.get("run_id"), when=record.get("finished"))
        return None

    def export_rows(self, days: Optional[int] = 30, env: Optional[str] = None):
        """Flatten run history for export: (binder_rows, run_rows), newest first. Dry runs are skipped."""
        from datetime import timedelta

        cutoff = datetime.now() - timedelta(days=days) if days else None
        binder_rows, run_rows = [], []
        if not self.history_file.exists():
            return binder_rows, run_rows
        for line in reversed(self.history_file.read_text(encoding="utf-8").splitlines()):
            try:
                record = json.loads(line)
            except json.JSONDecodeError:
                continue
            if record.get("dry_run") or (env and record.get("env") != env):
                continue
            finished = record.get("finished") or record.get("started")
            try:
                when = datetime.fromisoformat(finished) if finished else None
            except ValueError:
                when = None
            if cutoff and when and when < cutoff:
                continue
            env_name = (record.get("env") or str(record.get("environment", "")).split(" ")[0]).upper()
            binders = record.get("binders") or []
            for b in binders:
                binder_rows.append({
                    "Finished": finished, "Environment": env_name, "Domain": record.get("domain") or "",
                    "Run ID": record.get("run_id"),
                    "Trigger": record.get("trigger"), "Excel row": b.get("row"), "Locator_No": b.get("locator_no"),
                    "Binder ID": b.get("binder_id"), "Mode": b.get("mode", "create"), "Status": b.get("status"),
                    "Additive": b.get("additive"), "Documents uploaded": len(b.get("uploaded") or []),
                    "Error": b.get("error"), "Time taken (s)": b.get("seconds"),
                })
            counts = record.get("counts") or {}
            run_rows.append({
                "Finished": finished, "Environment": env_name, "Domain": record.get("domain") or "",
                "Run ID": record.get("run_id"),
                "Trigger": record.get("trigger"), "Binders": len(binders),
                "Submitted": counts.get("SUBMITTED", 0) + counts.get("UPLOADED", 0),
                "Need attention": sum(v for k, v in counts.items() if k in FAILED_STATUSES),
                "Fatal error": record.get("fatal_error"), "Results file": record.get("results_file"),
                "Total time (s)": record.get("duration_seconds"),
            })
        return binder_rows, run_rows

    def read_history(self, limit: int = 10) -> List[Dict[str, Any]]:
        if not self.history_file.exists():
            return []
        lines = self.history_file.read_text(encoding="utf-8").splitlines()
        records = []
        for line in lines[-limit:]:
            try:
                records.append(json.loads(line))
            except json.JSONDecodeError:
                continue
        return list(reversed(records))


def format_seconds(seconds: Optional[float]) -> str:
    """12.4 -> '12.4 s'; 136 -> '2 min 16 s'."""
    if seconds is None:
        return "-"
    if seconds < 60:
        return f"{seconds:.1f} s"
    minutes, rest = divmod(int(round(seconds)), 60)
    return f"{minutes} min {rest} s"


def _is_network_failure(error: Optional[str]) -> bool:
    return bool(error) and "Network error" in error


def _now() -> str:
    return datetime.now().isoformat(timespec="seconds")


def _run_id() -> str:
    return datetime.now().strftime("%Y%m%d-%H%M%S-%f")[:-3]

"""
v2.13 Final documents delivered: the finished files SurePrep made for a binder.

  * list   - GetDocuments (read-only): SPbinder PDF, tax return draft, TDO report, Missing Items report, DWP PDF,
             binder data file - with version, size and date.
  * save   - DownloadDocument (read-only, does not dequeue): writes the files to the PC, by default
             Downloads\\SurePrep\\<ENV>-<DOMAIN>\\<binder>\\. Existing files are never overwritten.
  * print  - PrintBinder (CHANGES DATA, handled in mcp_server with a confirmation): asks SurePrep to make the files.

File contents never pass through the chat or the logs. Document names can contain client names, so notifications
use the document type and version only.
"""

from __future__ import annotations

import logging
import re
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

logger = logging.getLogger("sureprep_mcp.final_documents")

TYPE_LABELS = {
    "spbinderpdf": "SPbinder PDF",
    "taxreturndraft": "Tax return draft",
    "tdoreport": "TDO report",
    "missingitems": "Missing Items report",
    "dwppdf": "DWP PDF",
    "dreamworkpapers": "DreamWorkpapers PDF",
    "binderdatafile": "Binder data file",
    "fillabledrlpdf": "Fillable DRL PDF",
    "fillablemergedrlpdf": "Fillable merged DRL PDF",
}
EXTENSIONS = {"application/pdf": ".pdf", "application/zip": ".zip", "application/xml": ".xml", "text/xml": ".xml",
              "application/json": ".json", "text/plain": ".txt"}
NO_DOCUMENTS_CODE = "1329"  # GetDocuments answers an empty list as error 1329
ERROR_HINTS = {
    "1331": "SurePrep only hands out the latest version of a document, and this one is not (or its file is no longer "
            "stored) - list the documents again and download the newest",
}
# Statuses where SurePrep's work is finished: 0 = verified (no firm status yet), above 100 = the domain's own statuses.
PRINTABLE_HINT = "SurePrep makes final files only after its work is finished (verified, or a firm status)."
_BAD_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_RESERVED = {"CON", "PRN", "AUX", "NUL", *(f"COM{i}" for i in range(1, 10)), *(f"LPT{i}" for i in range(1, 10))}


def _ci(record: Any, key: str) -> Any:
    if not isinstance(record, dict):
        return None
    for k, v in record.items():
        if str(k).lower() == key.lower():
            return v
    return None


def type_label(doc_type: Any) -> str:
    raw = str(doc_type or "").strip()
    return TYPE_LABELS.get(raw.lower(), raw or "Document")


def is_printable_status(status_id: Any) -> Optional[bool]:
    """True when PrintBinder is allowed (status 0 or above 100), False when not, None when unknown."""
    try:
        value = int(status_id)
    except (TypeError, ValueError):
        return None
    if value == 5:
        return False  # deleted
    return value == 0 or value > 100


@dataclass
class Doc:
    document_id: str
    name: str
    doc_type: str
    version: str
    size: int
    created: str

    @property
    def label(self) -> str:
        return type_label(self.doc_type)

    def version_number(self) -> float:
        match = re.search(r"\d+(\.\d+)?", self.version or "")
        return float(match.group(0)) if match else 0.0


def parse(data: Any) -> List[Doc]:
    rows = data if isinstance(data, list) else ([data] if isinstance(data, dict) else [])
    docs = []
    for r in rows:
        doc_id = str(_ci(r, "DocumentID") or "").strip()
        if not doc_id:
            continue
        try:
            size = int(_ci(r, "Size") or 0)
        except (TypeError, ValueError):
            size = 0
        version = re.sub(r"^[vV]\s*", "", str(_ci(r, "Version") or "").strip())  # SurePrep sends "V1"
        docs.append(Doc(doc_id, str(_ci(r, "DocumentName") or "").strip(), str(_ci(r, "DocumentType") or "").strip(),
                        version, size, str(_ci(r, "CreatedDate") or "").strip()))
    docs.sort(key=lambda d: (d.label, -d.version_number(), d.created), reverse=False)
    return docs


def latest_per_type(docs: Iterable[Doc]) -> List[Doc]:
    best: Dict[str, Doc] = {}
    for d in docs:
        key = d.label
        if key not in best or (d.version_number(), d.created) > (best[key].version_number(), best[key].created):
            best[key] = d
    return sorted(best.values(), key=lambda d: d.label)


def select(docs: List[Doc], document_ids: Optional[List[str]] = None, all_versions: bool = False) -> Tuple[List[Doc], List[str]]:
    """(chosen documents, IDs asked for that the binder does not have)."""
    if document_ids:
        wanted = [str(i).strip() for i in document_ids if str(i).strip()]
        by_id = {d.document_id.lower(): d for d in docs}
        return [by_id[w.lower()] for w in wanted if w.lower() in by_id], [w for w in wanted if w.lower() not in by_id]
    return (list(docs) if all_versions else latest_per_type(docs)), []


def _size(n: int) -> str:
    """Size of a file saved on this PC (SurePrep's own Size field has no stated unit, so it is not shown)."""
    if n <= 0:
        return "size ?"
    if n < 1024 * 1024:
        return f"{max(1, round(n / 1024))} KB"
    return f"{n / (1024 * 1024):.1f} MB"


def _date(value: str) -> str:
    try:
        return datetime.fromisoformat(value.replace("Z", "+00:00")).strftime("%Y-%m-%d %H:%M")
    except ValueError:
        return value or "date ?"


def render_list(binder_id: int, docs: List[Doc], status_line: str = "") -> List[str]:
    lines = [f"📄 Final documents - binder {binder_id} (read live from SurePrep; nothing was changed)"]
    if status_line:
        lines.append(status_line)
    lines.append("")
    if not docs:
        lines += ["SurePrep has no final documents for this binder yet.",
                  f"{PRINTABLE_HINT} To have them made: \"print binder {binder_id}\" (asks you to confirm first)."]
        return lines
    newest = {d.document_id for d in latest_per_type(docs)}
    for d in docs:
        mark = "" if d.document_id in newest else " (older version)"
        lines.append(f"• {d.label} · v{d.version or '?'} · {_date(d.created)}{mark}")
        lines.append(f"    {d.name or '(no name)'} · ID {d.document_id}")
    lines += ["", f"To save them on this PC: \"download the final documents for binder {binder_id}\" "
                  "(newest version of each by default; the files stay on your PC, never in the chat)."]
    return lines


def target_folder(base: Path, environment: str, domain: str, binder_id: int) -> Path:
    scope = safe_name(f"{environment.upper()}-{(domain or 'default').upper()}")
    return base / "SurePrep" / scope / str(int(binder_id))


def safe_name(name: str, max_length: int = 120) -> str:
    cleaned = _BAD_CHARS.sub("_", str(name or "")).strip().strip(".")
    cleaned = re.sub(r"\s+", " ", cleaned)
    if not cleaned or cleaned.split(".")[0].upper() in _RESERVED:
        cleaned = f"_{cleaned}" if cleaned else "document"
    if len(cleaned) > max_length:
        stem, dot, ext = cleaned.rpartition(".")
        if dot and 0 < len(ext) <= 8:
            cleaned = stem[: max_length - len(ext) - 1].rstrip() + "." + ext
        else:
            cleaned = cleaned[:max_length].rstrip()
    return cleaned


def file_name_for(doc: Doc, served_name: Optional[str], content_type: str) -> str:
    name = served_name or doc.name or f"{doc.label} v{doc.version or 1}"
    name = safe_name(Path(name.replace("\\", "/")).name)
    suffix = Path(name).suffix
    if not suffix or len(suffix) > 9 or " " in suffix:
        name += EXTENSIONS.get(content_type.split(";")[0].strip().lower(), "")
    return name


def unique_path(folder: Path, name: str) -> Path:
    path = folder / name
    if not path.exists():
        return path
    stem, suffix = path.stem, path.suffix
    for n in range(2, 1000):
        candidate = folder / f"{stem} ({n}){suffix}"
        if not candidate.exists():
            return candidate
    raise FileExistsError(f"Too many copies of {name} in {folder}")


@dataclass
class Saved:
    doc: Doc
    path: Optional[Path] = None
    error: Optional[str] = None
    bytes: int = 0


@dataclass
class DownloadReport:
    binder_id: int
    folder: Path
    saved: List[Saved] = field(default_factory=list)
    missing_ids: List[str] = field(default_factory=list)


async def download(client, binder_id: int, docs: List[Doc], folder: Path) -> DownloadReport:
    report = DownloadReport(binder_id, folder)
    for doc in docs:
        result = await client.download_document(doc.document_id)
        if not result.success:
            hint = ERROR_HINTS.get(str(result.error_code or ""))
            report.saved.append(Saved(doc, error=f"{result.message} ({hint})" if hint else result.message))
            continue
        try:
            folder.mkdir(parents=True, exist_ok=True)
            path = unique_path(folder, file_name_for(doc, result.data.get("file_name"), result.data.get("content_type", "")))
            tmp = path.with_name(path.name + ".part")
            tmp.write_bytes(result.data["content"])
            tmp.replace(path)
        except OSError as exc:
            report.saved.append(Saved(doc, error=f"Could not save the file: {type(exc).__name__}"))
            continue
        logger.info("Saved document %s of binder %s (%d bytes)", doc.document_id, binder_id, len(result.data["content"]))
        report.saved.append(Saved(doc, path=path, bytes=len(result.data["content"])))
    return report


def render_download(report: DownloadReport) -> List[str]:
    ok = [s for s in report.saved if s.path]
    bad = [s for s in report.saved if s.error]
    lines = [f"💾 Final documents - binder {report.binder_id}: {len(ok)} saved"
             + (f", {len(bad)} could not be downloaded" if bad else "") + " (read-only; nothing was changed in SurePrep)"]
    if ok:
        lines.append(f"Folder: {report.folder}")
        lines += [f"  ✅ {s.path.name} · {s.doc.label} v{s.doc.version or '?'} · {_size(s.bytes)}" for s in ok]
    lines += [f"  ❌ {s.doc.label} v{s.doc.version or '?'} (ID {s.doc.document_id}): {s.error}" for s in bad]
    if report.missing_ids:
        lines.append("  ⚠️ Not documents of this binder: " + ", ".join(report.missing_ids))
    if ok:
        lines.append("The files hold client data: they stay on this PC (nothing was put in the chat).")
    return lines


def new_document_lines(binder_id: int, who: str, docs: List[Doc]) -> List[str]:
    """Notification lines: type and version only (document names can contain client names)."""
    kinds = ", ".join(f"{d.label} v{d.version or '?'}" for d in sorted(docs, key=lambda d: (d.label, d.version_number())))
    return [f"{who}: new {kinds} - ask Claude: \"download the final documents for binder {binder_id}\""]

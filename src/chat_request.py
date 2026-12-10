"""
Binders requested in chat: binder details pasted into Claude (copied from Excel) plus documents attached to the chat.

Flow (tools in mcp_server.py):
  1. prepare_chat_upload      -> creates ChatUploads/<run>/ (separate from the drop box - automation never sees it)
  2. Claude saves the attached documents there (or the user copies them in)
  3. create_binders_from_chat -> preview (dry run), then preview=false after the user says "go"

The pasted rows are written to a small request workbook in that folder and processed by the SAME pipeline as the
bulk Excel: names -> IDs, dry run, Prod confirmation, archive, Results.xlsx, timings, run history.
"""

from __future__ import annotations

import csv
import hashlib
import json
import re
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from binder_fields import is_blank, lookup as field_lookup
from config import ALLOWED_UPLOAD_EXTENSIONS
from file_handler import is_server_output

REQUEST_FILE_NAME = "Bulk Binder Creation - chat request.xlsx"  # "bulk binder creation*" = never treated as a document
MAX_ROWS = 20


# ------------------------------------------------------------------------- parsing
def _split(line: str, delimiter: str) -> List[str]:
    if delimiter == "\t":
        return [c.strip() for c in line.split("\t")]
    return [c.strip() for c in next(csv.reader([line], delimiter=delimiter, skipinitialspace=True))]


def _delimiter(header: str) -> Optional[str]:
    for d in ("\t", ",", ";", "|"):
        if d in header:
            return d
    return None


def _clean(text: str) -> List[str]:
    lines = []
    for raw in text.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        line = raw.strip("﻿").rstrip()
        if not line.strip() or set(line.strip()) <= set("|-: "):  # blank lines and markdown table rulers
            continue
        lines.append(line.strip().strip("|").strip() if line.strip().startswith("|") else line)
    return lines


def parse_pasted(text: str) -> Tuple[List[str], List[Dict[str, Any]]]:
    """
    Pasted binder details -> (headers, rows). Accepts:
      * a table copied from Excel (tab separated), or comma / semicolon / pipe separated, header row first;
      * one binder written as "field: value" or "field<TAB>value" lines.
    Raises ValueError with a readable message.
    """
    lines = _clean(text or "")
    if not lines:
        raise ValueError("No binder details found in the pasted text.")

    # Vertical "field: value" (or "field<TAB>value" with exactly 2 cells per line, all fields known)
    pairs: List[Tuple[str, str]] = []
    for line in lines:
        m = re.match(r"^\s*([A-Za-z0-9_ ]+?)\s*[:=]\s*(.*)$", line)
        cells = line.split("\t")
        if m and field_lookup(m.group(1).strip()) is not None:
            pairs.append((m.group(1).strip(), m.group(2).strip()))
        elif len(cells) == 2 and field_lookup(cells[0].strip()) is not None and len(lines) > 2:
            pairs.append((cells[0].strip(), cells[1].strip()))
        else:
            pairs = []
            break
    if pairs:
        headers = [k for k, _ in pairs]
        return headers, [{k: v for k, v in pairs}]

    delimiter = _delimiter(lines[0])
    if delimiter is None:
        raise ValueError("Could not read the pasted details. Copy the header row and the binder row(s) straight from "
                         "Excel, or write one 'field: value' per line.")
    headers = _split(lines[0], delimiter)
    if not any(field_lookup(h) is not None for h in headers):
        raise ValueError("The first pasted line must be the header row (e.g. unique_Identifier, email, locator_No, ...).")
    rows = []
    for line in lines[1:]:
        cells = _split(line, delimiter)
        if len(cells) > len(headers) and all(not c for c in cells[len(headers):]):
            cells = cells[:len(headers)]
        if len(cells) != len(headers):
            raise ValueError(f"A pasted row has {len(cells)} values but the header has {len(headers)} columns: "
                             f"'{line[:60]}'. Copy the rows straight from Excel (tab separated).")
        record = {h: (c if c != "" else None) for h, c in zip(headers, cells) if h}
        if any(not is_blank(v) for v in record.values()):
            rows.append(record)
    if not rows:
        raise ValueError("Only a header row was pasted - add the binder row(s) under it.")
    return headers, rows


def rows_from_objects(objects: List[Dict[str, Any]]) -> Tuple[List[str], List[Dict[str, Any]]]:
    headers: List[str] = []
    for obj in objects:
        for key in obj:
            if key not in headers:
                headers.append(key)
    rows = [{h: obj.get(h) for h in headers} for obj in objects if any(not is_blank(v) for v in obj.values())]
    if not rows:
        raise ValueError("No binder rows were given.")
    return headers, rows


# ------------------------------------------------------------------------- folder
def new_upload_folder(root: Path, label: str = "") -> Path:
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    safe = re.sub(r"[^A-Za-z0-9_-]+", "-", label).strip("-")[:30]
    folder = root / (f"{stamp}-{safe}" if safe else stamp)
    n = 2
    while folder.exists():
        folder = root / (f"{stamp}-{safe}-{n}" if safe else f"{stamp}-{n}")
        n += 1
    folder.mkdir(parents=True)
    return folder


def documents_in(folder: Path) -> List[Path]:
    return sorted((p for p in folder.iterdir() if p.is_file() and p.suffix.lower() in ALLOWED_UPLOAD_EXTENSIONS
                   and not p.name.startswith("~$") and not is_server_output(p.name)), key=lambda p: p.name.lower())


def prefix_for_single_row(folder: Path, locator: str) -> List[str]:
    """One binder requested: every document in its folder belongs to it - add '{locator}_' where missing."""
    renamed = []
    prefix = f"{locator}_".lower()
    for doc in documents_in(folder):
        if doc.name.lower().startswith(prefix):
            continue
        target = folder / f"{locator}_{doc.name}"
        n = 2
        while target.exists():
            target = folder / f"{locator}_{doc.stem} ({n}){doc.suffix}"
            n += 1
        doc.rename(target)
        renamed.append(f"{doc.name} → {target.name}")
    return renamed


def locator_of(row: Dict[str, Any]) -> Optional[str]:
    for key, value in row.items():
        spec = field_lookup(key)
        if spec is not None and spec.key == "Locator_No" and not is_blank(value):
            return str(value).strip()
    return None


# ------------------------------------------------------------------------- request workbook / duplicates
def write_request(path: Path, headers: List[str], rows: List[Dict[str, Any]]) -> Path:
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(headers)
    for row in rows:
        ws.append([None if is_blank(row.get(h)) else str(row.get(h)).strip() for h in headers])
    for r in range(2, len(rows) + 2):  # text cells keep leading zeros, dashes and long numbers exactly as pasted
        for c in range(1, len(headers) + 1):
            ws.cell(row=r, column=c).number_format = "@"
    wb.save(path)
    return path


def request_key(scope: str, rows: List[Dict[str, Any]], folder: Path) -> str:
    """Same binder details + same documents in the same environment/domain -> same key (duplicate protection)."""
    normalized = [{str(k).strip().lower(): ("" if is_blank(v) else str(v).strip()) for k, v in row.items()} for row in rows]
    docs = []
    for doc in documents_in(folder):
        digest = hashlib.sha256(doc.read_bytes()).hexdigest()
        name = re.sub(r"^.*?_", "", doc.name, count=1).lower() if "_" in doc.name else doc.name.lower()
        docs.append((name, digest))
    payload = json.dumps({"scope": scope, "rows": normalized, "docs": sorted(docs)}, sort_keys=True)
    return "chat:" + hashlib.sha256(payload.encode("utf-8")).hexdigest()

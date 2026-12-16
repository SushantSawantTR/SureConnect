"""
Excel input/output with openpyxl (pandas is no longer needed).

Reading cell values directly keeps whole numbers as int, so optional numeric
columns with blank cells no longer turn into "1.0" / "152586.0".
"""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from binder_fields import CONFIG_MANAGED_KEYS, ENGAGEMENT_FIELDS, ROUTING_FIELDS, SUBMIT_FIELDS, UPLOAD_FIELDS, is_blank

Row = Tuple[int, Dict[str, Any]]  # (excel row number, {header: value})

# Column names the server writes into templates (the V5 spellings that still work).
V5_COLUMN_NAMES = {
    "Unique_Identifier": "unique_Identifier", "Email": "email", "Locator_No": "locator_No",
    "Service_Type_Id": "service_Type_ID", "Template_Id": "template_ID",
    "Office_Location_Id": "office_Location_ID", "First_Name": "first_Name", "Last_Name": "last_Name",
    "SpouseFirstName": "spouse_First_Name", "SpouseLastName": "spouse_Last_Name",
    "Client_Id": "client_ID", "Locator_Pwd": "locator_Pwd", "Spouse_SSN": "spouse_SSN",
    "TaxPayer_SSN": "taxPayer_SSN", "Custom_Field": "custom_Field",
    "Tax_Client_Version": "tax_Client_Version", "Has_Leadsheet": "has_Leadsheet",
    "AccountNumber": "accountNumber", "CustomStatus": "customStatus", "Filing_Status": "filing_Status",
    "HomeState": "homeState", "RestrictOfficeLocation": "restrictOfficeLocation",
    "IsSCANverifyPlus": "isSCANverifyPlus", "SubmissionType": "submissionType",
    "AssignMember": "assignMember", "Is7216ConsentReceived": "is7216ConsentReceived",
    "TypeofEntity": "typeofEntity", "TrustEIN": "trustEIN", "TrustName": "trustName",
}

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(color="FFFFFF", bold=True)
STATUS_FILLS = {
    "SUBMITTED": "C6EFCE",
    "READY": "C6EFCE",
    "INVALID": "FFC7CE",
    "NO_DOCUMENTS": "FFEB9C",
    "CREATE_FAILED": "FFC7CE",
    "UPLOAD_FAILED": "FFC7CE",
    "SUBMIT_FAILED": "FFC7CE",
    "UPLOADED": "C6EFCE",
}


def read_rows(path: Path) -> Tuple[List[str], List[Row]]:
    """Return (headers, rows). Completely blank rows are skipped."""
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        iterator = ws.iter_rows(values_only=True)
        header_cells = next(iterator, None)
        if not header_cells:
            raise ValueError("The Excel file has no header row")
        headers = [str(h).strip() if h is not None else "" for h in header_cells]
        rows: List[Row] = []
        for offset, values in enumerate(iterator, start=2):
            record = {headers[i]: values[i] for i in range(min(len(headers), len(values))) if headers[i]}
            if all(is_blank(v) for v in record.values()):
                continue
            rows.append((offset, record))
        return headers, rows
    finally:
        wb.close()


def _style_header(ws, widths: Sequence[int]) -> None:
    for idx, width in enumerate(widths, start=1):
        cell = ws.cell(row=1, column=idx)
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.freeze_panes = "A2"


def write_results(path: Path, outcomes: List[Dict[str, Any]], meta: Dict[str, Any]) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Results"
    columns = [
        ("Excel row", "row", 10),
        ("Locator_No", "locator_no", 16),
        ("Unique_Identifier", "unique_identifier", 18),
        ("Status", "status", 16),
        ("Binder ID", "binder_id", 12),
        ("Documents uploaded", "uploaded_count", 12),
        ("Documents", "documents", 45),
        ("Error", "error", 70),
        ("Warnings", "warnings", 45),
        ("Time taken (s)", "seconds", 12),
    ]
    ws.append([c[0] for c in columns])
    for outcome in outcomes:
        values = []
        for _, key, _ in columns:
            value = outcome.get(key)
            if isinstance(value, list):
                value = "; ".join(str(v) for v in value)
            values.append(value)
        ws.append(values)
        fill = STATUS_FILLS.get(str(outcome.get("status")))
        if fill:
            ws.cell(row=ws.max_row, column=4).fill = PatternFill("solid", fgColor=fill)
    _style_header(ws, [c[2] for c in columns])

    info = wb.create_sheet("Run info")
    for key, value in meta.items():
        if isinstance(value, (list, dict)):
            value = str(value)
        info.append([key, value])
    info.column_dimensions["A"].width = 24
    info.column_dimensions["B"].width = 90
    wb.save(path)
    return path


def write_rows(path: Path, headers: List[str], rows: List[Row]) -> Path:
    """Write rows back in the original layout (used for the retry workbook)."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(headers)
    for _, record in rows:
        ws.append([record.get(h) for h in headers])
    wb.save(path)
    return path


def write_template(path: Path) -> Path:
    """Blank bulk template: the V5 column names that still work plus the new V7 columns."""
    v5_names = V5_COLUMN_NAMES
    specs = [f for f in ENGAGEMENT_FIELDS + SUBMIT_FIELDS + UPLOAD_FIELDS + ROUTING_FIELDS if f.key not in CONFIG_MANAGED_KEYS]
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append([v5_names.get(s.key, s.key) for s in specs])
    _style_header(ws, [18] * len(specs))
    for idx, spec in enumerate(specs, start=1):
        if spec.required:
            ws.cell(row=1, column=idx).fill = PatternFill("solid", fgColor="C00000")

    guide = wb.create_sheet("Field guide")
    guide.append(["Column", "V7 API field", "Required", "Type", "Notes"])
    for spec in specs:
        guide.append([v5_names.get(spec.key, spec.key), spec.key, "Yes" if spec.required else "", spec.type, spec.description])
    guide.append([])
    guide.append(["Documents", "", "", "", "Name files {Locator_No}_anything.pdf (also .xls .xlsx .xlsm .docx .xml) in the same folder."])
    guide.append(["Removed in V7", "", "", "", "phone and extension are no longer accepted by CreateBinder and are ignored."])
    guide.append(["is7216ConsentReceived", "Is7216ConsentReceived", "set by configuration", "int",
                  "Not in this file: SUREPREP_7216_CONSENT in .env (default 1) is sent with every new binder."])
    guide.append(["Adding documents", "", "", "", "To add documents to an EXISTING binder, fill Binder_Id and Locator_No (other columns optional). "
                  "CreateBinder is skipped; the documents are uploaded and the binder is submitted again with its original Additive setting."])
    _style_header(guide, [22, 24, 10, 8, 80])
    wb.save(path)
    return path


def write_history_export(path: Path, binder_rows: List[Dict[str, Any]], run_rows: List[Dict[str, Any]], meta: Dict[str, Any]) -> Path:
    """Operational export of run history: one row per binder, plus one row per run."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Binders"
    columns = [("Finished", 20), ("Environment", 12), ("Domain", 14), ("Run ID", 26), ("Trigger", 14), ("Excel row", 10),
               ("Locator_No", 16), ("Binder ID", 12), ("Mode", 10), ("Status", 16), ("Additive", 9),
               ("Documents uploaded", 12), ("Error", 80), ("Time taken (s)", 12)]
    ws.append([c[0] for c in columns])
    for row in binder_rows:
        ws.append([row.get(c[0]) for c in columns])
        fill = STATUS_FILLS.get(str(row.get("Status")))
        if fill:
            ws.cell(row=ws.max_row, column=10).fill = PatternFill("solid", fgColor=fill)
    _style_header(ws, [c[1] for c in columns])
    ws.auto_filter.ref = ws.dimensions

    runs = wb.create_sheet("Runs")
    run_columns = [("Finished", 20), ("Environment", 12), ("Domain", 14), ("Run ID", 26), ("Trigger", 14), ("Binders", 9),
                   ("Submitted", 10), ("Need attention", 14), ("Fatal error", 60), ("Results file", 70),
                   ("Total time (s)", 12)]
    runs.append([c[0] for c in run_columns])
    for row in run_rows:
        runs.append([row.get(c[0]) for c in run_columns])
    _style_header(runs, [c[1] for c in run_columns])
    runs.auto_filter.ref = runs.dimensions

    info = wb.create_sheet("About")
    for key, value in meta.items():
        info.append([key, value])
    info.column_dimensions["A"].width = 22
    info.column_dimensions["B"].width = 90
    wb.save(path)
    return path


# --------------------------------------------------------------------------- domain workbook
INFO_SHEET = "_SurePrepInfo"  # very hidden: which environment + domain the file was made for
LISTS_SHEET = "Lists"  # hidden: drop-down values and the ID behind each name
PICK_FILL = PatternFill("solid", fgColor="E2EFDA")
_TEXT_COLUMNS = {"Locator_No", "Unique_Identifier", "Locator_Pwd", "TaxPayer_SSN", "Spouse_SSN", "Client_Id",
                 "AccountNumber", "TrustEIN"}
_FLAG01 = {"LinkBinder", "RestrictOfficeLocation", "IsSCANverifyPlus", "IsProcessedByAdditive", "IsInHouseProcess",
           "isOCR", "isK1Document"}
_DATA_ROWS = 1000


MISSING_FILL = PatternFill("solid", fgColor="FFF2CC")


def write_domain_template(path: Path, lists, info: Dict[str, Any], rules=None,
                          prefill: Optional[List[Dict[str, Any]]] = None,
                          review: Optional[List[List[Any]]] = None, guide_extra: Optional[List[str]] = None) -> Path:
    """
    Bulk template for ONE environment + domain: same columns as the standard template, but
    service_Type_ID / template_ID / office_Location_ID offer drop-downs of NAMES read from SurePrep.
    `lists` is a lookups.DomainLists; `info` is stored in the very hidden info sheet.
    `rules` (optional domain_rules.DomainRules, v2.11): a custom field the domain turns on gets a red header.
    v2.16: `prefill` = rows {field key: value} written from row 2 (empty required cells turn yellow), `review` = rows of an
    extra 'Roll-forward review' sheet, `guide_extra` = lines added to the How-to-use sheet.
    """
    from openpyxl.comments import Comment
    from openpyxl.workbook.defined_name import DefinedName
    from openpyxl.worksheet.datavalidation import DataValidation

    specs = [f for f in ENGAGEMENT_FIELDS + SUBMIT_FIELDS + UPLOAD_FIELDS + ROUTING_FIELDS if f.key not in CONFIG_MANAGED_KEYS]
    col_of = {s.key: i for i, s in enumerate(specs, start=1)}
    where = info.get("label", "this domain")

    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"  # the server reads the FIRST sheet
    ws.append([V5_COLUMN_NAMES.get(s.key, s.key) for s in specs])
    widths = [46 if s.key == "Template_Id" else 26 if s.key in ("Service_Type_Id", "Office_Location_Id") else 18 for s in specs]
    _style_header(ws, widths)
    for idx, spec in enumerate(specs, start=1):
        if spec.required:
            ws.cell(row=1, column=idx).fill = PatternFill("solid", fgColor="C00000")
    custom_required = bool(rules and rules.custom_field_enabled and "Custom_Field" in col_of)
    if custom_required:
        cell = ws.cell(row=1, column=col_of["Custom_Field"])
        cell.fill = PatternFill("solid", fgColor="C00000")
        cell.comment = Comment(f"Required in {where}: custom field {rules.custom_field_label} is turned on, "
                               "so every new binder needs a value here.", "SurePrep MCP")
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "B2"

    # ---- hidden lists sheet: label + ID (+ template details) per drop-down
    ls = wb.create_sheet(LISTS_SHEET)
    ls.append(["Service type", "Service type ID", "", "Office location", "Office location ID", "",
               "Template", "Template ID", "BinderTypeId", "Tax software", "Tax year", "Binder type", "Template name"])
    rows = max(len(lists.service_types), len(lists.offices), len(lists.templates), 1)
    for i in range(rows):
        line: List[Any] = [None] * 13
        if i < len(lists.service_types):
            line[0:2] = [lists.service_types[i].label, lists.service_types[i].id]
        if i < len(lists.offices):
            line[3:5] = [lists.offices[i].label, lists.offices[i].id]
        if i < len(lists.templates):
            t = lists.templates[i]
            line[6:13] = [t.label, t.id, t.binder_type_id, t.detail.get("TaxSoftware"), t.detail.get("TaxYear"),
                          t.detail.get("BinderType"), t.detail.get("Name")]
        ls.append(line)
    _style_header(ls, [30, 14, 3, 24, 16, 3, 50, 12, 12, 20, 9, 12, 36])
    ls.sheet_state = "hidden"

    pickers = (("Service_Type_Id", "SP_ServiceTypes", "A", len(lists.service_types), "service type"),
               ("Template_Id", "SP_Templates", "G", len(lists.templates), "template"),
               ("Office_Location_Id", "SP_OfficeLocations", "D", len(lists.offices), "office location"))
    for key, name, col, count, word in pickers:
        letter = get_column_letter(col_of[key])
        header = ws.cell(row=1, column=col_of[key])
        if count == 0:
            header.comment = Comment(f"No {word}s were returned for {where}. Type the numeric ID.", "SurePrep MCP")
            continue
        wb.defined_names[name] = DefinedName(name, attr_text=f"{LISTS_SHEET}!${col}$2:${col}${count + 1}")
        dv = DataValidation(type="list", formula1=f"={name}", allow_blank=True)
        dv.errorStyle = "warning"  # a numeric ID typed by hand is still allowed - the server checks every value
        dv.errorTitle = "Not in the list"
        dv.error = f"This {word} is not in the {where} list. Pick one from the list, or type its numeric ID."
        dv.add(f"{letter}2:{letter}{_DATA_ROWS}")
        ws.add_data_validation(dv)
        header.comment = Comment(f"Pick a {word} of {where} from the drop-down ({count} available). "
                                 "A numeric ID still works.", "SurePrep MCP")
        for r in range(2, _DATA_ROWS + 1):
            ws.cell(row=r, column=col_of[key]).fill = PICK_FILL

    for r_index, values in enumerate(prefill or [], start=2):
        for key, idx in col_of.items():
            value = values.get(key)
            cell = ws.cell(row=r_index, column=idx)
            if not is_blank(value):
                cell.value = ";".join(map(str, value)) if isinstance(value, (list, tuple)) else value
            elif ws.cell(row=1, column=idx).fill.fgColor.rgb in ("00C00000", "FFC00000") and key != "Binder_Id":
                cell.fill = MISSING_FILL

    flags = DataValidation(type="list", formula1='"0,1"', allow_blank=True)
    truefalse = DataValidation(type="list", formula1='"TRUE,FALSE"', allow_blank=True)
    ws.add_data_validation(flags)
    ws.add_data_validation(truefalse)
    for key, idx in col_of.items():
        letter = get_column_letter(idx)
        if key in _FLAG01:
            flags.add(f"{letter}2:{letter}{_DATA_ROWS}")
        elif key == "ExpediteProcessing":
            truefalse.add(f"{letter}2:{letter}{_DATA_ROWS}")
        if key in _TEXT_COLUMNS:  # keep leading zeros / dashes as typed
            for r in range(2, _DATA_ROWS + 1):
                ws.cell(row=r, column=idx).number_format = "@"

    # ---- how to use
    guide = wb.create_sheet("How to use")
    lines = [
        f"Bulk binder file for {where}",
        f"Lists read from SurePrep on {lists.fetched_utc}: {lists.counts()}.",
        "",
        "1. Fill one row per binder on Sheet1. Green columns are drop-downs: pick the service type, template and office by name.",
        "   Templates are shown as <TaxSoftware>-<TaxYear>-<Name>. A numeric ID typed instead still works.",
        "2. BinderTypeId can be left blank: it is taken from the chosen template.",
        "3. Red headers are required for a new binder. 7216 consent is not entered here (set by configuration).",
    ] + ([f"   {rules.summary()}."] if rules is not None and rules.answered else []) + [
        f"4. Save the file as '{info.get('excel_name', 'Bulk Binder Creation.xlsx')}' in the drop folder, with the documents named "
        "{locator_No}_anything.pdf, and ask Claude to process the folder.",
        "",
        f"This file belongs to {where}. It is refused while you are logged in to another environment or domain,",
        "because the same name can have a different ID there. Ask Claude for a new file for each environment + domain.",
        "If an office or template was added after this file was made, ask Claude for a new file.",
    ]
    if guide_extra:
        lines = list(guide_extra) + [""] + lines
    for text in lines:
        guide.append([text])
    guide.column_dimensions["A"].width = 130
    guide.cell(row=1, column=1).font = Font(bold=True, size=13, color="1F4E78")

    if review:
        rs = wb.create_sheet("Roll-forward review", 1)
        for line in review:
            rs.append(line)
        _style_header(rs, [18, 12, 14, 12, 40, 90])

    # ---- very hidden info sheet
    meta = wb.create_sheet(INFO_SHEET)
    for key, value in info.items():
        meta.append([key, value])
    meta.sheet_state = "veryHidden"

    wb.active = 0
    wb.save(path)
    return path


def read_file_info(path: Path) -> Dict[str, Any]:
    """The info stamped into a domain workbook ({} for any other Excel file)."""
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return {}
    try:
        if INFO_SHEET not in wb.sheetnames:
            return {}
        info = {}
        for row in wb[INFO_SHEET].iter_rows(min_col=1, max_col=2, values_only=True):
            if row and row[0]:
                info[str(row[0])] = row[1]
        return info
    finally:
        wb.close()

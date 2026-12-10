"""
CreateBinder V7 field catalogue and value conversion.

V7 takes a JSON body ("engagement") whose keys use SurePrep's own casing
(e.g. Service_Type_Id, SpouseFirstName). The bulk Excel template still uses
the V5 column names (service_Type_ID, spouse_First_Name, ...). Both spellings
are accepted: names are matched after lower-casing and removing '_' and spaces,
which maps every V5 column onto its V7 key.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Any, Dict, List, Optional, Tuple


@dataclass(frozen=True)
class FieldSpec:
    key: str  # exact V7 JSON key
    type: str  # "str" | "int" | "bool" | "list"
    required: bool = False
    description: str = ""
    max_length: Optional[int] = None


# Order follows the V5 Excel template so the results workbook reads naturally.
ENGAGEMENT_FIELDS: List[FieldSpec] = [
    FieldSpec("Unique_Identifier", "str", True, "Unique client identifier"),
    FieldSpec("Email", "str", True, "Client email"),
    FieldSpec("Locator_No", "str", True, "Client number / locator; also the document file-name prefix"),
    FieldSpec("Service_Type_Id", "int", True, "Service type ID (see ServiceTypes lookup)"),
    FieldSpec("Template_Id", "int", True, "Binder template ID (see BinderTemplates lookup)"),
    FieldSpec("Office_Location_Id", "int", True, "Office location ID (see OfficeLocations lookup)"),
    FieldSpec("First_Name", "str", False, "Taxpayer first name"),
    FieldSpec("Last_Name", "str", False, "Taxpayer last name"),
    FieldSpec("SpouseFirstName", "str", False, "Spouse first name"),
    FieldSpec("SpouseLastName", "str", False, "Spouse last name"),
    FieldSpec("Client_Id", "str", False, "Tax Client ID (required when LinkBinder=1)"),
    FieldSpec("Locator_Pwd", "str", False, "Client password (max 9 characters)", max_length=9),
    FieldSpec("Spouse_SSN", "str", False, "Spouse SSN"),
    FieldSpec("TaxPayer_SSN", "str", False, "Taxpayer SSN"),
    FieldSpec("LinkBinder", "int", False, "1 = auto-link binder with TaxCaddy client profile"),
    FieldSpec("Custom_Field", "str", False, "Custom field"),
    FieldSpec("Tax_Client_Version", "str", False, "Tax client version"),
    FieldSpec("Has_Leadsheet", "int", False, "Leadsheet type flag"),
    FieldSpec("AccountNumber", "str", False, "Account number"),
    FieldSpec("CustomStatus", "str", False, "Custom status"),
    FieldSpec("Filing_Status", "str", False, "Filing status"),
    FieldSpec("HomeState", "str", False, "Home state, e.g. CA"),
    FieldSpec("RestrictOfficeLocation", "int", False, "Restrict to office location (0/1)"),
    FieldSpec("IsSCANverifyPlus", "int", False, "SCANverify Plus (0/1)"),
    FieldSpec("SubmissionType", "int", False, "Submission type"),
    FieldSpec("AssignMember", "list", False, "Members to assign; separate several with ';'"),
    FieldSpec("Is7216ConsentReceived", "int", False, "7216 consent received (0/1)"),
    FieldSpec("TypeofEntity", "str", False, "Type of entity (1041)"),
    FieldSpec("TrustEIN", "str", False, "Trust EIN (1041)"),
    FieldSpec("TrustName", "str", False, "Trust name (1041)"),
    FieldSpec("BinderTypeId", "int", False, "NEW in V7: binder type ID (see BinderTypes lookup)"),
    FieldSpec("ExpediteProcessing", "bool", False, "NEW in V7: expedite processing (true/false)"),
]

# Per-binder SubmitBinder options that may also appear as Excel columns.
SUBMIT_FIELDS: List[FieldSpec] = [
    FieldSpec("IsProcessedByAdditive", "int", False, "SubmitBinder: 1 = process through Additive"),
    FieldSpec("IsInHouseProcess", "int", False, "SubmitBinder: 1 = in-house processing"),
]

# Routing: a binder ID means "add documents to this existing binder" -
# CreateBinder is skipped (SurePrep: "You don't need to call this method again when
# adding additional documents to binders with leadsheets").
ROUTING_FIELDS: List[FieldSpec] = [
    FieldSpec("Binder_Id", "int", False, "Existing binder ID: ADD the documents to this binder (CreateBinder is skipped)"),
]

# Per-row UploadBinderDocuments flags (apply to that row's documents). Blank = run option / .env default.
UPLOAD_FIELDS: List[FieldSpec] = [
    FieldSpec("isOCR", "int", False, "Upload this row's documents for OCR (0/1). Many domains need at least one OCR document."),
    FieldSpec("isK1Document", "int", False, "Upload this row's documents as K-1 documents (0/1)"),
]

# V5 columns that no longer exist in the V7 CreateBinder model.
REMOVED_IN_V7 = {"phone": "phone", "extension": "extension"}

REQUIRED_KEYS = [f.key for f in ENGAGEMENT_FIELDS if f.required]

# Set by configuration, not by the Excel file / chat (see SUREPREP_7216_CONSENT).
CONFIG_MANAGED_KEYS = {"Is7216ConsentReceived"}
_EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


def normalize(name: Any) -> str:
    return re.sub(r"[\s_]+", "", str(name or "")).lower()


_BY_NORMALIZED: Dict[str, FieldSpec] = {normalize(f.key): f for f in ENGAGEMENT_FIELDS + SUBMIT_FIELDS + ROUTING_FIELDS + UPLOAD_FIELDS}


def lookup(column_name: Any) -> Optional[FieldSpec]:
    return _BY_NORMALIZED.get(normalize(column_name))


def is_blank(value: Any) -> bool:
    return value is None or (isinstance(value, str) and value.strip() == "")


def convert(spec: FieldSpec, value: Any) -> Any:
    """Convert a raw cell / tool argument to the V7 type. Raises ValueError."""
    if spec.type == "str":
        if isinstance(value, bool):
            return "1" if value else "0"
        if isinstance(value, float) and value.is_integer():
            return str(int(value))  # avoid "7021120385.0"
        text = str(value).strip()
        if spec.max_length and len(text) > spec.max_length:
            raise ValueError(f"must be at most {spec.max_length} characters (got {len(text)})")
        return text
    if spec.type == "int":
        if isinstance(value, bool):
            return int(value)
        if isinstance(value, int):
            return value
        if isinstance(value, float):
            if value.is_integer():
                return int(value)
            raise ValueError(f"must be a whole number (got {value})")
        text = str(value).strip()
        try:
            number = float(text)
        except ValueError:
            raise ValueError(f"must be a number (got '{text}')") from None
        if not number.is_integer():
            raise ValueError(f"must be a whole number (got '{text}')")
        return int(number)
    if spec.type == "bool":
        if isinstance(value, bool):
            return value
        text = str(value).strip().lower()
        if text in ("1", "1.0", "true", "yes", "y"):
            return True
        if text in ("0", "0.0", "false", "no", "n"):
            return False
        raise ValueError(f"must be true/false (got '{value}')")
    if spec.type == "list":
        if isinstance(value, (list, tuple)):
            items = [str(v).strip() for v in value]
        else:
            items = re.split(r"[;,]", str(value))
        return [i.strip() for i in items if i and i.strip()]
    raise ValueError(f"unsupported field type {spec.type}")


def build_binder(raw: Dict[str, Any]) -> Tuple[Dict[str, Any], Dict[str, int], List[str], List[str]]:
    """
    Turn one Excel row / tool-argument dict into a V7 request.

    Returns (engagement_payload, submit_options, errors, warnings).
    Unknown and empty fields are ignored; V5-only fields produce a warning.
    If a Binder_Id is given it is returned in submit_options["Binder_Id"] and only
    Locator_No (used to find the documents) is required.
    """
    engagement: Dict[str, Any] = {}
    submit: Dict[str, int] = {}
    errors: List[str] = []
    warnings: List[str] = []

    for name, value in raw.items():
        if is_blank(value):
            continue
        spec = lookup(name)
        if spec is None:
            if normalize(name) in REMOVED_IN_V7:
                warnings.append(f"'{name}' is not part of the V7 CreateBinder API and was ignored")
            continue
        try:
            converted = convert(spec, value)
        except ValueError as exc:
            errors.append(f"{spec.key} {exc}")
            continue
        if spec in SUBMIT_FIELDS or spec in ROUTING_FIELDS or spec in UPLOAD_FIELDS:
            submit[spec.key] = converted
        else:
            engagement[spec.key] = converted

    adding = "Binder_Id" in submit
    if adding and submit["Binder_Id"] <= 0:
        errors.append("Binder_Id must be a positive number")
    for key in (["Locator_No"] if adding else REQUIRED_KEYS):
        if key not in engagement:
            errors.append(f"{key} is required")

    email = engagement.get("Email")
    if email and not _EMAIL_RE.match(email):
        errors.append(f"Email '{email}' does not look like an email address")
    if engagement.get("LinkBinder") == 1 and not engagement.get("Client_Id"):
        warnings.append("LinkBinder=1 usually requires Client_Id (Tax Client ID)")

    return engagement, submit, errors, warnings

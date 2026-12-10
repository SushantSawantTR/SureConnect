"""
SurePrep error-code hints.

The API's own ErrorDesc is always shown first; these hints only add the
"what to do about it" for codes we have actually seen from SurePrep.
The V5 table of guessed codes has been removed on purpose: it replaced real
messages with wrong ones (e.g. 1000 "Client Password must be a maximum length
of 9" was shown as "Invalid credentials").

Extend this table from the portal's CreateBinder / UploadBinderDocuments /
SubmitBinder Error Codes pages.
"""

from __future__ import annotations

import re
from typing import Optional

ERROR_HINTS = {
    "1000": "Input validation failed - check the field named in the message.",
    "1048": "Template ID not found - look up the correct template ID for this office/service type.",
    "1059": "Ask your SurePrep admin to set the default Account Number in FileRoom > Admin > API - Firm default settings.",
    "1089": "The Account Number is not configured for this firm - check AccountNumber or the firm's API defaults.",
    "1125": "Your API user needs the 'Can be an Owner' permission in FileRoom.",
    "1094": ("This domain requires the Custom Field (FileRoom > Admin > Account Setup > Custom Fields). Fill the "
             "custom_Field column - add Custom_Field to SUREPREP_REQUIRED_FIELDS so the dry run checks it."),
    "1107": ("At least one document must be uploaded for OCR. Set isOCR=1 (Excel column, the isOCR tool option, "
             "or SUREPREP_UPLOAD_IS_OCR=1 in .env). For a binder already created, add a document with OCR to it."),
}

# Retried automatically: statuses meaning "request refused, nothing was done".
# 500/502/504 are NOT retried - CreateBinder/Upload/Submit are not idempotent and
# a retry after a server-side commit would create a duplicate binder or document.
RETRIABLE_HTTP_STATUSES = {429, 503}

_SSN_RE = re.compile(r"\b\d{3}-\d{2}-\d{4}\b|\b\d{9}\b")


def scrub(text: Optional[str]) -> Optional[str]:
    """Mask SSN-like numbers in text that may be echoed back by the API."""
    return _SSN_RE.sub("***-**-****", text) if text else text


def describe(error_code: Optional[str], error_desc: Optional[str], http_status: Optional[int] = None) -> str:
    error_desc = scrub(error_desc)
    code = (str(error_code).strip() if error_code is not None else "") or None
    parts = []
    if code:
        parts.append(f"[{code}]")
    elif http_status:
        parts.append(f"[HTTP {http_status}]")
    parts.append((error_desc or "No error description returned by SurePrep.").strip())
    hint = ERROR_HINTS.get(code or "")
    if hint:
        parts.append(f"-> {hint}")
    return " ".join(parts)

"""
Missing-items chaser (v2.12): what is still missing for ONE binder, so Claude can draft a follow-up for the user to
review - read-only, and nothing is ever sent from here.

Sources:
  * MIReport/GetReport              the binder's Missing Items Report: Category / Subcategory / Message per item
                                    (SurePrep answers error 1138 until the report has been generated)
  * BinderInfo/GetBinderPendingItems open client requests (documents waiting for upload / signature / review)
  * BinderInfo/GetBinderDetails      client name, tax year, owner (to address the follow-up)

The client's email address is not returned by these calls and is not stored by this tool, so the user gives the
recipient. Answers are shown in chat only and never logged.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional

import binder360


@dataclass
class MissingItems:
    binder_id: int
    details: Dict[str, Any] = field(default_factory=dict)
    details_error: Optional[str] = None
    report: List[Dict[str, str]] = field(default_factory=list)
    report_error: Optional[str] = None
    report_not_generated: bool = False
    pending: Dict[str, int] = field(default_factory=dict)
    pending_error: Optional[str] = None

    @property
    def found(self) -> bool:
        return self.details_error is not None or bool(binder360._ci(self.details, "BinderID"))

    @property
    def open_requests(self) -> int:
        return sum(v for k, v in self.pending.items() if k.startswith("client documents"))

    @property
    def anything_missing(self) -> bool:
        return bool(self.report) or self.open_requests > 0


def _rows(data: Any) -> List[Dict[str, str]]:
    seen, rows = set(), []
    for item in data if isinstance(data, list) else []:
        if not isinstance(item, dict):
            continue
        row = {k: str(binder360._ci(item, k) or "").strip() for k in ("Category", "Subcategory", "Message")}
        key = tuple(row.values())
        if any(row.values()) and key not in seen:
            seen.add(key)
            rows.append(row)
    return rows


async def gather(client, binder_id: int) -> MissingItems:
    view = MissingItems(int(binder_id))
    details = await client.get_binder_details(binder_id)
    if details.success:
        data = details.data[0] if isinstance(details.data, list) and details.data else details.data
        view.details = data if isinstance(data, dict) else {}
    else:
        view.details_error = binder360._why(details)

    report = await client.get_mi_report(binder_id)
    if report.success:
        view.report = _rows(report.data)
    elif report.error_code == "1138":
        view.report_not_generated = True
    else:
        view.report_error = binder360._why(report)

    client_id, tax_year = binder360._ci(view.details, "ClientID"), binder360._ci(view.details, "TaxYear")
    if client_id and tax_year:
        pending = await client.get_pending_items(int(tax_year), str(client_id))
        if pending.success:
            view.pending = binder360.pending_counts(pending.data)
        else:
            view.pending_error = binder360._why(pending)
    else:
        view.pending_error = "needs the binder's client ID and tax year from the binder details"
    return view


def render(view: MissingItems) -> List[str]:
    lines = [f"📋 Missing items - binder {view.binder_id} (read live from SurePrep; nothing was changed or sent)", ""]
    if not view.found:
        return lines + [f"❌ SurePrep returned no binder {view.binder_id} in this environment + domain."]
    d = view.details

    def val(name):
        v = binder360._ci(d, name)
        return None if binder360._blank(v) else v

    who = " · ".join(str(x) for x in (val("ClientName"), val("TaxYear") and f"tax year {val('TaxYear')}",
                                       val("BinderType") and f"{val('BinderType')} binder") if x)
    if who:
        lines.append(f"Client: {who}")
    if val("Owner"):
        lines.append(f"Owner: {val('Owner')}" + (f" ({val('OwnerEmail')})" if val("OwnerEmail") else ""))
    if view.details_error:
        lines.append(f"Details not available - {view.details_error}")
    lines.append("")

    lines.append("Missing Items Report")
    if view.report:
        by_category: Dict[str, List[Dict[str, str]]] = {}
        for row in view.report:
            by_category.setdefault(row["Category"] or "Other", []).append(row)
        for category, rows in by_category.items():
            lines.append(f"  {category}")
            for row in rows:
                text = " - ".join(x for x in (row["Subcategory"], row["Message"]) if x)
                lines.append(f"    • {text}")
    elif view.report_not_generated:
        lines.append("  Not generated yet for this binder (SurePrep error 1138) - it is created during verification.")
    elif view.report_error:
        lines.append(f"  not available - {view.report_error}")
    else:
        lines.append("  Nothing is listed as missing.")

    lines.append("Open client requests (this client and tax year)")
    if view.pending_error:
        lines.append(f"  not available - {view.pending_error}")
    else:
        open_items = {k: v for k, v in view.pending.items() if k.startswith("client documents") and v}
        lines.extend([f"  • {v} {k}" for k, v in open_items.items()] or ["  None."])

    lines.append("")
    if view.anything_missing:
        lines.append("✉️ Follow-up: Claude can draft an email to the client listing exactly these items, for you to review. "
                     "The client's email address is not stored by this tool - give it. Nothing is sent automatically.")
    else:
        lines.append("✅ Nothing to chase for this binder right now.")
    return lines

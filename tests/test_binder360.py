"""v2.11 Binder 360: one read-only answer from details, status, states, audit log, pending items and run history."""
import logging
from datetime import datetime, timezone

import httpx

import binder360

DETAILS = {"ClientID": "CL-77", "TaxYear": 2025, "ClientName": "Jane Testclient", "BinderID": 730585, "Status": "In Review",
           "Service": "SPbinder", "BinderType": "1040", "Owner": "Sam Owner", "OwnerEmail": "sam@firm.test",
           "OfficeLocation": "Irvine", "SubmitedOn": "2026-12-01T10:00:00", "ModifiedOn": "2026-12-03T09:00:00",
           "TaxSoftware": "CCH Axcess Tax", "AssignedMembersList": ["Ann Reviewer"], "Pages": 12, "ErrorCode": None,
           "UniqueIdentifier": "UID-77", "CustomField": "", "SubmissionSourceType": "API"}
AUDIT = [
    {"LoginUserName": "api.user", "BinderID": "730585", "Event": "Upload", "EventDescription": "Documents uploaded",
     "SourceIP": "10.1.2.3", "EventTime": "2026-12-01T10:01:00", "EventStatus": "Success", "LoginURL": "https://x"},
    {"LoginUserName": "Ann Reviewer", "BinderID": "730585", "Event": "Status", "EventDescription": "Moved to In Review",
     "SourceIP": "10.1.2.4", "EventTime": "2026-12-03T09:00:00", "EventStatus": "Success", "LoginURL": "https://x"},
]
PENDING = {
    "BinderDetails": [], "UnclearedNotes": [{"ClientID": "CL-77", "NoteType": "Review", "ResultCount": 2, "TotalCount": 2}],
    "UnReviewdTRStamps": [{"ClientID": "CL-77", "ResultCount": 0}], "UnReviewdStickyNotes": [],
    "UnReviewdWorkPapersbyL1": [{"ClientID": "CL-77", "ResultCount": 3}],
    "RequestedDocumentPendingUpload": [{"clientId": "CL-77", "taxYear": 2025, "resultCount": 4, "totalCount": 4}],
}
NOW = datetime(2026, 12, 15, tzinfo=timezone.utc)


def routes(fake_api, details=DETAILS, audit=AUDIT, pending=PENDING, audit_status=200):
    fake_api.routes["/V7/BinderInfo/GetBinderDetails/730585"] = lambda r: httpx.Response(200, json=details)
    fake_api.routes["/V7/Binder/GetStatus"] = lambda r: httpx.Response(
        200, json={"Id": 7, "Name": "In Review", "Date": "2026-12-03T09:00:00.000Z"})
    fake_api.routes["/V7/Binder/GetBindersStatusWithStates"] = lambda r: httpx.Response(
        200, json={"RecordCount": 1, "Binderdetail": [{"Binder_Id": 730585, "status": "In Review",
                                                        "States": [{"State": "CA", "Localities": ["SF"]}, {"State": "NY"}]}]})
    fake_api.routes["/V7/Binder/GetBinderAuditLog"] = lambda r: httpx.Response(audit_status, json=audit)
    fake_api.routes["/V7/BinderInfo/GetBinderPendingItems"] = lambda r: httpx.Response(200, json=pending)


async def test_full_view(settings, make_client, fake_api):
    routes(fake_api)
    history = [{"mode": "create", "run_id": "STAGE-1", "when": "2026-12-01T10:00:05", "status": "SUBMITTED",
                "uploaded": ["a.pdf", "b.pdf"], "additive": 1, "seconds": 8.2}]
    view = await binder360.gather(make_client(), 730585, history)
    text = "\n".join(binder360.render(view, now=NOW))
    assert "Client: Jane Testclient · client ID CL-77 · unique ID UID-77" in text
    assert "Binder: 2025 · 1040 binder · CCH Axcess Tax · SPbinder" in text
    assert "Owner: Sam Owner (sam@firm.test)" in text and "Assigned members: Ann Reviewer" in text
    assert "In Review (status 7)" in text and "last updated" not in text and "days in this status" not in text
    assert "States: CA (SF), NY" in text
    assert "2 entries; latest first (last activity 2026-12-03):" in text
    assert text.index("Moved to In Review") < text.index("Documents uploaded")  # newest first
    assert "10.1.2.3" not in text and "LoginURL" not in text  # IP addresses / login links are not shown
    assert "• 2 uncleared notes" in text and "• 3 workpapers not reviewed at level 1" in text
    assert "• 4 client documents waiting for upload" in text and "tick marks" not in text  # zero counts left out
    assert "created (run STAGE-1) · SUBMITTED · 2 documents uploaded · Additive on · 8.2 s" in text
    assert "4 requests are open with the client" in text
    assert 'open the review wizard for binder 730585' in text
    assert "No recorded activity for 11 days (latest audit entry)" in text
    # pending items asked for the binder's own client + tax year
    body = fake_api.body(fake_api.calls("/GetBinderPendingItems")[0])
    assert body["ClientID"] == "CL-77" and body["TaxYear"] == 2025


async def test_a_refused_section_does_not_hide_the_rest(settings, make_client, fake_api):
    routes(fake_api, audit={"Message": "Forbidden"}, audit_status=403)
    view = await binder360.gather(make_client(), 730585)
    text = "\n".join(binder360.render(view, now=NOW))
    assert "🕑 Audit log\n  not available - not permitted for this API application (HTTP 403)" in text
    assert "Client: Jane Testclient" in text and "uncleared notes" in text


async def test_missing_endpoint_is_reported_not_guessed(settings, make_client, fake_api):
    routes(fake_api)
    del fake_api.routes["/V7/Binder/GetBindersStatusWithStates"]
    view = await binder360.gather(make_client(), 730585)
    text = "\n".join(binder360.render(view, now=NOW))
    assert "States:" not in text and "In Review" in text


async def test_unknown_binder(settings, make_client, fake_api):
    empty = {k: None for k in DETAILS} | {"BinderID": 0, "TaxYear": 0}
    routes(fake_api, details=empty)
    view = await binder360.gather(make_client(), 730585)
    text = "\n".join(binder360.render(view, now=NOW))
    assert "SurePrep returned no binder 730585 in this environment + domain" in text
    assert not fake_api.calls("/GetBinderPendingItems")  # no client ID -> no pending call


async def test_body_error_from_details(settings, make_client, fake_api):
    routes(fake_api, details={"ErrorCode": "1147", "ErrorDesc": "Binder deleted"})
    view = await binder360.gather(make_client(), 730585)
    text = "\n".join(binder360.render(view, now=NOW))
    assert "📄 Details\n  not available - " in text and "1147" in text


async def test_nothing_pending_and_not_from_this_tool(settings, make_client, fake_api):
    routes(fake_api, pending={"UnclearedNotes": [], "RequestedDocumentPendingUpload": []},
           audit=[{"Event": "Add Documents", "EventTime": "2026-12-14T09:00:00"}])
    fake_api.routes["/V7/Binder/GetStatus"] = lambda r: httpx.Response(200, json={"Id": 2, "Name": "Processing",
                                                                                 "Date": "2026-12-14T09:00:00.000Z"})
    view = await binder360.gather(make_client(), 730585)
    text = "\n".join(binder360.render(view, now=NOW))
    assert "Nothing pending." in text
    assert "Not in this tool's run history" in text
    assert 'add these documents to binder 730585' in text  # neutral next step when nothing stands out


async def test_bodies_are_never_logged(settings, make_client, fake_api, caplog):
    routes(fake_api)
    with caplog.at_level(logging.DEBUG):
        await binder360.gather(make_client(), 730585)
    logged = caplog.text
    assert "Jane Testclient" not in logged and "sam@firm.test" not in logged and "10.1.2.3" not in logged


async def test_processor_history_for_a_binder(tmp_path, settings, make_client, fake_api):
    from processor import BinderProcessor, RunReport
    proc = BinderProcessor(make_client(), settings)
    report = RunReport("STAGE-1", "manual", settings.label, None, "2026-12-01T10:00:00")
    from processor import BinderOutcome
    report.outcomes.append(BinderOutcome(1, "LOC1", "U1", status="SUBMITTED", binder_id=730585, uploaded=["a.pdf"]))
    report.finished = "2026-12-01T10:00:09"
    proc._append_history(report)
    history = proc.binder_history(730585)
    assert len(history) == 1 and history[0]["run_id"] == "STAGE-1" and history[0]["when"] == "2026-12-01T10:00:09"


async def test_tool_by_locator_and_gate(tmp_path, monkeypatch, fake_api):
    import sys

    from test_manual_archive import load
    from processor import BinderOutcome, RunReport

    srv = load(tmp_path, monkeypatch, fake_api)
    try:
        assert "environment" in (await srv.call_tool("get_binder_360", {"Binder_Id": 730585}))[0].text.lower()  # gated
        routes(fake_api)
        await srv.call_tool("select_environment", {"environment": "Stage"})
        report = RunReport("STAGE-9", "manual", srv.settings.label, None, "2026-12-01T10:00:00")
        report.outcomes.append(BinderOutcome(1, "LOC360", "U1", status="SUBMITTED", binder_id=730585, uploaded=["a.pdf"]))
        report.finished = "2026-12-01T10:00:09"
        srv.processor._append_history(report)
        reply = (await srv.call_tool("get_binder_360", {"Locator_No": "loc360"}))[0].text
        assert "Binder 360 - binder 730585" in reply and "created (run STAGE-9)" in reply
        assert "Jane Testclient" not in (tmp_path / "logs" / "sureprep_mcp_v7.log").read_text(encoding="utf-8")
        assert "No binder for Locator_No 'NOPE'" in (await srv.call_tool("get_binder_360", {"Locator_No": "NOPE"}))[0].text
        assert "Which binder" in (await srv.call_tool("get_binder_360", {}))[0].text
    finally:
        sys.modules.pop("mcp_server", None)


def test_blank_members_are_not_shown():
    lines = binder360._detail_lines({"ClientName": "X", "AssignedMembersList": ["", None, "  "]})
    assert not any(line.startswith("Assigned members") for line in lines)


def test_recent_activity_is_not_called_stuck():
    view = binder360.Binder360(1)
    view.audit = binder360.Section([{"EventTime": "2026-12-14T09:00:00", "Event": "Add Documents"}])
    view.status = binder360.Section({"status": "In Verification", "date": "2026-11-01T00:00:00Z"})  # old date ignored
    assert not any("No recorded activity" in s for s in binder360.next_steps(view, now=NOW))


def test_verified_without_firm_status_points_to_review():
    view = binder360.Binder360(730797)
    view.audit = binder360.Section([{"EventTime": "2026-11-20T09:00:00", "Event": "Verification"}])
    view.status = binder360.Section({"status": "Completed by SurePrep - no firm status set yet", "status_id": 0})
    steps = binder360.next_steps(view, now=NOW)
    assert any("finished verification" in s and "review wizard for binder 730797" in s for s in steps)
    assert not any("No recorded activity" in s for s in steps)  # waiting on the firm, not stuck at SurePrep

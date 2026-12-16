"""v2.12 missing-items chaser: Missing Items Report + open client requests for one binder, read-only, never sends."""
import logging

import httpx

import missing_items

DETAILS = {"BinderID": 730585, "ClientID": "CL-77", "TaxYear": 2025, "ClientName": "Jane Testclient", "BinderType": "1040",
           "Owner": "Sam Owner", "OwnerEmail": "sam@firm.test"}
REPORT = [
    {"Category": "Income", "Subcategory": "W-2", "Message": "W-2 from Acme Corp not received", "TaxSoftwarePath": "x"},
    {"Category": "Income", "Subcategory": "1099-INT", "Message": "1099-INT from First Bank", "TaxSoftwarePath": "y"},
    {"Category": "Income", "Subcategory": "W-2", "Message": "W-2 from Acme Corp not received", "TaxSoftwarePath": "x"},  # dup
    {"Category": "Deductions", "Subcategory": "", "Message": "Property tax statement", "TaxSoftwarePath": ""},
]


def routes(fake_api, report=REPORT, report_status=200, pending_upload=2):
    fake_api.routes["/V7/BinderInfo/GetBinderDetails/730585"] = lambda r: httpx.Response(200, json=DETAILS)
    fake_api.routes["/V7/MIReport/GetReport"] = lambda r: httpx.Response(report_status, json=report)
    fake_api.routes["/V7/BinderInfo/GetBinderPendingItems"] = lambda r: httpx.Response(
        200, json={"RequestedDocumentPendingUpload": [{"resultCount": pending_upload}], "UnclearedNotes": [{"ResultCount": 9}]})


async def test_lists_items_grouped_and_deduplicated(settings, make_client, fake_api):
    routes(fake_api)
    view = await missing_items.gather(make_client(), 730585)
    text = "\n".join(missing_items.render(view))
    assert "Client: Jane Testclient · tax year 2025 · 1040 binder" in text
    assert text.count("W-2 from Acme Corp not received") == 1
    assert "  Income\n    • W-2 - W-2 from Acme Corp not received\n    • 1099-INT - 1099-INT from First Bank" in text
    assert "  Deductions\n    • Property tax statement" in text
    assert "• 2 client documents waiting for upload" in text and "uncleared" not in text  # only client requests here
    assert "Nothing is sent automatically" in text and "email address is not stored" in text
    body = fake_api.body(fake_api.calls("/MIReport/GetReport")[0])
    assert body == {"Binder_Id": 730585}


async def test_report_not_generated_yet(settings, make_client, fake_api):
    routes(fake_api, report={"ErrorCode": "1138", "ErrorDesc": "Missing Items Report is not Generated"}, report_status=400,
           pending_upload=0)
    view = await missing_items.gather(make_client(), 730585)
    text = "\n".join(missing_items.render(view))
    assert "Not generated yet for this binder (SurePrep error 1138)" in text
    assert "✅ Nothing to chase for this binder right now." in text


async def test_report_error_200_body_and_nothing_missing(settings, make_client, fake_api):
    routes(fake_api, report=[], pending_upload=0)
    view = await missing_items.gather(make_client(), 730585)
    text = "\n".join(missing_items.render(view))
    assert "Nothing is listed as missing." in text and "Nothing to chase" in text


async def test_unknown_binder(settings, make_client, fake_api):
    fake_api.routes["/V7/BinderInfo/GetBinderDetails/730585"] = lambda r: httpx.Response(200, json={"BinderID": 0})
    fake_api.routes["/V7/MIReport/GetReport"] = lambda r: httpx.Response(401)
    view = await missing_items.gather(make_client(), 730585)
    assert "returned no binder 730585" in "\n".join(missing_items.render(view))


async def test_never_logged(settings, make_client, fake_api, caplog):
    routes(fake_api)
    with caplog.at_level(logging.DEBUG):
        await missing_items.gather(make_client(), 730585)
    assert "Acme" not in caplog.text and "Jane Testclient" not in caplog.text


async def test_tool_level(tmp_path, monkeypatch, fake_api):
    import sys

    from test_manual_archive import load

    srv = load(tmp_path, monkeypatch, fake_api)
    try:
        routes(fake_api)
        await srv.call_tool("select_environment", {"environment": "Stage"})
        reply = (await srv.call_tool("get_missing_items", {"Binder_Id": 730585}))[0].text
        assert "Missing items - binder 730585" in reply and "1099-INT from First Bank" in reply
        assert "Which binder" in (await srv.call_tool("get_missing_items", {}))[0].text
        assert "is not a binder ID" in (await srv.call_tool("get_missing_items", {"Binder_Id": "abc"}))[0].text
    finally:
        sys.modules.pop("mcp_server", None)

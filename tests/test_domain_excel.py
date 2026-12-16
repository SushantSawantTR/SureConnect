"""Domain-specific bulk Excel: lookups, drop-downs, names -> IDs, wrong-domain guard. Numeric files unchanged."""
import importlib
import sys

import httpx
from openpyxl import Workbook, load_workbook

import credentials
import excel_io
import lookups
from credential_prompt import PromptResult
from processor import BinderProcessor

SERVICE_TYPES = [{"Id": 1, "Name": "SPbinder"}, {"Id": 5, "Name": "Outsource Offshore"}, {"Id": 14, "Name": "Leadsheet for SPbinder"}]
OFFICES = [{"Id": 21741, "Name": "Irvine"}, {"Id": 21742, "Name": "San Francisco"}]
TEMPLATES = [
    {"TaxSoftware": "GoSystem Tax RS", "TaxSoftwareId": 1, "TaxYear": 2025, "BinderType": "1041", "BinderTypeId": 3,
     "Error": None, "ErrorCode": 0, "Id": 41947082, "Name": "1041 - SurePrep Predefined"},
    {"TaxSoftware": "CCH Axcess Tax", "TaxSoftwareId": 2, "TaxYear": 2025, "BinderType": "1040", "BinderTypeId": 1,
     "Error": None, "ErrorCode": 0, "Id": 41947001, "Name": "1040 - SurePrep PredefinedTest"},
    {"TaxSoftware": "CCH Axcess Tax", "TaxSoftwareId": 2, "TaxYear": 2024, "BinderType": "1040", "BinderTypeId": 1,
     "Error": "Template inactive", "ErrorCode": 1201, "Id": 41940000, "Name": "Old"},
]
GST = "GoSystem Tax RS-2025-1041 - SurePrep Predefined"
CCH = "CCH Axcess Tax-2025-1040 - SurePrep PredefinedTest"
HEADERS = ["unique_Identifier", "email", "locator_No", "service_Type_ID", "template_ID", "office_Location_ID", "BinderTypeId"]


def add_lookups(fake_api, templates=TEMPLATES):
    fake_api.routes["/V7/Lookup/ServiceTypes"] = lambda r: httpx.Response(200, json=SERVICE_TYPES)
    fake_api.routes["/V7/Lookup/OfficeLocations"] = lambda r: httpx.Response(200, json=OFFICES)
    fake_api.routes["/V7/Lookup/BinderTemplateList"] = lambda r: httpx.Response(200, json=templates)


def make_folder(tmp_path, rows, docs, info=None):
    folder = tmp_path / "drop"
    folder.mkdir(exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.append(HEADERS)
    for r in rows:
        ws.append(r)
    if info:
        meta = wb.create_sheet(excel_io.INFO_SHEET)
        for k, v in info.items():
            meta.append([k, v])
        meta.sheet_state = "veryHidden"
    wb.save(folder / "Bulk Binder Creation.xlsx")
    for name in docs:
        (folder / name).write_bytes(b"%PDF-1.4")
    return folder


# ------------------------------------------------------------------ parsing
def test_parsing_labels_sorting_and_skipping():
    templates, skipped = lookups.parse_templates(TEMPLATES)
    assert [t.label for t in templates] == [CCH, GST]  # by tax software, newest year, name
    assert skipped == 1  # the entry with an error code is left out
    assert templates[1].id == 41947082 and templates[1].binder_type_id == 3
    # lower-case keys (Stage-style) and a wrapper object are accepted
    services, _ = lookups.parse_simple({"items": [{"id": 9, "name": "TaxCaddy Gather"}]})
    assert services[0].label == "TaxCaddy Gather" and services[0].id == 9


def test_duplicate_labels_get_their_id():
    dupes = [{"TaxSoftware": "X", "TaxYear": 2025, "Name": "Same", "Id": 1, "ErrorCode": 0},
             {"TaxSoftware": "X", "TaxYear": 2025, "Name": "Same", "Id": 2, "ErrorCode": 0}]
    templates, _ = lookups.parse_templates(dupes)
    assert {t.label for t in templates} == {"X-2025-Same [1]", "X-2025-Same [2]"}


# ------------------------------------------------------------------ workbook
async def test_domain_workbook_has_dropdowns_lists_and_stamp(tmp_path, settings, make_client, fake_api):
    add_lookups(fake_api)
    lists, error = await lookups.fetch_domain_lists(make_client(), settings)
    assert error is None and lists.counts() == "3 service types, 2 office locations, 2 templates"
    path = excel_io.write_domain_template(tmp_path / "t.xlsx", lists, {"scope": "stage-additive-01", "label": "STAGE / ADDITIVE-01"})
    wb = load_workbook(path)
    assert wb.sheetnames[0] == "Sheet1"
    assert wb["Lists"].sheet_state == "hidden" and wb[excel_io.INFO_SHEET].sheet_state == "veryHidden"
    formulas = {dv.formula1: str(dv.sqref) for dv in wb["Sheet1"].data_validations.dataValidation}
    assert formulas["=SP_ServiceTypes"].startswith("D2") and formulas["=SP_Templates"].startswith("E2")
    assert formulas["=SP_OfficeLocations"].startswith("F2") and '"0,1"' in formulas
    assert wb.defined_names["SP_Templates"].attr_text == "Lists!$G$2:$G$3"
    lists_ws = wb["Lists"]
    assert [lists_ws.cell(row=r, column=7).value for r in (2, 3)] == [CCH, GST]
    assert lists_ws.cell(row=3, column=8).value == 41947082
    assert excel_io.read_file_info(path)["scope"] == "stage-additive-01"
    assert "Is7216ConsentReceived" not in [c.value for c in wb["Sheet1"][1]]
    assert [f.url.path for f in fake_api.requests if "Lookup" in f.url.path] == [
        "/V7/Lookup/ServiceTypes", "/V7/Lookup/OfficeLocations", "/V7/Lookup/BinderTemplateList"]


# ------------------------------------------------------------------ names -> IDs
async def test_names_are_resolved_and_binder_type_filled(tmp_path, settings, make_client, fake_api):
    add_lookups(fake_api)
    folder = make_folder(tmp_path, [["U1", "a@b.com", "LOC1", "outsource offshore", GST, "Irvine", None],
                                    ["U2", "a@b.com", "LOC2", 5, 41947001, 21742, None]], ["LOC1_W2.pdf", "LOC2_W2.pdf"])
    processor = BinderProcessor(make_client(), settings)
    report = await processor.validate(folder / "Bulk Binder Creation.xlsx", folder)
    assert [o.status for o in report.outcomes] == ["READY", "READY"]
    assert "template 'GoSystem Tax RS-2025-1041 - SurePrep Predefined' → 41947082" in report.outcomes[0].line()
    assert "BinderTypeId 3 (from the template)" in report.outcomes[0].line()
    assert report.outcomes[1].resolved == []  # numeric row untouched

    run = await processor.run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "manual", archive=False)
    bodies = [fake_api.body(r) for r in fake_api.calls("/Binder/CreateBinder")]
    assert bodies[0]["Service_Type_Id"] == 5 and bodies[0]["Template_Id"] == 41947082
    assert bodies[0]["Office_Location_Id"] == 21741 and bodies[0]["BinderTypeId"] == 3
    assert bodies[1]["Template_Id"] == 41947001 and "BinderTypeId" not in bodies[1]  # numeric row: no auto-fill
    assert run.submitted == 2


async def test_unknown_name_is_invalid_with_suggestion_and_nothing_sent(tmp_path, settings, make_client, fake_api):
    add_lookups(fake_api)
    folder = make_folder(tmp_path, [["U1", "a@b.com", "LOC1", "SPbinder", GST, "Irvin", None]], ["LOC1_W2.pdf"])
    report = await BinderProcessor(make_client(), settings).validate(folder / "Bulk Binder Creation.xlsx", folder)
    outcome = report.outcomes[0]
    assert outcome.status == "INVALID"
    assert "'Irvin' is not an office location" in outcome.error and "'Irvine'" in outcome.error
    assert "required" not in outcome.error  # reported once, not again as "Office_Location_Id is required"
    assert not fake_api.calls("/Binder/CreateBinder")


async def test_numeric_file_makes_no_lookup_call(tmp_path, settings, make_client, fake_api):
    folder = make_folder(tmp_path, [["U1", "a@b.com", "LOC1", 3, 577872, 2456, None]], ["LOC1_W2.pdf"])
    processor = BinderProcessor(make_client(), settings)
    report = await processor.validate(folder / "Bulk Binder Creation.xlsx", folder)
    # v2.11: the only calls are the domain checks (read-only, cached) - never the name lists.
    names = ("/Lookup/ServiceTypes", "/Lookup/OfficeLocations", "/Lookup/BinderTemplateList")
    assert report.outcomes[0].status == "READY"
    assert not [r for r in fake_api.requests if r.url.path.endswith(names)]
    await processor.run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "manual", archive=False)
    assert not [r for r in fake_api.requests if r.url.path.endswith(names)]


async def test_file_for_another_domain_is_refused_untouched(tmp_path, settings, make_client, fake_api):
    add_lookups(fake_api)
    folder = make_folder(tmp_path, [["U1", "a@b.com", "LOC1", "SPbinder", GST, "Irvine", None]], ["LOC1_W2.pdf"],
                         info={"scope": "prod-additive-01", "label": "PROD / ADDITIVE-01"})
    processor = BinderProcessor(make_client(), settings)  # logged in to STAGE (no domain)
    report = await processor.validate(folder / "Bulk Binder Creation.xlsx", folder)
    assert "made for PROD / ADDITIVE-01" in report.fatal_error
    run = await processor.run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "automation", archive=True)
    assert "made for PROD / ADDITIVE-01" in run.fatal_error and "left in place" in run.fatal_error
    assert (folder / "Bulk Binder Creation.xlsx").exists() and not (folder / "Archive").exists()
    assert fake_api.requests == []


async def test_lookup_failure_stops_before_anything_is_claimed(tmp_path, settings, make_client, fake_api):
    add_lookups(fake_api)
    fake_api.routes["/V7/Lookup/OfficeLocations"] = lambda r: httpx.Response(500, json={"Message": "boom"})
    folder = make_folder(tmp_path, [["U1", "a@b.com", "LOC1", "SPbinder", GST, "Irvine", None]], ["LOC1_W2.pdf"])
    run = await BinderProcessor(make_client(), settings).run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "automation", archive=True)
    assert "could not be read from SurePrep" in run.fatal_error and not run.consumed
    assert (folder / "Bulk Binder Creation.xlsx").exists() and not fake_api.calls("/Binder/CreateBinder")


async def test_retry_workbook_carries_ids(tmp_path, settings, make_client, fake_api):
    add_lookups(fake_api)
    fake_api.routes["/V7/Binder/SubmitBinder"] = lambda r: httpx.Response(400, json={"BinderID": 0, "ErrorCode": "1107", "ErrorDesc": "OCR"})
    folder = make_folder(tmp_path, [["U1", "a@b.com", "LOC1", "SPbinder", GST, "Irvine", None]], ["LOC1_W2.pdf"])
    run = await BinderProcessor(make_client(), settings).run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "automation", archive=True)
    headers, rows = excel_io.read_rows(__import__("pathlib").Path(run.retry_file))
    record = rows[0][1]
    assert record["template_ID"] == 41947082 and record["office_Location_ID"] == 21741 and record["Binder_Id"]


# ------------------------------------------------------------------ MCP tool
async def test_create_domain_excel_tool(tmp_path, monkeypatch, fake_api):
    from test_credentials_popup import FakeKeyring, Window

    monkeypatch.setenv("SUREPREP_LOG_DIR", str(tmp_path / "logs"))
    monkeypatch.setattr(credentials, "_keyring", lambda: FakeKeyring())
    sys.modules.pop("mcp_server", None)
    srv = importlib.import_module("mcp_server")
    monkeypatch.setattr(srv, "STATE_FILE", tmp_path / "state.json")
    srv.client._transport = httpx.MockTransport(fake_api.handler)
    srv.credential_prompt_fn = Window([PromptResult("id", "s", "Additive-01", False)])
    add_lookups(fake_api)
    folder = tmp_path / "drop"
    folder.mkdir()

    gated = (await srv.call_tool("create_domain_excel", {"destination_folder": str(folder)}))[0].text
    assert "No SurePrep environment is selected" in gated  # needs a login first
    await srv.call_tool("select_environment", {"environment": "Prod", "domain": "Additive-01"})
    reply = (await srv.call_tool("create_domain_excel", {"destination_folder": str(folder)}))[0].text
    assert "3 service types, 2 office locations, 2 templates" in reply
    first = folder / "Bulk Binder Creation - PROD ADDITIVE-01 - template.xlsx"
    assert first.exists() and excel_io.read_file_info(first)["scope"] == "prod-additive-01"
    await srv.call_tool("create_domain_excel", {"destination_folder": str(folder)})
    assert (folder / "Bulk Binder Creation - PROD ADDITIVE-01 - template (2).xlsx").exists()  # never overwrites
    assert not fake_api.calls("/Binder/CreateBinder")
    sys.modules.pop("mcp_server", None)


async def test_domain_excel_goes_to_downloads_not_the_drop_folder(tmp_path, monkeypatch, fake_api):
    from test_credentials_popup import FakeKeyring, Window

    monkeypatch.setenv("SUREPREP_LOG_DIR", str(tmp_path / "logs"))
    monkeypatch.setenv("SUREPREP_DOWNLOAD_DIR", str(tmp_path / "Downloads"))
    monkeypatch.setattr(credentials, "_keyring", lambda: FakeKeyring())
    sys.modules.pop("mcp_server", None)
    srv = importlib.import_module("mcp_server")
    monkeypatch.setattr(srv, "STATE_FILE", tmp_path / "state.json")
    srv.client._transport = httpx.MockTransport(fake_api.handler)
    srv.credential_prompt_fn = Window([PromptResult("id", "s", "Additive-01", False)])
    add_lookups(fake_api)
    drop = tmp_path / "drop"
    drop.mkdir()
    await srv.call_tool("set_folder_path", {"folder_path": str(drop)})
    await srv.call_tool("select_environment", {"environment": "Prod", "domain": "Additive-01"})
    reply = (await srv.call_tool("create_domain_excel", {}))[0].text
    assert "downloaded to" in reply and str(drop) in reply  # tells the user where to drop it afterwards
    assert (tmp_path / "Downloads" / "Bulk Binder Creation - PROD ADDITIVE-01 - template.xlsx").exists()
    assert list(drop.iterdir()) == []  # nothing written into the watched drop folder
    sys.modules.pop("mcp_server", None)

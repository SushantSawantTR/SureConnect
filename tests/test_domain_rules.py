"""v2.11 automatic domain checks: custom field, 7216 consent and Additive read from SurePrep and applied in the dry run."""
import httpx
from openpyxl import Workbook, load_workbook

import domain_rules
import excel_io
import lookups
from processor import BinderProcessor

HEADERS = ["unique_Identifier", "email", "locator_No", "service_Type_ID", "template_ID", "office_Location_ID",
           "custom_Field", "IsProcessedByAdditive"]


def rules_routes(fake_api, custom=True, name="Project", consent=True, additive=True):
    fake_api.routes["/V7/Lookup/CustomFieldEnabled"] = lambda r: httpx.Response(
        200, json={"IsCustomFieldEnabled": custom, "CustomFieldName": name if custom else ""})
    fake_api.routes["/V7/Lookup/7216ConsentEnabled"] = lambda r: httpx.Response(200, json={"Is7216ConsentEnabled": consent})
    fake_api.routes["/V7/Lookup/AdminSettings"] = lambda r: httpx.Response(200, json={"IsAdditiveEnabled": additive})


def make_folder(tmp_path, rows, headers=HEADERS):
    folder = tmp_path / "drop"
    folder.mkdir(exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.append(headers)
    for r in rows:
        ws.append(r)
    wb.save(folder / "Bulk Binder Creation.xlsx")
    for r in rows:
        (folder / f"{r[2]}_W2.pdf").write_bytes(b"%PDF-1.4")
    return folder


def row(loc, service=1, custom=None, additive=None):
    return [f"UID-{loc}", "a@b.com", loc, service, 41947001, 21741, custom, additive]


def by_locator(report):
    return {o.locator_no: o for o in report.outcomes}


async def test_custom_field_required_when_domain_turns_it_on(tmp_path, settings, make_client, fake_api):
    rules_routes(fake_api, custom=True, name="Project")
    folder = make_folder(tmp_path, [row("AAA1"), row("BBB2", custom="P-100")])
    report = await BinderProcessor(make_client(), settings).validate(folder / "Bulk Binder Creation.xlsx", folder)
    out = by_locator(report)
    assert out["AAA1"].status == "INVALID"
    assert "custom field 'Project'" in out["AAA1"].error and "1094" in out["AAA1"].error
    assert out["BBB2"].status == "READY"
    assert report.notes[0].startswith("Domain checks (read from SurePrep): custom field 'Project' required")


async def test_7216_off_blocks_service_types_3_and_5_only(tmp_path, settings, make_client, fake_api):
    rules_routes(fake_api, custom=False, consent=False)
    folder = make_folder(tmp_path, [row("AAA1", service=3), row("BBB2", service=5), row("CCC3", service=2)])
    report = await BinderProcessor(make_client(), settings).validate(folder / "Bulk Binder Creation.xlsx", folder)
    out = by_locator(report)
    assert out["AAA1"].status == "INVALID" and "1339" in out["AAA1"].error and "SCANverify 1040" in out["AAA1"].error
    assert out["BBB2"].status == "INVALID" and "Outsource Offshore" in out["BBB2"].error
    assert out["CCC3"].status == "READY"


async def test_additive_off_is_only_a_warning(tmp_path, settings, make_client, fake_api):
    rules_routes(fake_api, custom=False, additive=False)
    folder = make_folder(tmp_path, [row("AAA1", additive=1), row("BBB2", additive=0)])
    report = await BinderProcessor(make_client(), settings).validate(folder / "Bulk Binder Creation.xlsx", folder)
    out = by_locator(report)
    assert out["AAA1"].status == "READY" and any("Additive is turned off" in w for w in out["AAA1"].warnings)
    assert out["BBB2"].status == "READY" and not any("Additive" in w for w in out["BBB2"].warnings)


async def test_no_answer_means_no_checks_and_no_note(tmp_path, settings, make_client, fake_api):
    # The fake API has no Lookup routes (404) - like an older API release: nothing is blocked, nothing is said.
    folder = make_folder(tmp_path, [row("AAA1")])
    report = await BinderProcessor(make_client(), settings).validate(folder / "Bulk Binder Creation.xlsx", folder)
    assert by_locator(report)["AAA1"].status == "READY"
    assert not any(n.startswith("Domain checks") for n in report.notes)


async def test_partial_answer_checks_what_was_returned(tmp_path, settings, make_client, fake_api):
    fake_api.routes["/V7/Lookup/CustomFieldEnabled"] = lambda r: httpx.Response(200, json={"IsCustomFieldEnabled": True,
                                                                                           "CustomFieldName": ""})
    folder = make_folder(tmp_path, [row("AAA1")])
    report = await BinderProcessor(make_client(), settings).validate(folder / "Bulk Binder Creation.xlsx", folder)
    assert by_locator(report)["AAA1"].status == "INVALID"
    assert "not available: 7216 consent, Additive setting" in report.notes[0]


async def test_add_rows_are_never_checked(tmp_path, settings, make_client, fake_api):
    rules_routes(fake_api, custom=True)
    headers = ["locator_No", "Binder_Id", "IsProcessedByAdditive"]
    folder = tmp_path / "drop"
    folder.mkdir()
    wb = Workbook()
    wb.active.append(headers)
    wb.active.append(["AAA1", 730585, 0])
    wb.save(folder / "Bulk Binder Creation.xlsx")
    (folder / "AAA1_K1.pdf").write_bytes(b"%PDF-1.4")
    report = await BinderProcessor(make_client(), settings).validate(folder / "Bulk Binder Creation.xlsx", folder)
    out = report.outcomes[0]
    assert out.mode == "add" and out.status == "READY"


async def test_switched_off_makes_no_lookup_calls(tmp_path, settings, make_client, fake_api):
    rules_routes(fake_api, custom=True)
    settings.domain_rules_enabled = False
    folder = make_folder(tmp_path, [row("AAA1")])
    report = await BinderProcessor(make_client(), settings).validate(folder / "Bulk Binder Creation.xlsx", folder)
    assert by_locator(report)["AAA1"].status == "READY"
    assert not fake_api.calls("/Lookup/CustomFieldEnabled")


async def test_answers_are_cached_per_environment_and_domain(tmp_path, settings, make_client, fake_api):
    rules_routes(fake_api, custom=True)
    folder = make_folder(tmp_path, [row("AAA1", custom="X")])
    proc = BinderProcessor(make_client(), settings)
    await proc.validate(folder / "Bulk Binder Creation.xlsx", folder)
    await proc.validate(folder / "Bulk Binder Creation.xlsx", folder)
    assert len(fake_api.calls("/Lookup/CustomFieldEnabled")) == 1
    # another domain asks again, and never reuses the first domain's answers
    settings.apply_environment(settings.profiles["stage"], "OTHER-01")
    await proc.validate(folder / "Bulk Binder Creation.xlsx", folder)
    assert len(fake_api.calls("/Lookup/CustomFieldEnabled")) == 2


async def test_run_never_creates_a_row_the_domain_would_reject(tmp_path, settings, make_client, fake_api):
    rules_routes(fake_api, custom=True)
    folder = make_folder(tmp_path, [row("AAA1"), row("BBB2", custom="P-1")])
    proc = BinderProcessor(make_client(), settings)
    report = await proc.run_bulk(folder / "Bulk Binder Creation.xlsx", folder, trigger="manual", archive=False)
    creates = fake_api.calls("/Binder/CreateBinder")
    assert len(creates) == 1 and fake_api.body(creates[0])["Locator_No"] == "BBB2"
    assert any(n.startswith("Domain checks") for n in report.notes)


async def test_domain_excel_marks_custom_field_required(tmp_path, settings, make_client, fake_api):
    fake_api.routes["/V7/Lookup/ServiceTypes"] = lambda r: httpx.Response(200, json=[{"Id": 1, "Name": "SPbinder"}])
    fake_api.routes["/V7/Lookup/OfficeLocations"] = lambda r: httpx.Response(200, json=[{"Id": 21741, "Name": "Irvine"}])
    fake_api.routes["/V7/Lookup/BinderTemplateList"] = lambda r: httpx.Response(200, json=[
        {"TaxSoftware": "CCH", "TaxYear": 2025, "BinderType": "1040", "BinderTypeId": 1, "ErrorCode": 0, "Id": 1, "Name": "T"}])
    rules_routes(fake_api, custom=True, name="Project")
    client = make_client()
    lists, _ = await lookups.fetch_domain_lists(client, settings)
    rules = await domain_rules.get_rules(client, settings)
    path = excel_io.write_domain_template(tmp_path / "t.xlsx", lists, {"scope": settings.scope, "label": "STAGE"}, rules=rules)
    ws = load_workbook(path)["Sheet1"]
    headers = [c.value for c in ws[1]]
    cell = ws.cell(row=1, column=headers.index("custom_Field") + 1)
    assert cell.fill.fgColor.rgb.endswith("C00000")
    assert "custom field 'Project'" in cell.comment.text
    guide = [r[0].value for r in load_workbook(path)["How to use"].iter_rows()]
    assert any(str(v).strip().startswith("Domain checks") for v in guide if v)


def test_summary_wording():
    r = domain_rules.DomainRules("stage", custom_field_enabled=False, consent_7216_enabled=True, additive_enabled=False)
    assert r.summary() == "Domain checks (read from SurePrep): no custom field · 7216 consent on · Additive off"


async def test_domain_excel_tool_reports_the_checks(tmp_path, monkeypatch, fake_api):
    import sys

    from test_manual_archive import load

    srv = load(tmp_path, monkeypatch, fake_api)
    try:
        fake_api.routes["/V7/Lookup/ServiceTypes"] = lambda r: httpx.Response(200, json=[{"Id": 1, "Name": "SPbinder"}])
        fake_api.routes["/V7/Lookup/OfficeLocations"] = lambda r: httpx.Response(200, json=[{"Id": 2, "Name": "Irvine"}])
        fake_api.routes["/V7/Lookup/BinderTemplateList"] = lambda r: httpx.Response(200, json=[
            {"TaxSoftware": "CCH", "TaxYear": 2025, "BinderType": "1040", "BinderTypeId": 1, "ErrorCode": 0, "Id": 1, "Name": "T"}])
        rules_routes(fake_api, custom=True, name="Project", consent=True, additive=False)
        await srv.call_tool("select_environment", {"environment": "Stage"})
        reply = (await srv.call_tool("create_domain_excel", {"destination_folder": str(tmp_path)}))[0].text
        assert "🔎 Domain checks (read from SurePrep): custom field 'Project' required · 7216 consent on · Additive off." in reply
        assert "custom_Field column is marked as required" in reply
    finally:
        sys.modules.pop("mcp_server", None)

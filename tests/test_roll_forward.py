"""v2.16 Season roll-forward: pre-filled next-year Excel from SurePrep + this tool's archive; creates nothing."""
import json
import sys

import httpx
from openpyxl import Workbook, load_workbook

import roll_forward
from test_domain_excel import OFFICES, SERVICE_TYPES

T25 = {"TaxSoftware": "CCH Axcess Tax", "TaxYear": 2025, "BinderType": "1040", "BinderTypeId": 1, "ErrorCode": 0,
       "Id": 41947001, "Name": "1040 - Firm Standard"}
T26 = dict(T25, TaxYear=2026, Id=52000001)
T26_OTHER = dict(T25, TaxYear=2026, Id=52000002, Name="1040 - Short")
TEMPLATES = [T25, T26, T26_OTHER]


def binder(bid, client, btype="1040", software="CCH Axcess Tax", **extra):
    row = {"BinderID": bid, "ClientID": client, "TaxYear": 2025, "BinderType": btype, "TaxSoftware": software,
           "Service": "SPbinder", "OfficeLocation": "Irvine", "UniqueIdentifier": f"U-{client}", "OwnerEmail": "o@firm.test",
           "Status": "", "ClientName": "Doe, Jane"}
    row.update(extra)
    return row


YEAR_2025 = [binder(1001, "A1"), binder(999, "A1"), binder(1002, "B2", btype="1041", software="GoSystem Tax RS"),
             binder(1003, "C3"), binder(1004, "D4", Status="Deleted"), binder(1005, "E5", OfficeLocation="Nowhere")]
YEAR_2026 = [dict(binder(2003, "C3"), TaxYear=2026)]


def routes(fake_api):
    fake_api.routes["/V7/Lookup/ServiceTypes"] = lambda r: httpx.Response(200, json=SERVICE_TYPES)
    fake_api.routes["/V7/Lookup/OfficeLocations"] = lambda r: httpx.Response(200, json=OFFICES)
    fake_api.routes["/V7/Lookup/BinderTemplateList"] = lambda r: httpx.Response(200, json=TEMPLATES)

    def listing(r):
        body = json.loads(r.content)
        assert body["ClientID"] == ["0"] and body["PageSize"] == 500
        return httpx.Response(200, json={2025: YEAR_2025, 2026: YEAR_2026}.get(body["TaxYear"], []))
    fake_api.routes["/V7/BinderInfo/GetBinderDetails"] = listing


def archive(srv, tmp_path):
    folder = tmp_path / "Archive" / "run1"
    folder.mkdir(parents=True)
    wb = Workbook()
    wb.active.append(["unique_Identifier", "email", "locator_No", "service_Type_ID", "template_ID", "office_Location_ID",
                      "first_Name", "taxPayer_SSN", "binder_Id"])
    wb.active.append(["U-A1", "a1@client.test", "A1", 1, 41947001, 21741, "Jane", "123-45-6789", 1001])
    wb.save(folder / "Bulk Binder Creation.xlsx")
    record = {"run_id": "R1", "env": "stage", "domain": srv.settings.domain or "", "dry_run": False,
              "archive_dir": str(folder), "binders": [{"locator_no": "A1", "binder_id": 1001}]}
    srv.processor.history_file.parent.mkdir(parents=True, exist_ok=True)
    srv.processor.history_file.write_text(json.dumps(record) + "\n", encoding="utf-8")


async def test_rollforward_file(tmp_path, monkeypatch, fake_api):
    from test_manual_archive import load

    monkeypatch.setenv("SUREPREP_DOWNLOAD_DIR", str(tmp_path / "Downloads"))
    srv = load(tmp_path, monkeypatch, fake_api)
    try:
        routes(fake_api)
        await srv.call_tool("select_environment", {"environment": "Stage"})
        srv.settings.briefing_pause_seconds = 0
        archive(srv, tmp_path)
        reply = (await srv.call_tool("create_rollforward_excel", {"source_year": 2025}))[0].text
        assert "Season roll-forward 2025 → 2026" in reply and "no binder was created" in reply
        assert "Skipped 1 client(s) that already have a 2026 binder: C3 (1040)" in reply
        assert "1 older duplicate" in reply and "SSNs, client passwords and trust EINs were not copied" in reply
        files = list((tmp_path / "Downloads").glob("*roll-forward 2026*.xlsx"))
        assert len(files) == 1
        wb = load_workbook(files[0])
        ws = wb["Sheet1"]
        headers = [c.value for c in ws[1]]
        rows = {r[headers.index("locator_No")]: dict(zip(headers, r)) for r in ws.iter_rows(min_row=2, values_only=True) if r[headers.index("locator_No")]}
        assert set(rows) == {"A1", "B2", "E5"}  # C3 exists in 2026, D4 deleted
        a1 = rows["A1"]
        assert a1["email"] == "a1@client.test" and a1["first_Name"] == "Jane" and a1["unique_Identifier"] == "U-A1"
        assert a1["template_ID"] == "CCH Axcess Tax-2026-1040 - Firm Standard"  # same template name as last year
        assert a1["service_Type_ID"] == "SPbinder" and a1["office_Location_ID"] == "Irvine"
        assert not a1.get("taxPayer_SSN") and not a1.get("binder_Id")
        b2_row = [i for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2) if r[headers.index("locator_No")] == "B2"][0]
        assert ws.cell(row=b2_row, column=headers.index("email") + 1).fill.fgColor.rgb.endswith("FFF2CC")  # yellow = missing
        assert not rows["B2"]["template_ID"] and not rows["E5"]["office_Location_ID"]
        review = [r for r in wb["Roll-forward review"].iter_rows(values_only=True)]
        notes = {r[0]: r[5] for r in review[1:]}
        assert "no 2026 template for 1041" in notes["B2"] and "client email needed" in notes["B2"]
        assert "office 'Nowhere' is not in this domain's list" in notes["E5"]
        assert notes["A1"] == "-"
        assert not fake_api.calls("/CreateBinder")
    finally:
        sys.modules.pop("mcp_server", None)


async def test_ambiguous_template_and_sensitive_opt_in(tmp_path, monkeypatch, fake_api):
    from test_manual_archive import load

    monkeypatch.setenv("SUREPREP_DOWNLOAD_DIR", str(tmp_path / "Downloads"))
    srv = load(tmp_path, monkeypatch, fake_api)
    try:
        routes(fake_api)
        await srv.call_tool("select_environment", {"environment": "Stage"})
        srv.settings.briefing_pause_seconds = 0
        archive(srv, tmp_path)
        lists, _ = await srv.lookups.fetch_domain_lists(srv.client, srv.settings)
        plan = await roll_forward.build(srv.client, srv.processor, lists, "stage", srv.settings.domain, 2025, 2026,
                                        binder_type="1040", include_sensitive=True, pause=0)
        by = {r.locator: r for r in plan.rows}
        assert by["A1"].values["TaxPayer_SSN"] == "123-45-6789"
        assert "2 possible 2026 templates" in " ".join(by["E5"].notes)  # no archive row -> no last-year name to follow
        assert plan.skipped_filter == 1  # the 1041 binder
    finally:
        sys.modules.pop("mcp_server", None)


async def test_nothing_to_roll_and_bad_years(tmp_path, monkeypatch, fake_api):
    from test_manual_archive import load

    monkeypatch.setenv("SUREPREP_DOWNLOAD_DIR", str(tmp_path / "Downloads"))
    srv = load(tmp_path, monkeypatch, fake_api)
    try:
        routes(fake_api)
        await srv.call_tool("select_environment", {"environment": "Stage"})
        assert "must come after" in (await srv.call_tool("create_rollforward_excel", {"source_year": 2025, "target_year": 2024}))[0].text
        reply = (await srv.call_tool("create_rollforward_excel", {"source_year": 2019}))[0].text
        assert "No file was written" in reply and not list((tmp_path / "Downloads").glob("*.xlsx"))
    finally:
        sys.modules.pop("mcp_server", None)

"""Improvements from live testing: dry-run detail, domain required fields, OCR/K-1 options, output-file handling."""
import importlib
import sys

import httpx
from openpyxl import Workbook

import credentials
from processor import BinderProcessor


def drop(tmp_path, headers, rows, docs):
    folder = tmp_path / "drop"
    folder.mkdir(exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.append(headers)
    for r in rows:
        ws.append(r)
    wb.save(folder / "Bulk Binder Creation.xlsx")
    for d in docs:
        (folder / d).write_bytes(b"%PDF")
    return folder


BASE = ["unique_Identifier", "email", "locator_No", "service_Type_ID", "template_ID", "office_Location_ID"]


def test_dry_run_says_exactly_what_go_will_do(tmp_path, settings, make_client):
    settings.upload_defaults["isOCR"] = 1
    folder = drop(tmp_path, BASE + ["IsProcessedByAdditive", "Binder_Id"],
                  [[1, "a@b.com", "NEW1", 3, 1, 2, 1, None], [None, None, "OLD1", None, None, None, 0, 715797]],
                  ["NEW1_W2.pdf", "NEW1_1099.pdf", "OLD1_K1.pdf", "Bulk Binder Creation - Results STAGE-1.xlsx"])
    report = BinderProcessor(make_client(), settings).validate_file(folder / "Bulk Binder Creation.xlsx", folder)
    text = report.summary()
    assert "NEW1: READY - NEW binder · Additive 1 · OCR on" in text
    assert "NEW1_1099.pdf, NEW1_W2.pdf" in text
    assert "OLD1: READY - ADD to binder 715797 · Additive 0 · OCR on" in text and "OLD1_K1.pdf" in text
    assert report.orphan_documents == []  # our own Results workbook is never a "document"


def test_domain_required_fields_checked_before_sending(tmp_path, monkeypatch, make_client, fake_api):
    monkeypatch.setenv("SUREPREP_REQUIRED_FIELDS_STAGE_ADDITIVE_01", "custom_Field")
    from config import load_settings

    s = load_settings()
    s.apply_environment(s.profiles["stage"], "ADDITIVE-01")
    assert s.required_fields() == ["custom_Field"]
    folder = drop(tmp_path, BASE, [[1, "a@b.com", "L1", 3, 1, 2]], ["L1_W2.pdf"])
    report = BinderProcessor(make_client(), s).validate_file(folder / "Bulk Binder Creation.xlsx", folder)
    assert report.outcomes[0].status == "INVALID" and "Custom_Field is required for STAGE / ADDITIVE-01" in report.outcomes[0].error
    s.apply_environment(s.profiles["stage"], "OTHERFIRM")  # other domains are not affected
    assert s.required_fields() == []
    assert fake_api.requests == []


async def test_ocr_and_k1_per_row_and_per_run(tmp_path, settings, make_client, fake_api):
    settings.upload_defaults["isOCR"] = 0
    folder = drop(tmp_path, BASE + ["isOCR", "isK1Document"],
                  [[1, "a@b.com", "R1", 3, 1, 2, 1, 1], [2, "a@b.com", "R2", 3, 1, 2, None, None]],
                  ["R1_K1.pdf", "R2_W2.pdf"])
    proc = BinderProcessor(make_client(), settings)
    report = await proc.run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "manual", archive=False,
                                 run_options={"isOCR": 1})
    assert [o.status for o in report.outcomes] == ["SUBMITTED", "SUBMITTED"]
    params = {b"R1_K1" in r.content: dict(r.url.params) for r in fake_api.calls("/Binder/UploadBinderDocuments")}
    assert params[True]["isOCR"] == "1" and params[True]["isK1Document"] == "1"   # row columns
    assert params[False]["isOCR"] == "1" and params[False]["isK1Document"] == "0"  # run option over .env default 0


def test_error_hints_for_live_errors():
    from error_codes import describe

    assert "Custom Field" in describe("1094", "The Custom Field is required.")
    assert "isOCR=1" in describe("1107", "Please select atleast one document for OCR")


async def test_missing_excel_lists_the_excel_files_present(tmp_path, monkeypatch, fake_api):
    monkeypatch.setenv("SUREPREP_LOG_DIR", str(tmp_path / "logs"))
    monkeypatch.setattr(credentials, "_keyring", lambda: None)
    sys.modules.pop("mcp_server", None)
    srv = importlib.import_module("mcp_server")
    monkeypatch.setattr(srv, "STATE_FILE", tmp_path / "state.json")
    srv.client._transport = httpx.MockTransport(fake_api.handler)
    from credential_prompt import PromptResult
    srv.credential_prompt_fn = lambda *a: PromptResult("a", "b", "", False)
    folder = tmp_path / "box"
    folder.mkdir()
    (folder / "Bulk Binder Creation - SAMPLE.xlsx").write_bytes(b"x")
    await srv.call_tool("select_environment", {"environment": "stage"})
    await srv.call_tool("set_folder_path", {"folder_path": str(folder)})
    reply = (await srv.call_tool("validate_bulk_file", {}))[0].text
    assert "Excel files in that folder: Bulk Binder Creation - SAMPLE.xlsx" in reply
    sys.modules.pop("mcp_server", None)

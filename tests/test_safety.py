"""Regression tests for the safety review findings."""
from pathlib import Path

import httpx
from openpyxl import Workbook

import processor as processor_module
from automation_scheduler import AutomationScheduler
from config import load_settings
from error_codes import describe
from processor import BinderProcessor

HEADERS = ["unique_Identifier", "email", "locator_No", "service_Type_ID", "template_ID", "office_Location_ID"]


def make_folder(tmp_path: Path, rows, docs, name="drop") -> Path:
    folder = tmp_path / name
    folder.mkdir()
    wb = Workbook()
    ws = wb.active
    ws.append(HEADERS)
    for uid, loc in rows:
        ws.append([uid, "a@b.com", loc, 3, 577872, 2456])
    wb.save(folder / "Bulk Binder Creation.xlsx")
    for doc in docs:
        (folder / doc).write_bytes(b"%PDF-1.4")
    return folder


def scheduler_for(folder, settings, client):
    s = AutomationScheduler(BinderProcessor(client, settings))
    s.folder, s.interval_minutes = folder, 1
    return s


async def test_failed_document_move_never_causes_duplicate_binders(tmp_path, settings, make_client, fake_api, monkeypatch):
    folder = make_folder(tmp_path, [(1, "A1"), (2, "B2")], ["A1_W2.pdf", "B2_W2.pdf"])
    real_move = processor_module.move_into

    def flaky_move(path, dest):
        if path.name == "B2_W2.pdf":
            raise PermissionError("open in Acrobat")
        return real_move(path, dest)

    monkeypatch.setattr(processor_module, "move_into", flaky_move)
    scheduler = scheduler_for(folder, settings, make_client())
    report = await scheduler.run_once()
    assert report.submitted == 2
    assert any("B2_W2.pdf" in n for n in report.notes)
    assert Path(report.results_file).exists()
    # The Excel was claimed before processing, so the next cycle has nothing to do.
    assert not (folder / "Bulk Binder Creation.xlsx").exists()
    assert await scheduler.run_once() is None
    assert len(fake_api.calls("/Binder/SubmitBinder")) == 2


async def test_manual_run_then_automation_does_not_double_submit(tmp_path, settings, make_client, fake_api):
    folder = make_folder(tmp_path, [(1, "A1")], ["A1_W2.pdf"])
    client = make_client()
    proc = BinderProcessor(client, settings)
    manual = await proc.run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "manual", archive=False)
    assert manual.submitted == 1
    scheduler = AutomationScheduler(proc)
    scheduler.folder, scheduler.interval_minutes = folder, 1
    again = await scheduler.run_once()
    assert not again.consumed and "already processed" in again.fatal_error
    assert (folder / "Bulk Binder Creation.xlsx").exists() and (folder / "A1_W2.pdf").exists()
    assert len(fake_api.calls("/Binder/SubmitBinder")) == 1
    # explicit override still possible for the manual tool
    forced = await proc.run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "manual", archive=False, allow_reprocess=True)
    assert forced.consumed


async def test_document_matching_two_locators_blocks_both_rows(tmp_path, settings, make_client, fake_api):
    folder = make_folder(tmp_path, [(1, "ABC"), (2, "ABC_1")], ["ABC_W2.pdf", "ABC_1_w2.pdf"])
    report = await BinderProcessor(make_client(), settings).run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "manual", archive=False)
    assert [o.status for o in report.outcomes] == ["INVALID", "INVALID"]
    assert "matches more than one Locator_No" in report.outcomes[0].error
    assert fake_api.calls("/Binder/CreateBinder") == []


async def test_duplicate_locator_is_case_insensitive(tmp_path, settings, make_client):
    folder = make_folder(tmp_path, [(1, "abc1"), (2, "ABC1")], ["ABC1_W2.pdf"])
    report = BinderProcessor(make_client(), settings).validate_file(folder / "Bulk Binder Creation.xlsx", folder)
    assert "Duplicate Locator_No" in " ".join(o.error or "" for o in report.outcomes)


async def test_server_error_500_is_not_retried(make_client, fake_api):
    fake_api.routes["/V7/Binder/CreateBinder"] = lambda r: httpx.Response(500, text="boom")
    result = await make_client().create_binder({"Locator_No": "X"})
    assert not result.success
    assert len(fake_api.calls("/Binder/CreateBinder")) == 1


async def test_read_timeout_is_unknown_and_not_retried(make_client, fake_api):
    def timeout(request):
        raise httpx.ReadTimeout("no reply", request=request)

    fake_api.routes["/V7/Binder/CreateBinder"] = timeout
    result = await make_client().create_binder({"Locator_No": "X"})
    assert not result.success and result.outcome_unknown
    assert "check FileRoom" in result.message
    assert len(fake_api.calls("/Binder/CreateBinder")) == 1


async def test_connect_error_is_retried(make_client, fake_api):
    attempts = {"n": 0}

    def flaky(request):
        attempts["n"] += 1
        if attempts["n"] < 3:
            raise httpx.ConnectError("refused", request=request)
        return httpx.Response(200, json=41907777)

    fake_api.routes["/V7/Binder/CreateBinder"] = flaky
    result = await make_client().create_binder({"Locator_No": "X"})
    assert result.success and attempts["n"] == 3


async def test_unreachable_mid_run_stops_remaining_rows(tmp_path, settings, make_client, fake_api):
    folder = make_folder(tmp_path, [(1, "A1"), (2, "B2"), (3, "C3")], ["A1_W2.pdf", "B2_W2.pdf", "C3_W2.pdf"])

    def down(request):
        raise httpx.ConnectError("down", request=request)

    fake_api.routes["/V7/Binder/CreateBinder"] = down
    report = await BinderProcessor(make_client(), settings).run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "automation", archive=True)
    assert [o.status for o in report.outcomes] == ["CREATE_FAILED", "NOT_PROCESSED", "NOT_PROCESSED"]
    assert report.retry_file and Path(report.retry_file).exists()


async def test_network_blips_do_not_disable_automation(tmp_path, settings, make_client, fake_api):
    folder = make_folder(tmp_path, [(1, "A1")], ["A1_W2.pdf"])

    def down(request):
        raise httpx.ConnectError("vpn", request=request)

    fake_api.routes["/V7/Authenticate/GetToken"] = down
    scheduler = scheduler_for(folder, settings, make_client())
    for _ in range(5):
        assert await scheduler.run_once() is None
    assert scheduler.stopped_reason is None
    assert "unreachable" in scheduler.last_error
    assert (folder / "Bulk Binder Creation.xlsx").exists()


async def test_excel_open_in_excel_is_skipped(tmp_path, settings, make_client, fake_api):
    folder = make_folder(tmp_path, [(1, "A1")], ["A1_W2.pdf"])
    (folder / "~$Bulk Binder Creation.xlsx").write_bytes(b"lock")
    assert await scheduler_for(folder, settings, make_client()).run_once() is None
    assert fake_api.requests == []


async def test_corrupt_excel_is_left_in_place(tmp_path, settings, make_client, fake_api):
    folder = tmp_path / "drop"
    folder.mkdir()
    (folder / "Bulk Binder Creation.xlsx").write_bytes(b"half-copied")
    report = await scheduler_for(folder, settings, make_client()).run_once()
    assert not report.consumed and "nothing was processed" in report.fatal_error
    assert (folder / "Bulk Binder Creation.xlsx").exists() and not (folder / "Archive").exists()


def test_production_detected_from_host(monkeypatch, tmp_path):
    monkeypatch.setenv("SUREPREP_LOG_DIR", str(tmp_path))
    # Someone points the "stage" profile at the production host: still treated as production.
    monkeypatch.setenv("SUREPREP_URL_STAGE", "https://api.sureprep.com/V7")
    s = load_settings()
    s.apply_environment(s.profiles["stage"])
    assert s.is_production
    monkeypatch.delenv("SUREPREP_URL_STAGE")
    s = load_settings()
    s.apply_environment(s.profiles["stage"])
    assert not s.is_production


def test_ssn_masked_in_error_text():
    assert "123-45-6789" not in describe("1000", "TaxPayer_SSN 123-45-6789 is invalid")
    assert "123456789" not in describe("1000", "TaxPayer_SSN 123456789 is invalid")

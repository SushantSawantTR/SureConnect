from pathlib import Path

import httpx
from openpyxl import Workbook, load_workbook

import excel_io
from automation_scheduler import AutomationScheduler
from processor import BinderProcessor


HEADERS = ["unique_Identifier", "email", "locator_No", "service_Type_ID", "template_ID", "office_Location_ID", "phone"]


def make_folder(tmp_path: Path, rows, docs) -> Path:
    folder = tmp_path / "drop"
    folder.mkdir()
    wb = Workbook()
    ws = wb.active
    ws.append(HEADERS)
    for row in rows:
        ws.append(row)
    ws.append([None] * len(HEADERS))  # trailing blank row like the real template
    wb.save(folder / "Bulk Binder Creation.xlsx")
    for name in docs:
        (folder / name).write_bytes(b"%PDF-1.4")
    return folder


def row(uid, locator):
    return [uid, "a@b.com", locator, 3, 577872, 2456, 7021120385]


async def test_bulk_run_archives_instead_of_deleting(tmp_path, settings, make_client, fake_api):
    folder = make_folder(
        tmp_path,
        [row(1, "OK1"), row(2, "BADUP"), row(3, "NODOCS")],
        ["OK1_W2.pdf", "OK1_1099.pdf", "BADUP_W2.pdf", "UNRELATED_notes.pdf"],
    )

    def upload(request: httpx.Request):
        if b"BADUP_W2.pdf" in request.content:
            return httpx.Response(400, json={"BinderID": 0, "ErrorCode": "1152", "ErrorDesc": "Invalid file"})
        return httpx.Response(200, json=[{"name": "f", "message": "ok", "size": 1}])

    fake_api.routes["/V7/Binder/UploadBinderDocuments"] = upload
    processor = BinderProcessor(make_client(), settings)
    report = await processor.run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "automation", archive=True)

    status = {o.locator_no: o.status for o in report.outcomes}
    assert status == {"OK1": "SUBMITTED", "BADUP": "UPLOAD_FAILED", "NODOCS": "NO_DOCUMENTS"}
    # Only OK1 was submitted; the binder with a failed upload was NOT submitted.
    assert len(fake_api.calls("/Binder/SubmitBinder")) == 1
    # No binder was created for the row without documents.
    assert len(fake_api.calls("/Binder/CreateBinder")) == 2

    run_dir = Path(report.archive_dir)
    assert sorted(p.name for p in (run_dir / "Processed").iterdir()) == ["OK1_1099.pdf", "OK1_W2.pdf"]
    assert (run_dir / "Failed" / "BADUP_W2.pdf").exists()
    assert (run_dir / "Bulk Binder Creation.xlsx").exists()
    assert (folder / "UNRELATED_notes.pdf").exists(), "files matching no row must be left alone"
    assert report.orphan_documents == ["UNRELATED_notes.pdf"]

    results = load_workbook(run_dir / "Results.xlsx").active
    assert [c.value for c in results[1]][:5] == ["Excel row", "Locator_No", "Unique_Identifier", "Status", "Binder ID"]
    assert results.max_row == 4

    _, retry_rows = excel_io.read_rows(Path(report.retry_file))
    assert sorted(r["locator_No"] for _, r in retry_rows) == ["BADUP", "NODOCS"]
    assert processor.read_history(1)[0]["counts"] == {"SUBMITTED": 1, "UPLOAD_FAILED": 1, "NO_DOCUMENTS": 1}


async def test_manual_run_leaves_files_in_place(tmp_path, settings, make_client, fake_api):
    folder = make_folder(tmp_path, [row(1, "OK1")], ["OK1_W2.pdf"])
    report = await BinderProcessor(make_client(), settings).run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "manual", archive=False)
    assert report.submitted == 1
    assert (folder / "OK1_W2.pdf").exists() and (folder / "Bulk Binder Creation.xlsx").exists()
    assert Path(report.results_file).exists()


async def test_validate_sends_nothing_and_flags_duplicates(tmp_path, settings, make_client, fake_api):
    folder = make_folder(tmp_path, [row(1, "OK1"), row(2, "OK1"), [None, "bad", "X9", "x", None, None, None]], ["OK1_W2.pdf"])
    report = BinderProcessor(make_client(), settings).validate_file(folder / "Bulk Binder Creation.xlsx", folder)
    assert fake_api.requests == []
    statuses = [o.status for o in report.outcomes]
    assert statuses[0] == "READY" and statuses[1] == "INVALID" and statuses[2] == "INVALID"
    assert "Duplicate Locator_No" in report.outcomes[1].error
    assert "phone" in " ".join(report.outcomes[0].warnings)


async def test_locked_excel_is_left_untouched(tmp_path, settings, make_client, monkeypatch):
    folder = make_folder(tmp_path, [row(1, "OK1")], ["OK1_W2.pdf"])

    def locked(_path):
        raise PermissionError("locked")

    monkeypatch.setattr(excel_io, "read_rows", locked)
    report = await BinderProcessor(make_client(), settings).run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "automation", archive=True)
    assert "locked" in report.fatal_error
    assert (folder / "Bulk Binder Creation.xlsx").exists() and (folder / "OK1_W2.pdf").exists()
    assert not (folder / "Archive").exists()


async def test_automation_auth_failure_never_consumes_excel(tmp_path, settings, make_client, fake_api):
    folder = make_folder(tmp_path, [row(1, "OK1")], ["OK1_W2.pdf"])
    fake_api.routes["/V7/Authenticate/GetToken"] = lambda r: httpx.Response(401, json={"Message": "Unauthorized"})
    scheduler = AutomationScheduler(BinderProcessor(make_client(), settings))
    scheduler.folder, scheduler.interval_minutes = folder, 1
    for _ in range(3):
        assert await scheduler.run_once() is None
    assert (folder / "Bulk Binder Creation.xlsx").exists()
    assert "Unauthorized" in scheduler.last_error
    assert "repeated authentication failures" in scheduler.stopped_reason
    assert fake_api.calls("/Binder/CreateBinder") == []


async def test_automation_happy_path(tmp_path, settings, make_client, fake_api):
    folder = make_folder(tmp_path, [row(1, "OK1")], ["OK1_W2.pdf"])
    scheduler = AutomationScheduler(BinderProcessor(make_client(), settings))
    scheduler.folder, scheduler.interval_minutes = folder, 1
    report = await scheduler.run_once()
    assert report.submitted == 1
    assert not (folder / "Bulk Binder Creation.xlsx").exists()
    assert scheduler.stats["binders_submitted"] == 1
    assert await scheduler.run_once() is None  # nothing left to do

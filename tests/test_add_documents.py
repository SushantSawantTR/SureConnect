"""Adding documents to an existing binder: no CreateBinder, upload, single SubmitBinder, original Additive value."""
import importlib
import shutil
import sys
from pathlib import Path

import httpx
from openpyxl import Workbook

import credentials
import excel_io
from binder_fields import build_binder
from processor import BinderProcessor

CREATE_HEADERS = ["unique_Identifier", "email", "locator_No", "service_Type_ID", "template_ID", "office_Location_ID", "IsProcessedByAdditive"]


def write_excel(folder: Path, headers, rows, name="Bulk Binder Creation.xlsx") -> Path:
    wb = Workbook()
    ws = wb.active
    ws.append(headers)
    for r in rows:
        ws.append(r)
    wb.save(folder / name)
    return folder / name


def drop_folder(tmp_path, docs, name="drop"):
    folder = tmp_path / name
    folder.mkdir()
    for d in docs:
        (folder / d).write_bytes(b"%PDF-1.4")
    return folder


def test_binder_id_rows_only_need_locator():
    engagement, submit, errors, _ = build_binder({"Binder_Id": 41923655, "locator_No": "APIVKK21"})
    assert errors == [] and submit["Binder_Id"] == 41923655 and engagement == {"Locator_No": "APIVKK21"}
    _, _, errors, _ = build_binder({"Binder_Id": 0, "locator_No": "X"})
    assert "Binder_Id must be a positive number" in errors


async def test_add_row_skips_create_and_submits_once(tmp_path, settings, make_client, fake_api):
    folder = drop_folder(tmp_path, ["APIVKK21_K1.pdf", "APIVKK21_1099.pdf"])
    excel = write_excel(folder, ["Binder_Id", "locator_No", "IsProcessedByAdditive"], [[41923655, "APIVKK21", 1]])
    report = await BinderProcessor(make_client(), settings).run_bulk(excel, folder, "automation", archive=True)
    outcome = report.outcomes[0]
    assert outcome.status == "SUBMITTED" and outcome.mode == "add" and outcome.binder_id == 41923655
    assert fake_api.calls("/Binder/CreateBinder") == []  # SurePrep: CreateBinder not needed when adding documents
    uploads = fake_api.calls("/Binder/UploadBinderDocuments")
    assert len(uploads) == 2 and all(dict(u.url.params)["binder_id"] == "41923655" for u in uploads)
    submits = fake_api.calls("/Binder/SubmitBinder")
    assert len(submits) == 1
    assert fake_api.body(submits[0]) == {"Binder_Id": 41923655, "IsProcessedByAdditive": 1, "IsInHouseProcess": 0}


async def test_unknown_additive_blocks_add_without_calling_api(tmp_path, settings, make_client, fake_api):
    folder = drop_folder(tmp_path, ["APIVKK21_K1.pdf"])
    excel = write_excel(folder, ["Binder_Id", "locator_No"], [[41923655, "APIVKK21"]])
    report = await BinderProcessor(make_client(), settings).run_bulk(excel, folder, "manual", archive=False)
    assert report.outcomes[0].status == "INVALID"
    assert "IsProcessedByAdditive" in report.outcomes[0].error
    assert fake_api.requests == []


async def test_additive_is_reused_from_history_and_cannot_change(tmp_path, settings, make_client, fake_api):
    proc = BinderProcessor(make_client(), settings)
    first = drop_folder(tmp_path, ["A1_W2.pdf"], "first")
    created = await proc.run_bulk(write_excel(first, CREATE_HEADERS, [[1, "a@b.com", "A1", 3, 1, 2, 1]]), first, "manual", archive=False)
    binder_id = created.outcomes[0].binder_id
    assert created.outcomes[0].additive == 1

    later = drop_folder(tmp_path, ["A1_K1.pdf"], "later")
    added = await proc.run_bulk(write_excel(later, ["Binder_Id", "locator_No"], [[binder_id, "A1"]]), later, "manual", archive=False)
    assert added.outcomes[0].status == "SUBMITTED"
    assert fake_api.body(fake_api.calls("/Binder/SubmitBinder")[-1])["IsProcessedByAdditive"] == 1  # original value reused

    clash = drop_folder(tmp_path, ["A1_K2.pdf"], "clash")
    report = await proc.run_bulk(write_excel(clash, ["Binder_Id", "locator_No", "IsProcessedByAdditive"], [[binder_id, "A1", 0]]),
                                 clash, "manual", archive=False)
    assert report.outcomes[0].status == "INVALID" and "does not allow changing it" in report.outcomes[0].error


async def test_failed_upload_retry_continues_same_binder_without_reuploading(tmp_path, settings, make_client, fake_api):
    folder = drop_folder(tmp_path, ["A1_1_first.pdf", "A1_2_second.pdf"])
    calls = {"n": 0}

    def upload(request):
        calls["n"] += 1
        if b"A1_2_second.pdf" in request.content and calls["n"] <= 2:
            return httpx.Response(400, json={"BinderID": 0, "ErrorCode": "1150", "ErrorDesc": "File upload failed"})
        return httpx.Response(200, json=[{"name": "f", "message": "ok", "size": 1}])

    fake_api.routes["/V7/Binder/UploadBinderDocuments"] = upload
    proc = BinderProcessor(make_client(), settings)
    excel = write_excel(folder, CREATE_HEADERS, [[1, "a@b.com", "A1", 3, 1, 2, 0]])
    first = await proc.run_bulk(excel, folder, "automation", archive=True)
    outcome = first.outcomes[0]
    assert outcome.status == "UPLOAD_FAILED" and outcome.uploaded == ["A1_1_first.pdf"]
    run_dir = Path(first.archive_dir)
    assert (run_dir / "Processed" / "A1_1_first.pdf").exists()  # already in SurePrep
    assert (run_dir / "Failed" / "A1_2_second.pdf").exists()

    _, retry_rows = excel_io.read_rows(Path(first.retry_file))
    assert retry_rows[0][1]["Binder_Id"] == outcome.binder_id
    assert retry_rows[0][1]["IsProcessedByAdditive"] == 0

    # User drops the retry workbook and the failed document back into the folder.
    shutil.copy(first.retry_file, folder / "Bulk Binder Creation.xlsx")
    shutil.copy(run_dir / "Failed" / "A1_2_second.pdf", folder / "A1_2_second.pdf")
    second = await proc.run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "automation", archive=True)
    retried = second.outcomes[0]
    assert retried.status == "SUBMITTED" and retried.mode == "add" and retried.binder_id == outcome.binder_id
    assert len(fake_api.calls("/Binder/CreateBinder")) == 1  # no second binder
    uploaded_names = [b"A1_1_first.pdf" in u.content for u in fake_api.calls("/Binder/UploadBinderDocuments")]
    assert uploaded_names.count(True) == 1  # first document never re-uploaded


async def test_submit_failed_retry_only_resubmits(tmp_path, settings, make_client, fake_api):
    folder = drop_folder(tmp_path, ["A1_W2.pdf"])
    responses = iter([httpx.Response(400, json={"BinderID": 0, "ErrorCode": "1059", "ErrorDesc": "Default Account number not defined"}),
                      httpx.Response(200, text="200")])
    fake_api.routes["/V7/Binder/SubmitBinder"] = lambda r: next(responses)
    proc = BinderProcessor(make_client(), settings)
    first = await proc.run_bulk(write_excel(folder, CREATE_HEADERS, [[1, "a@b.com", "A1", 3, 1, 2, 0]]), folder, "automation", archive=True)
    assert first.outcomes[0].status == "SUBMIT_FAILED"
    assert (Path(first.archive_dir) / "Processed" / "A1_W2.pdf").exists()  # uploaded, so not in Failed

    shutil.copy(first.retry_file, folder / "Bulk Binder Creation.xlsx")
    second = await proc.run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "automation", archive=True)
    assert second.outcomes[0].status == "SUBMITTED"
    assert len(fake_api.calls("/Binder/CreateBinder")) == 1
    assert len(fake_api.calls("/Binder/UploadBinderDocuments")) == 1  # nothing re-uploaded
    assert len(fake_api.calls("/Binder/SubmitBinder")) == 2


async def test_add_row_without_documents_is_rejected(tmp_path, settings, make_client, fake_api):
    folder = drop_folder(tmp_path, [])
    excel = write_excel(folder, ["Binder_Id", "locator_No", "IsProcessedByAdditive"], [[41923655, "APIVKK21", 0]])
    report = await BinderProcessor(make_client(), settings).run_bulk(excel, folder, "manual", archive=False)
    assert report.outcomes[0].status == "NO_DOCUMENTS" and "to add to binder 41923655" in report.outcomes[0].error
    assert fake_api.requests == []


async def test_add_documents_tool_looks_up_binder_and_prevents_double_upload(tmp_path, monkeypatch, fake_api):
    monkeypatch.setenv("SUREPREP_LOG_DIR", str(tmp_path / "logs"))
    monkeypatch.setenv("SUREPREP_FILE_STABLE_SECONDS", "0")
    monkeypatch.setattr(credentials, "_keyring", lambda: None)
    sys.modules.pop("mcp_server", None)
    srv = importlib.import_module("mcp_server")
    monkeypatch.setattr(srv, "STATE_FILE", tmp_path / "state.json")
    srv.client._transport = httpx.MockTransport(fake_api.handler)
    from credential_prompt import PromptResult
    srv_mod = srv
    srv_mod.credential_prompt_fn = lambda who, domain, timeout, saved: PromptResult("a", "b", domain, False)
    srv.client._sleep = lambda s: __import__("asyncio").sleep(0)

    folder = drop_folder(tmp_path, ["A1_W2.pdf"])
    await srv.call_tool("select_environment", {"environment": "stage"})
    await srv.call_tool("set_folder_path", {"folder_path": str(folder)})
    reply = (await srv.call_tool("create_single_binder", {
        "Unique_Identifier": "U1", "Email": "a@b.com", "Locator_No": "A1", "Service_Type_Id": 3,
        "Template_Id": 1, "Office_Location_Id": 2, "IsProcessedByAdditive": 1}))[0].text
    assert "SUBMITTED" in reply
    binder_id = fake_api.next_binder_id

    (folder / "A1_K1_late.pdf").write_bytes(b"%PDF")
    (folder / "A1_W2.pdf").unlink()  # the original document was already sent
    reply = (await srv.call_tool("add_documents_to_binder", {"Locator_No": "A1"}))[0].text
    assert f"Using binder {binder_id}" in reply and "SUBMITTED" in reply and "(add documents)" in reply
    assert len(fake_api.calls("/Binder/CreateBinder")) == 1
    assert fake_api.body(fake_api.calls("/Binder/SubmitBinder")[-1]) == {"Binder_Id": binder_id, "IsProcessedByAdditive": 1, "IsInHouseProcess": 0}
    assert not (folder / "A1_K1_late.pdf").exists()  # archived, so a repeat call cannot upload it twice

    again = (await srv.call_tool("add_documents_to_binder", {"Locator_No": "A1"}))[0].text
    assert "NO_DOCUMENTS" in again
    assert len(fake_api.calls("/Binder/UploadBinderDocuments")) == 2

    # Prod: the same tool needs explicit confirmation
    await srv.call_tool("select_environment", {"environment": "prod"})
    blocked = (await srv.call_tool("add_documents_to_binder", {"Locator_No": "A1", "Binder_Id": 5}))[0].text
    assert "confirm_production=true" in blocked
    sys.modules.pop("mcp_server", None)

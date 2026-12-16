"""v2.13 Final documents delivered: list, download (read-only) and print (confirmed), plus new-document alerts."""
import json
import sys
from datetime import datetime, timedelta

import httpx

import final_documents
from final_documents import Doc, file_name_for, latest_per_type, parse, safe_name, select, unique_path

DOCS = [
    {"BinderID": 730797, "DocumentID": "D-PDF-1", "DocumentName": "Sahu_Sapna_2025_SPbinder.pdf", "DocumentType": "SPbinderPDF",
     "Version": "1", "Size": 2048000, "CreatedDate": "2026-12-10T10:00:00", "ClientName": "Sahu, Sapna"},
    {"BinderID": 730797, "DocumentID": "D-PDF-2", "DocumentName": "Sahu_Sapna_2025_SPbinder.pdf", "DocumentType": "SPbinderPDF",
     "Version": "2", "Size": 2100000, "CreatedDate": "2026-12-15T10:00:00"},
    {"BinderID": 730797, "DocumentID": "D-MI-1", "DocumentName": "MissingItems.pdf", "DocumentType": "MissingItems",
     "Version": "1", "Size": 30000, "CreatedDate": "2026-12-15T10:01:00"},
]


def doc_routes(fake_api, docs=DOCS, status_id=0, status_name=""):
    fake_api.routes["/V7/Binder/GetDocuments"] = lambda r: httpx.Response(200, json=docs)
    fake_api.routes["/V7/Binder/GetStatus"] = lambda r: httpx.Response(200, json={"Id": status_id, "Name": status_name})

    def download(r):
        doc_id = r.url.params["documentID"]
        if doc_id == "D-MI-1":
            return httpx.Response(400, json={"ErrorCode": "1106", "ErrorDesc": "File not found"},
                                  headers={"error_code": "1106", "error_message": "File not found"})
        return httpx.Response(200, content=b"%PDF-1.7 " + doc_id.encode(),
                              headers={"content-type": "application/pdf",
                                       "content-disposition": 'attachment; filename="Sahu_Sapna_2025_SPbinder.pdf"'})
    fake_api.routes["/V7/Binder/DownloadDocument"] = download
    fake_api.routes["/V7/Binder/PrintBinder"] = lambda r: httpx.Response(200, json="Success")


def test_surepreps_v_versions():
    docs = parse([dict(DOCS[0], Version="V1"), dict(DOCS[1], Version="V2")])
    assert [d.version for d in docs] == ["2", "1"] and latest_per_type(docs)[0].document_id == "D-PDF-2"


async def test_not_latest_version_is_explained(tmp_path, fake_api, make_client):
    fake_api.routes["/V7/Binder/DownloadDocument"] = lambda r: httpx.Response(
        400, json={"ErrorCode": "1331", "ErrorDesc": "The document ID provided is not the latest version."})
    report = await final_documents.download(make_client(), 1, parse(DOCS[:1]), tmp_path)
    assert "only hands out the latest version" in report.saved[0].error and not list(tmp_path.iterdir())


def test_parse_latest_and_select():
    docs = parse(DOCS)
    assert [d.document_id for d in latest_per_type(docs)] == ["D-MI-1", "D-PDF-2"]
    chosen, missing = select(docs, ["d-pdf-1", "NOPE"])
    assert [d.document_id for d in chosen] == ["D-PDF-1"] and missing == ["NOPE"]
    assert len(select(docs, all_versions=True)[0]) == 3
    assert final_documents.type_label("SPbinderPDF") == "SPbinder PDF" and final_documents.type_label("X9") == "X9"


def test_printable_statuses():
    assert final_documents.is_printable_status(0) and final_documents.is_printable_status("117")
    assert final_documents.is_printable_status(2) is False and final_documents.is_printable_status(5) is False
    assert final_documents.is_printable_status(None) is None


def test_safe_file_names(tmp_path):
    assert safe_name('a/b\\c:d*e?"f<g>h|i.pdf') == "a_b_c_d_e__f_g_h_i.pdf"
    assert safe_name("CON.pdf") == "_CON.pdf" and safe_name("") == "document"
    assert len(safe_name("x" * 300 + ".pdf")) == 120 and safe_name("x" * 300 + ".pdf").endswith(".pdf")
    doc = Doc("D1", "", "SPbinderPDF", "3", 1, "")
    assert file_name_for(doc, None, "application/pdf") == "SPbinder PDF v3.pdf"
    assert file_name_for(doc, "..\\..\\evil.pdf", "application/pdf") == "evil.pdf"  # no folder escape
    (tmp_path / "a.pdf").write_bytes(b"1")
    assert unique_path(tmp_path, "a.pdf").name == "a (2).pdf"


async def test_list_tool(tmp_path, monkeypatch, fake_api):
    from test_manual_archive import load

    srv = load(tmp_path, monkeypatch, fake_api)
    try:
        doc_routes(fake_api)
        await srv.call_tool("select_environment", {"environment": "Stage"})
        reply = (await srv.call_tool("get_final_documents", {"Binder_Id": 730797}))[0].text
        assert "Final documents - binder 730797" in reply and "Completed by SurePrep" in reply
        assert "SPbinder PDF · v2 · 2026-12-15 10:00" in reply and "(older version)" in reply and "MB" not in reply
        assert "ID D-PDF-2" in reply
        assert fake_api.body(fake_api.calls("/GetDocuments")[0]) == {"Binder_ID": 730797}
        fake_api.routes["/V7/Binder/GetDocuments"] = lambda r: httpx.Response(
            400, json={"ErrorCode": "1329", "ErrorDesc": "Currently, no documents are available for download."})
        empty = (await srv.call_tool("get_final_documents", {"Binder_Id": 730797}))[0].text
        assert "no final documents for this binder yet" in empty and "print binder 730797" in empty and "❌" not in empty
    finally:
        sys.modules.pop("mcp_server", None)


async def test_download_tool_saves_newest_and_never_overwrites(tmp_path, monkeypatch, fake_api):
    from test_manual_archive import load

    monkeypatch.setenv("SUREPREP_DOWNLOAD_DIR", str(tmp_path / "Downloads"))
    srv = load(tmp_path, monkeypatch, fake_api)
    try:
        doc_routes(fake_api)
        await srv.call_tool("select_environment", {"environment": "Stage"})
        reply = (await srv.call_tool("download_final_documents", {"Binder_Id": 730797}))[0].text
        folder = tmp_path / "Downloads" / "SurePrep" / "STAGE-DEFAULT" / "730797"
        assert (folder / "Sahu_Sapna_2025_SPbinder.pdf").read_bytes() == b"%PDF-1.7 D-PDF-2"  # newest version only
        assert "1 saved, 1 could not be downloaded" in reply and "File not found" in reply and "· 1 KB" in reply
        assert "%PDF" not in reply and not list(folder.glob("*.part"))
        again = (await srv.call_tool("download_final_documents", {"Binder_Id": 730797, "document_ids": ["D-PDF-1"]}))[0].text
        assert (folder / "Sahu_Sapna_2025_SPbinder (2).pdf").read_bytes() == b"%PDF-1.7 D-PDF-1"
        assert "1 saved" in again
        assert [r.url.params["documentID"] for r in fake_api.calls("/DownloadDocument")] == ["D-MI-1", "D-PDF-2", "D-PDF-1"]
        bad = (await srv.call_tool("download_final_documents", {"Binder_Id": 730797, "document_ids": ["XX"]}))[0].text
        assert "no document with the ID(s) XX" in bad
    finally:
        sys.modules.pop("mcp_server", None)


async def test_print_needs_confirmation_and_a_finished_binder(tmp_path, monkeypatch, fake_api):
    from test_manual_archive import load

    srv = load(tmp_path, monkeypatch, fake_api)
    try:
        doc_routes(fake_api, docs=[])
        await srv.call_tool("select_environment", {"environment": "Stage"})
        preview = (await srv.call_tool("print_binder", {"Binder_Id": 730797}))[0].text
        assert "preview - nothing was sent" in preview and "print limit" in preview and not fake_api.calls("/PrintBinder")
        done = (await srv.call_tool("print_binder", {"Binder_Id": 730797, "confirm": True}))[0].text
        assert "accepted the print job for binder 730797" in done
        assert fake_api.body(fake_api.calls("/PrintBinder")[0]) == {"BinderID": 730797}

        doc_routes(fake_api, docs=[], status_id=2, status_name="In Verification")
        refused = (await srv.call_tool("print_binder", {"Binder_Id": 730798, "confirm": True}))[0].text
        assert "Nothing was printed" in refused and len(fake_api.calls("/PrintBinder")) == 1

        doc_routes(fake_api, docs=[])
        fake_api.routes["/V7/Binder/PrintBinder"] = lambda r: httpx.Response(
            400, json={"ErrorCode": "1151", "ErrorDesc": "Print threshold limit exceeded"})
        limit = (await srv.call_tool("print_binder", {"Binder_Id": 730797, "confirm": True}))[0].text
        assert "print limit for today/this hour is reached" in limit
    finally:
        sys.modules.pop("mcp_server", None)


async def test_print_in_prod_needs_confirm_production(tmp_path, monkeypatch, fake_api):
    from test_manual_archive import load

    srv = load(tmp_path, monkeypatch, fake_api)
    try:
        doc_routes(fake_api, docs=[])
        await srv.call_tool("select_environment", {"environment": "Prod"})
        reply = (await srv.call_tool("print_binder", {"Binder_Id": 730797, "confirm": True}))[0].text
        assert "REAL print job" in reply and not fake_api.calls("/PrintBinder")
        ok = (await srv.call_tool("print_binder", {"Binder_Id": 730797, "confirm": True, "confirm_production": True}))[0].text
        assert "accepted the print job" in ok
    finally:
        sys.modules.pop("mcp_server", None)


async def test_watch_alerts_new_documents_once(settings, make_client, fake_api):
    from test_status_watch import Clock, FakeNotifier, make_watch, seed, status_routes

    status_routes(fake_api, {801: "In Verification", 802: "In Verification"})
    docs = {801: [], 802: []}
    fake_api.routes["/V7/Binder/GetDocuments"] = lambda r: httpx.Response(200, json=docs[json.loads(r.content)["Binder_ID"]])
    client = make_client()
    proc = seed(settings, client)
    notifier = FakeNotifier()
    clock = Clock(datetime(2026, 12, 16, 7, 0))
    watch = make_watch(settings, client, proc, notifier, clock)
    watch.job["documents"] = True
    await watch.check_once()  # status baseline (no document look yet: statuses not known before this round)
    await watch.check_once()  # first document look: records "none" silently
    assert notifier.sent == [] and len(fake_api.calls("/GetDocuments")) == 2
    docs[801] = DOCS[:2]
    clock.when += timedelta(minutes=15)
    await watch.check_once()
    assert len(fake_api.calls("/GetDocuments")) == 2  # checked at most hourly per binder
    clock.when += timedelta(minutes=50)
    await watch.check_once()
    title, lines, level = notifier.sent[-1]
    assert title.startswith("New final documents") and level == "success"
    assert lines == ['801: new SPbinder PDF v1, SPbinder PDF v2 - ask Claude: "download the final documents for binder 801"']
    assert "Sahu" not in " ".join(lines)  # no document names (they can hold client names)
    assert watch.status()["stats"]["document_alerts"] == 1
    clock.when += timedelta(minutes=61)
    await watch.check_once()
    assert len(notifier.sent) == 1  # nothing new -> no second message
    saved = json.loads(watch.state_file.read_text(encoding="utf-8"))["binders"]["801"]
    assert saved["status"] == "In Verification" and saved["docs"] == ["D-PDF-1", "D-PDF-2"]


async def test_watch_tool_updates_existing_alerts(tmp_path, monkeypatch, fake_api):
    import importlib

    import credentials
    from credential_prompt import PromptResult

    monkeypatch.setenv("SUREPREP_LOG_DIR", str(tmp_path / "logs"))
    monkeypatch.setenv("SUREPREP_WORKER_DIR", str(tmp_path / "worker"))
    monkeypatch.setenv("SUREPREP_CLIENT_ID_STAGE", "x")
    monkeypatch.setenv("SUREPREP_CLIENT_SECRET_STAGE", "y")
    monkeypatch.setattr(credentials, "_keyring", lambda: None)
    sys.modules.pop("mcp_server", None)
    srv = importlib.import_module("mcp_server")
    try:
        monkeypatch.setattr(srv, "STATE_FILE", tmp_path / "state.json")
        srv.client._transport = httpx.MockTransport(fake_api.handler)
        srv.credential_prompt_fn = lambda who, domain, timeout, saved: PromptResult("a", "b", domain, False)
        await srv.call_tool("select_environment", {"environment": "stage"})
        first = (await srv.call_tool("watch_binder_status", {"digest_time": "09:00"}))[0].text
        assert "set up" in first and "not watched" in first
        updated = (await srv.call_tool("watch_binder_status", {"documents": True}))[0].text
        assert "updated" in updated and "you get a message when they appear" in updated and "09:00" in updated
        jobs = [j for j in srv.job_store.load() if j["kind"] == "status_watch"]
        assert len(jobs) == 1 and jobs[0]["documents"] is True and jobs[0]["digest_time"] == "09:00"
        assert "📄 new documents" in (await srv.call_tool("list_background_jobs", {}))[0].text
    finally:
        sys.modules.pop("mcp_server", None)

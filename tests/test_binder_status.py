"""GetStatus: read-only binder status by ID, by locator, or for the latest run."""
import json

import httpx

from test_manual_archive import load, make_drop


def status_route(request: httpx.Request) -> httpx.Response:
    binder_id = json.loads(request.content)["Binder_Id"]
    if binder_id == 999:
        return httpx.Response(200, json={"error_code": "1030", "error_message": "Binder not found", "Date": None, "Id": 0, "Name": None})
    return httpx.Response(200, json={"error_code": None, "error_message": None, "Date": "2026-11-23T13:08:27.134Z",
                                     "Id": 4, "Name": "In Process"})


async def test_status_by_id_by_locator_and_latest_run(tmp_path, monkeypatch, fake_api):
    srv = load(tmp_path, monkeypatch, fake_api)
    fake_api.routes["/V7/Binder/GetStatus"] = status_route
    folder = make_drop(tmp_path)

    gated = (await srv.call_tool("get_binder_status", {"binder_ids": [1]}))[0].text
    assert "No SurePrep environment is selected" in gated

    await srv.call_tool("select_environment", {"environment": "Stage"})
    await srv.call_tool("set_folder_path", {"folder_path": str(folder)})
    await srv.call_tool("create_bulk_binders", {})  # creates the binder for OK1 (NODOC has no documents)
    created = fake_api.next_binder_id

    latest = (await srv.call_tool("get_binder_status", {}))[0].text
    assert f"{created} OK1: In Process (status 4) · since 2026-11-23 13:08:27 UTC" in latest
    assert "Totals: In Process=1" in latest and "latest run" in latest

    by_locator = (await srv.call_tool("get_binder_status", {"Locator_No": "ok1"}))[0].text
    assert f"{created} OK1: In Process" in by_locator

    by_id = (await srv.call_tool("get_binder_status", {"binder_ids": [created, 999, created]}))[0].text
    assert by_id.count(f"{created} OK1: In Process") == 1  # duplicates checked once
    assert "999: ❌" in by_id and "Binder not found" in by_id and "could not read=1" in by_id

    bodies = [json.loads(r.content) for r in fake_api.calls("/Binder/GetStatus")]
    assert {"Binder_Id": 999} in bodies and all(set(b) == {"Binder_Id"} for b in bodies)
    assert len(fake_api.calls("/Binder/CreateBinder")) == 1  # status checks never create anything
    import sys
    sys.modules.pop("mcp_server", None)


async def test_status_without_history_asks_for_ids(tmp_path, monkeypatch, fake_api):
    srv = load(tmp_path, monkeypatch, fake_api)
    await srv.call_tool("select_environment", {"environment": "Stage"})
    reply = (await srv.call_tool("get_binder_status", {}))[0].text
    assert "No binders in this environment's run history" in reply
    reply = (await srv.call_tool("get_binder_status", {"Locator_No": "NOPE"}))[0].text
    assert "No binder for Locator_No 'NOPE'" in reply
    import sys
    sys.modules.pop("mcp_server", None)

"""Readable GetStatus labels when SurePrep sends no name (Id 0 = verified, no firm status)."""
import httpx

from sureprep_client import VERIFIED_NO_STATUS, is_verified_no_status, status_label


def test_labels():
    assert status_label("In Verification", 2) == "In Verification"
    assert status_label("  ", 0) == VERIFIED_NO_STATUS and status_label(None, "0") == VERIFIED_NO_STATUS
    assert status_label("", 117) == "status 117 (SurePrep sent no name)"
    assert status_label(None, None) == "unknown"
    assert is_verified_no_status(0) and not is_verified_no_status(2) and not is_verified_no_status(None)


async def test_client_and_tool_show_label(tmp_path, monkeypatch, fake_api):
    import sys

    from test_manual_archive import load

    srv = load(tmp_path, monkeypatch, fake_api)
    try:
        fake_api.routes["/V7/Binder/GetStatus"] = lambda r: httpx.Response(200, json={"Id": 0, "Name": "", "Date": "2026-12-16T10:00:00Z"})
        await srv.call_tool("select_environment", {"environment": "Stage"})
        result = await srv.client.get_status(730797)
        assert result.success and result.data["status"] == VERIFIED_NO_STATUS and result.data["status_id"] == 0
        reply = (await srv.call_tool("get_binder_status", {"binder_ids": [730797]}))[0].text
        assert f"730797: {VERIFIED_NO_STATUS} (status 0)" in reply and "since" not in reply and ": ?" not in reply
    finally:
        sys.modules.pop("mcp_server", None)

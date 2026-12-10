"""Review Wizard: opens SurePrep's link in the browser; the sign-in link stays out of chat and logs."""
import json
import sys

import httpx

from test_manual_archive import load, make_drop

LINK = "https://reviewwizard.sureprep.com/launch?token=SECRET-TOKEN-123"


async def setup(tmp_path, monkeypatch, fake_api, link=LINK):
    srv = load(tmp_path, monkeypatch, fake_api)
    fake_api.routes["/V7/RWAPI2.0/LaunchReviewWizard"] = lambda r: httpx.Response(200, json={"URL": link, "ErrorCode": None, "ErrorDesc": None})
    opened = []
    monkeypatch.setattr(srv, "open_url", lambda url: opened.append(url) or True)
    await srv.call_tool("select_environment", {"environment": "Stage"})
    return srv, opened


async def call(srv, **args):
    return (await srv.call_tool("launch_review_wizard", args))[0].text


async def test_opens_in_browser_without_showing_the_link(tmp_path, monkeypatch, fake_api):
    srv, opened = await setup(tmp_path, monkeypatch, fake_api)
    reply = await call(srv, Binder_Id=49775383, Email="reviewer@firm.com")
    assert "opened in your browser" in reply and "SECRET-TOKEN" not in reply
    assert opened == [LINK]
    body = json.loads(fake_api.calls("/RWAPI2.0/LaunchReviewWizard")[0].content)
    assert body == {"Email": "reviewer@firm.com", "BinderID": 49775383}
    assert "SECRET-TOKEN" not in (tmp_path / "logs" / "sureprep_mcp_v7.log").read_text(encoding="utf-8")

    shown = await call(srv, Binder_Id=49775383, Email="reviewer@firm.com", show_link=True)
    assert LINK in shown and "do not share" in shown
    sys.modules.pop("mcp_server", None)


async def test_email_is_never_guessed(tmp_path, monkeypatch, fake_api):
    srv, opened = await setup(tmp_path, monkeypatch, fake_api)
    assert "Which reviewer email" in await call(srv, Binder_Id=1)
    assert "does not look like an email" in await call(srv, Binder_Id=1, Email="sushant")
    assert "Which binder" in await call(srv, Email="a@b.com")
    assert not fake_api.calls("/RWAPI2.0/LaunchReviewWizard") and opened == []
    monkeypatch.setenv("SUREPREP_REVIEWER_EMAIL", "default@firm.com")
    assert "reviewer default@firm.com" in await call(srv, Binder_Id=1)
    sys.modules.pop("mcp_server", None)


async def test_by_locator_errors_and_untrusted_link(tmp_path, monkeypatch, fake_api):
    srv, opened = await setup(tmp_path, monkeypatch, fake_api)
    folder = make_drop(tmp_path)
    await srv.call_tool("set_folder_path", {"folder_path": str(folder)})
    await srv.call_tool("create_bulk_binders", {})
    reply = await call(srv, Locator_No="OK1", Email="a@b.com")
    assert f"binder {fake_api.next_binder_id} (OK1)" in reply and len(opened) == 1

    fake_api.routes["/V7/RWAPI2.0/LaunchReviewWizard"] = lambda r: httpx.Response(
        200, json={"URL": None, "ErrorCode": "1205", "ErrorDesc": "User is not a reviewer for this binder"})
    reply = await call(srv, Binder_Id=5, Email="a@b.com")
    assert "Could not start the Review Wizard" in reply and "not a reviewer" in reply

    fake_api.routes["/V7/RWAPI2.0/LaunchReviewWizard"] = lambda r: httpx.Response(200, json={"URL": "http://evil.example.com/x?t=1"})
    reply = await call(srv, Binder_Id=5, Email="a@b.com")
    assert "NOT opened" in reply and "t=1" not in reply and len(opened) == 1
    sys.modules.pop("mcp_server", None)

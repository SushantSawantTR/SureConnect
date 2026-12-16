"""v2.13 Open a binder in the SurePrep desktop app: one-time .pbfx file, private folder, opened, deleted, never shown."""
import os
import sys
import time

import httpx

import open_binder


def pbfx_route(fake_api, status=200, error=None):
    def handler(r):
        if error:
            return httpx.Response(400, json={"ErrorCode": error, "ErrorDesc": "SurePrep says no"})
        return httpx.Response(status, content=b"ENCRYPTED-TICKET",
                              headers={"content-type": "application/octet-stream",
                                       "content-disposition": 'attachment; filename="Sahu_Sapna_730797.pbfx"'})
    fake_api.routes["/V7/Binder/DownloadBinderPBFX"] = handler


async def test_open_writes_private_file_opens_and_hides_it(tmp_path, monkeypatch, fake_api, caplog):
    from test_manual_archive import load

    monkeypatch.setattr(open_binder.tempfile, "tempdir", str(tmp_path / "temp"))
    (tmp_path / "temp").mkdir()
    srv = load(tmp_path, monkeypatch, fake_api)
    opened = []
    try:
        pbfx_route(fake_api)
        srv.open_binder_fn = lambda path: opened.append((path, path.read_bytes()))
        await srv.call_tool("select_environment", {"environment": "Stage"})
        reply = (await srv.call_tool("open_binder", {"Binder_Id": 730797, "Email": "sushant@firm.test"}))[0].text
        assert "Binder 730797 is opening in the SurePrep desktop app (signed in as sushant@firm.test)" in reply
        path, content = opened[0]
        assert content == b"ENCRYPTED-TICKET" and path.suffix == ".pbfx"
        assert path.parent.name.startswith("sureprep-open-") and path.parent.parent == tmp_path / "temp"
        assert str(path) not in reply and "ENCRYPTED" not in reply and "ENCRYPTED" not in caplog.text
        assert fake_api.body(fake_api.calls("/DownloadBinderPBFX")[0]) == {"Binder_Id": 730797, "Mapped_Id": "sushant@firm.test"}
    finally:
        sys.modules.pop("mcp_server", None)


async def test_email_is_never_guessed_and_errors_are_explained(tmp_path, monkeypatch, fake_api):
    from test_manual_archive import load

    monkeypatch.setattr(open_binder.tempfile, "tempdir", str(tmp_path))
    srv = load(tmp_path, monkeypatch, fake_api)
    try:
        await srv.call_tool("select_environment", {"environment": "Stage"})
        ask = (await srv.call_tool("open_binder", {"Binder_Id": 730797}))[0].text
        assert "Do not guess it" in ask and not fake_api.calls("/DownloadBinderPBFX")
        assert "does not look like an email" in (await srv.call_tool("open_binder", {"Binder_Id": 1, "Email": "nope"}))[0].text
        pbfx_route(fake_api, error="1111")
        bad = (await srv.call_tool("open_binder", {"Binder_Id": 730797, "Email": "x@firm.test"}))[0].text
        assert "not an active SurePrep user of this domain" in bad
        pbfx_route(fake_api, error="1110")
        assert "status does not allow" in (await srv.call_tool("open_binder", {"Binder_Id": 730797, "Email": "x@firm.test"}))[0].text
        monkeypatch.setenv("SUREPREP_REVIEWER_EMAIL", "reviewer@firm.test")
        pbfx_route(fake_api)
        srv.open_binder_fn = lambda path: None
        ok = (await srv.call_tool("open_binder", {"Binder_Id": 730797}))[0].text
        assert "signed in as reviewer@firm.test" in ok
    finally:
        sys.modules.pop("mcp_server", None)


async def test_no_app_for_pbfx_deletes_the_file(tmp_path, fake_api, make_client):
    pbfx_route(fake_api)

    def no_app(path):
        raise OSError("No application is associated")

    ok, message = await open_binder.open_in_desktop_app(make_client(), 730797, "me@firm.test", opener=no_app, base=tmp_path)
    assert not ok and "desktop app (SPbinder)" in message and "deleted again" in message
    assert not list(tmp_path.glob("sureprep-open-*"))


async def test_leftovers_are_cleaned(tmp_path, fake_api, make_client):
    old = tmp_path / "sureprep-open-old"
    old.mkdir()
    (old / "x.pbfx").write_bytes(b"t")
    past = time.time() - 600
    os.utime(old, (past, past))
    fresh = tmp_path / "sureprep-open-fresh"
    fresh.mkdir()
    other = tmp_path / "keep-me"
    other.mkdir()
    pbfx_route(fake_api)
    ok, _ = await open_binder.open_in_desktop_app(make_client(), 1, "me@firm.test", opener=lambda p: None, base=tmp_path)
    assert ok and not old.exists() and fresh.exists() and other.exists()


def test_file_names():
    assert open_binder.file_name('..\\..\\evil.pbfx', 5) == "evil.pbfx"
    assert open_binder.file_name("report.exe", 5).startswith("binder-5-") and open_binder.file_name(None, 5).endswith(".pbfx")

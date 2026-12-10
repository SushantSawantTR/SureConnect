"""Login window + per-domain credentials: nothing typed in chat, nothing in files."""
import importlib
import sys

import httpx

import credentials
from credential_prompt import PromptResult, PromptUnavailable


class FakeKeyring:
    def __init__(self):
        self.store = {}

    def get_password(self, service, key):
        return self.store.get((service, key))

    def set_password(self, service, key, value):
        self.store[(service, key)] = value

    def delete_password(self, service, key):
        self.store.pop((service, key), None)


def load_server(tmp_path, monkeypatch, fake_api):
    monkeypatch.setenv("SUREPREP_LOG_DIR", str(tmp_path / "logs"))
    kr = FakeKeyring()
    monkeypatch.setattr(credentials, "_keyring", lambda: kr)
    sys.modules.pop("mcp_server", None)
    srv = importlib.import_module("mcp_server")
    monkeypatch.setattr(srv, "STATE_FILE", tmp_path / "state.json")
    srv.client._transport = httpx.MockTransport(fake_api.handler)
    return srv, kr


class Window:
    """Records every time the login window would open, and what the user 'types'."""
    def __init__(self, answers):
        self.answers, self.calls = list(answers), []

    def __call__(self, who, domain, timeout, saved):
        self.calls.append((who, domain, saved))
        answer = self.answers.pop(0)
        if isinstance(answer, Exception):
            raise answer
        return answer


async def call(srv, name, **args):
    return (await srv.call_tool(name, args))[0].text


async def test_each_domain_gets_its_own_login(tmp_path, monkeypatch, fake_api):
    srv, kr = load_server(tmp_path, monkeypatch, fake_api)
    window = Window([PromptResult("id-firma", "secret-a", "FirmA", False),
                     PromptResult("id-firmb", "secret-b", "FirmB", True)])
    srv.credential_prompt_fn = window

    reply = await call(srv, "select_environment", environment="Stage", domain="FirmA")
    assert "domain FIRMA" in reply and "✅ Logged in" in reply and "this session only" in reply
    reply = await call(srv, "select_environment", environment="Stage", domain="FirmB")
    assert "domain FIRMB" in reply and "Login remembered on this computer" in reply

    ids = [fake_api.body(r)["ClientID"] for r in fake_api.calls("/Authenticate/GetToken")]
    assert ids == ["id-firma", "id-firmb"]  # FirmA's login is never used for FirmB
    assert [c[1] for c in window.calls] == ["FIRMA", "FIRMB"]
    # Only FirmB was remembered; nothing secret written to project files
    assert kr.store[("sureprep-binder-mcp-stage-FIRMB", "client_secret")] == "secret-b"
    assert ("sureprep-binder-mcp-stage-FIRMA", "client_secret") not in kr.store
    assert "FIRMB" in credentials.saved_domains("stage")

    # Back to FirmA in the same session: no window (session login), back to FirmB later: no window (remembered)
    await call(srv, "select_environment", environment="Stage", domain="FirmA")
    credentials._SESSION.clear()  # simulate a Claude Desktop restart
    reply = await call(srv, "select_environment", environment="Stage", domain="FirmB")
    assert "✅ Logged in" in reply and len(window.calls) == 2
    sys.modules.pop("mcp_server", None)


async def test_failed_login_is_not_kept_or_saved(tmp_path, monkeypatch, fake_api):
    srv, kr = load_server(tmp_path, monkeypatch, fake_api)
    fake_api.routes["/V7/Authenticate/GetToken"] = lambda r: httpx.Response(401, json={"Message": "Unauthorized"})
    srv.credential_prompt_fn = Window([PromptResult("bad", "wrong", "", True)])
    reply = await call(srv, "select_environment", environment="PROD")
    assert "❌ Login to PROD failed" in reply and "re-enter credentials" in reply
    assert kr.store == {} and credentials._SESSION == {}
    sys.modules.pop("mcp_server", None)


async def test_cancel_and_no_window_send_nothing(tmp_path, monkeypatch, fake_api):
    srv, _ = load_server(tmp_path, monkeypatch, fake_api)
    srv.credential_prompt_fn = Window([None, PromptUnavailable("no display")])
    assert "Login cancelled" in await call(srv, "select_environment", environment="Stage")
    reply = await call(srv, "authenticate")
    assert "could not open" in reply and "store_credentials.py --env stage" in reply
    assert fake_api.requests == []
    sys.modules.pop("mcp_server", None)


async def test_reenter_and_forget(tmp_path, monkeypatch, fake_api):
    srv, kr = load_server(tmp_path, monkeypatch, fake_api)
    window = Window([PromptResult("old-id", "old", "FirmA", True), PromptResult("new-id", "new", "FirmA", True)])
    srv.credential_prompt_fn = window
    await call(srv, "select_environment", environment="Stage", domain="FirmA")
    reply = await call(srv, "authenticate", reenter_credentials=True)  # change the login
    assert "✅ Logged in" in reply and len(window.calls) == 2
    assert kr.store[("sureprep-binder-mcp-stage-FIRMA", "client_id")] == "new-id"
    assert fake_api.body(fake_api.calls("/Authenticate/GetToken")[-1])["ClientID"] == "new-id"

    reply = await call(srv, "forget_credentials", environment="stage", domain="FirmA")
    assert "forgotten" in reply and ("sureprep-binder-mcp-stage-FIRMA", "client_id") not in kr.store
    sys.modules.pop("mcp_server", None)


async def test_domain_typed_in_window_is_used(tmp_path, monkeypatch, fake_api):
    srv, _ = load_server(tmp_path, monkeypatch, fake_api)
    srv.credential_prompt_fn = Window([PromptResult("id", "s", "Firm C", False)])
    reply = await call(srv, "select_environment", environment="Stage")
    assert "domain FIRM-C" in reply and srv.settings.domain == "FIRM-C" and srv.settings.scope == "stage-firm-c"
    sys.modules.pop("mcp_server", None)


async def test_records_are_kept_per_domain(tmp_path, settings, make_client, fake_api):
    from openpyxl import Workbook
    from processor import BinderProcessor

    folder = tmp_path / "drop"
    folder.mkdir()
    wb = Workbook()
    ws = wb.active
    ws.append(["unique_Identifier", "email", "locator_No", "service_Type_ID", "template_ID", "office_Location_ID"])
    ws.append([1, "a@b.com", "A1", 3, 1, 2])
    wb.save(folder / "Bulk Binder Creation.xlsx")
    (folder / "A1_W2.pdf").write_bytes(b"%PDF")
    proc = BinderProcessor(make_client(), settings)
    settings.apply_environment(settings.profiles["stage"], "FIRMA")
    first = await proc.run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "manual", archive=False)
    settings.apply_environment(settings.profiles["stage"], "FIRMB")
    second = await proc.run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "manual", archive=False)
    assert first.run_id.startswith("STAGE-FIRMA-") and second.consumed  # FirmA's run does not block FirmB
    assert proc.latest_binder_for_locator("A1")["run_id"] == second.run_id
    settings.apply_environment(settings.profiles["stage"], "FIRMA")
    assert proc.latest_binder_for_locator("A1")["run_id"] == first.run_id  # never another firm's binder


async def test_log_off_then_choose_another_domain(tmp_path, monkeypatch, fake_api):
    srv, kr = load_server(tmp_path, monkeypatch, fake_api)
    window = Window([PromptResult("id-a", "sa", "FirmA", True), PromptResult("id-b", "sb", "FirmB", False),
                     PromptResult("id-b2", "sb2", "FirmB", False)])
    srv.credential_prompt_fn = window

    await call(srv, "select_environment", environment="Prod", domain="FirmA")
    reply = await call(srv, "log_off")
    assert "Logged off from PROD / domain FIRMA" in reply and "kept" in reply
    assert srv.settings.profile is None and not srv.client.is_authenticated
    assert ("sureprep-binder-mcp-prod-FIRMA", "client_secret") in kr.store  # remembered login kept
    # Everything SurePrep-related is blocked until the user chooses again
    gated = await call(srv, "validate_bulk_file")
    assert "You logged off from PROD / domain FIRMA" in gated and "ASK THE USER" in gated
    assert "already logged off" in await call(srv, "log_off")

    # Another environment + domain: its own login window
    reply = await call(srv, "select_environment", environment="Stage", domain="FirmB")
    assert "✅ Logged in to STAGE / domain FIRMB" in reply
    reply = await call(srv, "log_off")
    assert "session only and has been forgotten" in reply
    assert ("stage", "FIRMB") not in credentials._SESSION
    await call(srv, "select_environment", environment="Stage", domain="FirmB")
    assert len(window.calls) == 3  # session-only login really was dropped at log off

    # Back to Prod FirmA: remembered login, no window
    await call(srv, "select_environment", environment="Prod", domain="FirmA")
    assert len(window.calls) == 3 and srv.settings.domain == "FIRMA"
    reply = await call(srv, "log_off", forget_saved_login=True)
    assert "deleted from this computer" in reply
    assert ("sureprep-binder-mcp-prod-FIRMA", "client_secret") not in kr.store
    sys.modules.pop("mcp_server", None)


async def test_log_off_refused_during_run_and_automation(tmp_path, monkeypatch, fake_api):
    srv, _ = load_server(tmp_path, monkeypatch, fake_api)
    srv.credential_prompt_fn = Window([PromptResult("id", "s", "", False)])
    await call(srv, "select_environment", environment="Stage")

    await srv.processor.lock.acquire()
    try:
        assert "run is in progress" in await call(srv, "log_off")
        assert srv.settings.profile is not None
    finally:
        srv.processor.lock.release()

    import asyncio
    monkeypatch.setattr(srv.scheduler, "task", asyncio.get_running_loop().create_task(asyncio.sleep(60)))
    reply = await call(srv, "log_off")
    assert "Folder automation is running" in reply and srv.settings.profile is not None
    reply = await call(srv, "log_off", stop_automation=True)
    assert "Logged off from STAGE" in reply and srv.settings.profile is None
    sys.modules.pop("mcp_server", None)

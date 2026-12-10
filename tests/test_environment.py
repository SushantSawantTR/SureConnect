"""Per-session environment selection: gate, switching, expiry, Prod/Stage contract differences."""
import importlib
import sys
from datetime import datetime, timedelta

import httpx
from openpyxl import Workbook

import credentials
from config import load_settings, resolve_environment_name
from credentials import ClientCredentials
from environment import EnvironmentSession
from processor import BinderProcessor
from sureprep_client import SurePrepV7Client


def fresh_settings(tmp_path, monkeypatch, allowed="stage,prod"):
    monkeypatch.setenv("SUREPREP_LOG_DIR", str(tmp_path / "logs"))
    monkeypatch.setenv("SUREPREP_FILE_STABLE_SECONDS", "0")
    monkeypatch.setenv("SUREPREP_ALLOWED_ENVS", allowed)
    return load_settings()


def prod_aware_api(fake_api):
    """GetToken answers like each real environment: Stage lower-case keys, Prod PascalCase."""
    def token(request):
        if request.url.host == "api.sureprep.com":
            return httpx.Response(200, json={"Token": "prod-token", "TokenExpiry": "2099-01-01T00:00:00.000Z"})
        return httpx.Response(200, json={"token": "stage-token", "tokenExpiry": "2099-01-01T00:00:00.000Z"})
    fake_api.routes["/V7/Authenticate/GetToken"] = token
    return fake_api


def make_session(settings, client, busy=lambda: None):
    return EnvironmentSession(settings, busy=busy, on_switch=client.reset)


def test_nothing_selected_at_start(tmp_path, monkeypatch):
    s = fresh_settings(tmp_path, monkeypatch)
    assert s.profile is None and s.environment is None
    assert s.label == "NO ENVIRONMENT SELECTED"


def test_user_wording_is_understood():
    for text, expected in [("Prod env", "prod"), ("Production", "prod"), ("PROD", "prod"), ("prod environment", "prod"),
                           ("Stage", "stage"), ("stage env.", "stage"), ("Staging", "stage"), ("Dev env", None)]:
        assert resolve_environment_name(text) == expected, text


async def test_client_refuses_to_call_without_environment(tmp_path, monkeypatch, fake_api):
    s = fresh_settings(tmp_path, monkeypatch)
    client = SurePrepV7Client(s, lambda: ClientCredentials("a", "b", "t"), transport=httpx.MockTransport(fake_api.handler))
    result = await client.authenticate()
    assert not result.success and "select_environment" in result.message
    assert fake_api.requests == []


async def test_prod_selection_uses_prod_host_token_format_and_binder_Id(tmp_path, monkeypatch, fake_api):
    s = fresh_settings(tmp_path, monkeypatch)
    api = prod_aware_api(fake_api)
    client = SurePrepV7Client(s, lambda: ClientCredentials("a", "b", "t"), transport=httpx.MockTransport(api.handler))
    ok, banner = make_session(s, client).select("Prod env")
    assert ok and "PROD" in banner and s.is_production

    assert (await client.authenticate()).success
    assert str(api.calls("/Authenticate/GetToken")[0].url) == "https://api.sureprep.com/V7/Authenticate/GetToken"

    doc = tmp_path / "X_W2.pdf"
    doc.write_bytes(b"%PDF")
    assert (await client.upload_document(41900001, doc)).success
    upload = api.calls("/Binder/UploadBinderDocuments")[0]
    assert upload.url.host == "api.sureprep.com"
    assert dict(upload.url.params)["binder_Id"] == "41900001"
    assert upload.headers["Authorization"] == "Bearer prod-token"


async def test_stage_selection_uses_stage_host_and_binder_id(tmp_path, monkeypatch, fake_api):
    s = fresh_settings(tmp_path, monkeypatch)
    api = prod_aware_api(fake_api)
    client = SurePrepV7Client(s, lambda: ClientCredentials("a", "b", "t"), transport=httpx.MockTransport(api.handler))
    assert make_session(s, client).select("stage")[0]
    doc = tmp_path / "X_W2.pdf"
    doc.write_bytes(b"%PDF")
    assert (await client.upload_document(1, doc)).success
    upload = api.calls("/Binder/UploadBinderDocuments")[0]
    assert upload.url.host == "apistage.sureprep.com" and "binder_id" in dict(upload.url.params)
    assert upload.headers["Authorization"] == "Bearer stage-token"
    assert not s.is_production


async def test_switching_discards_token_and_uses_new_environment_credentials(tmp_path, monkeypatch, fake_api):
    s = fresh_settings(tmp_path, monkeypatch)
    api = prod_aware_api(fake_api)
    seen = []

    def provider():
        seen.append(s.environment)
        return ClientCredentials(f"id-{s.environment}", "secret", "t")

    client = SurePrepV7Client(s, provider, transport=httpx.MockTransport(api.handler))
    session = make_session(s, client)
    session.select("stage")
    await client.create_binder({"Locator_No": "A"})
    session.select("prod")
    assert not client.is_authenticated  # stage token is never reused on prod
    await client.create_binder({"Locator_No": "B"})
    creates = api.calls("/Binder/CreateBinder")
    assert creates[0].url.host == "apistage.sureprep.com" and creates[0].headers["Authorization"] == "Bearer stage-token"
    assert creates[1].url.host == "api.sureprep.com" and creates[1].headers["Authorization"] == "Bearer prod-token"
    assert seen == ["stage", "prod"]
    assert api.body(api.calls("/Authenticate/GetToken")[1])["ClientID"] == "id-prod"


def test_switch_blocked_while_busy(tmp_path, monkeypatch, fake_api):
    s = fresh_settings(tmp_path, monkeypatch)
    client = SurePrepV7Client(s, lambda: None, transport=httpx.MockTransport(fake_api.handler))
    session = make_session(s, client, busy=lambda: "folder automation is running")
    assert session.select("stage")[0]  # first selection is always allowed
    ok, message = session.select("prod")
    assert not ok and "automation is running" in message and s.environment == "stage"
    assert session.select("stage")[0]  # re-confirming the same environment is fine


def test_unknown_and_disabled_environments_rejected(tmp_path, monkeypatch, fake_api):
    s = fresh_settings(tmp_path, monkeypatch, allowed="stage")
    session = make_session(s, SurePrepV7Client(s, lambda: None))
    assert "Unknown environment" in session.select("dev")[1]
    ok, message = session.select("prod")
    assert not ok and "not enabled on this computer" in message
    assert s.profile is None


def test_selection_expires_when_idle_but_not_during_automation(tmp_path, monkeypatch, fake_api):
    s = fresh_settings(tmp_path, monkeypatch)
    client = SurePrepV7Client(s, lambda: None)
    busy = {"reason": None}
    session = make_session(s, client, busy=lambda: busy["reason"])
    session.select("prod")
    later = datetime.now() + timedelta(minutes=31)

    busy["reason"] = "folder automation is running"
    assert session.check_active(now=later)  # held while automation runs

    busy["reason"] = None
    assert not session.check_active(now=later)
    assert s.profile is None and "expired" in session.gate_message()
    assert "ASK THE USER" in session.gate_message()


def test_credentials_env_vars_are_environment_specific(monkeypatch):
    monkeypatch.setattr(credentials, "_keyring", lambda: None)
    monkeypatch.setenv("SUREPREP_CLIENT_ID_STAGE", "stage-id")
    monkeypatch.setenv("SUREPREP_CLIENT_SECRET_STAGE", "stage-secret")
    assert credentials.load_credentials("stage").client_id == "stage-id"
    assert credentials.load_credentials("prod") is None  # Stage credentials are never offered to Prod


async def test_ledger_and_run_ids_are_per_environment(tmp_path, monkeypatch, fake_api):
    s = fresh_settings(tmp_path, monkeypatch)
    client = SurePrepV7Client(s, lambda: ClientCredentials("a", "b", "t"), transport=httpx.MockTransport(fake_api.handler))
    session = make_session(s, client)
    folder = tmp_path / "drop"
    folder.mkdir()
    wb = Workbook()
    ws = wb.active
    ws.append(["unique_Identifier", "email", "locator_No", "service_Type_ID", "template_ID", "office_Location_ID"])
    ws.append([1, "a@b.com", "A1", 3, 1, 2])
    wb.save(folder / "Bulk Binder Creation.xlsx")
    (folder / "A1_W2.pdf").write_bytes(b"%PDF")
    proc = BinderProcessor(client, s)

    session.select("stage")
    stage_run = await proc.run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "manual", archive=False)
    assert stage_run.run_id.startswith("STAGE-") and stage_run.submitted == 1
    session.select("prod")
    prod_run = await proc.run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "manual", archive=False)
    assert prod_run.run_id.startswith("PROD-") and prod_run.consumed  # not blocked by the Stage run
    assert (tmp_path / "logs" / "processed_files_stage.json").exists()
    assert (tmp_path / "logs" / "processed_files_prod.json").exists()


async def test_mcp_tools_are_gated_until_user_selects(tmp_path, monkeypatch, fake_api):
    monkeypatch.setenv("SUREPREP_LOG_DIR", str(tmp_path / "logs"))
    monkeypatch.setattr(credentials, "_keyring", lambda: None)
    sys.modules.pop("mcp_server", None)
    server_module = importlib.import_module("mcp_server")
    monkeypatch.setattr(server_module, "STATE_FILE", tmp_path / "server_state.json")
    api = prod_aware_api(fake_api)
    server_module.client._transport = httpx.MockTransport(api.handler)
    from credential_prompt import PromptResult
    srv_mod = server_module
    srv_mod.credential_prompt_fn = lambda who, domain, timeout, saved: PromptResult("a", "b", domain, False)

    assert "ask the user which sureprep environment" in server_module.SERVER_INSTRUCTIONS.lower()
    for tool in ("authenticate", "validate_bulk_file", "create_bulk_binders", "enable_automation"):
        reply = (await server_module.call_tool(tool, {"interval_minutes": 5}))[0].text
        assert "No SurePrep environment is selected" in reply, tool
    assert api.requests == []

    status = (await server_module.call_tool("check_automation_status", {}))[0].text
    assert "NO ENVIRONMENT SELECTED" in status

    reply = (await server_module.call_tool("select_environment", {"environment": "PROD"}))[0].text
    assert "🔴 PROD - https://api.sureprep.com/V7" in reply and "✅ Logged in" in reply
    assert "REAL binders" in reply

    folder = tmp_path / "f"
    folder.mkdir()
    await server_module.call_tool("set_folder_path", {"folder_path": str(folder)})
    blocked = (await server_module.call_tool("create_bulk_binders", {}))[0].text
    assert "confirm_production=true" in blocked  # Prod still needs per-action confirmation
    sys.modules.pop("mcp_server", None)

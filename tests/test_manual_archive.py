"""Runs started in chat archive the Excel and documents by default (like automation) - and never delete them."""
import importlib
import sys

import httpx
from openpyxl import Workbook

import credentials
from credential_prompt import PromptResult

HEADERS = ["unique_Identifier", "email", "locator_No", "service_Type_ID", "template_ID", "office_Location_ID"]


def load(tmp_path, monkeypatch, fake_api, archive_env=None):
    from test_credentials_popup import FakeKeyring, Window

    monkeypatch.setenv("SUREPREP_LOG_DIR", str(tmp_path / "logs"))
    if archive_env is not None:
        monkeypatch.setenv("SUREPREP_MANUAL_ARCHIVE", archive_env)
    monkeypatch.setattr(credentials, "_keyring", lambda: FakeKeyring())
    sys.modules.pop("mcp_server", None)
    srv = importlib.import_module("mcp_server")
    monkeypatch.setattr(srv, "STATE_FILE", tmp_path / "state.json")
    srv.client._transport = httpx.MockTransport(fake_api.handler)
    srv.credential_prompt_fn = Window([PromptResult("id", "s", "", False)])
    return srv


def make_drop(tmp_path, name="drop"):
    folder = tmp_path / name
    folder.mkdir()
    wb = Workbook()
    wb.active.append(HEADERS)
    wb.active.append(["U1", "a@b.com", "OK1", 3, 577872, 2456])
    wb.active.append(["U2", "a@b.com", "NODOC", 3, 577872, 2456])
    wb.save(folder / "Bulk Binder Creation.xlsx")
    (folder / "OK1_W2.pdf").write_bytes(b"%PDF-1.4")
    return folder


async def run(srv, folder, **args):
    await srv.call_tool("select_environment", {"environment": "Stage"})
    await srv.call_tool("set_folder_path", {"folder_path": str(folder)})
    return (await srv.call_tool("create_bulk_binders", args))[0].text


async def test_chat_run_archives_by_default(tmp_path, monkeypatch, fake_api):
    srv = load(tmp_path, monkeypatch, fake_api)
    folder = make_drop(tmp_path)
    reply = await run(srv, folder)
    assert "Archive folder:" in reply
    assert not (folder / "Bulk Binder Creation.xlsx").exists() and not (folder / "OK1_W2.pdf").exists()
    run_dir = next((folder / "Archive").iterdir())
    assert (run_dir / "Processed" / "OK1_W2.pdf").exists()  # moved, not deleted
    assert (run_dir / "Bulk Binder Creation.xlsx").exists() and (run_dir / "Results.xlsx").exists()
    assert (run_dir / "Failed" / "Retry - Bulk Binder Creation.xlsx").exists()  # the row without documents
    sys.modules.pop("mcp_server", None)


async def test_files_stay_when_asked_or_configured(tmp_path, monkeypatch, fake_api):
    srv = load(tmp_path, monkeypatch, fake_api)
    folder = make_drop(tmp_path, "a")
    await run(srv, folder, archive_files=False)
    assert (folder / "Bulk Binder Creation.xlsx").exists() and (folder / "OK1_W2.pdf").exists()
    assert not (folder / "Archive").exists()
    sys.modules.pop("mcp_server", None)

    srv = load(tmp_path, monkeypatch, fake_api, archive_env="0")
    folder = make_drop(tmp_path, "b")
    await run(srv, folder)
    assert (folder / "OK1_W2.pdf").exists() and not (folder / "Archive").exists()
    sys.modules.pop("mcp_server", None)

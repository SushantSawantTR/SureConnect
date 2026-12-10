"""Binder details pasted in chat + attached documents -> preview, then create (same pipeline as bulk)."""
import sys

import pytest

import chat_request
from test_domain_excel import CCH, add_lookups
from test_manual_archive import load

PASTED = ("unique_Identifier\temail\tlocator_No\tservice_Type_ID\ttemplate_ID\toffice_Location_ID\thas_Leadsheet\tIsProcessedByAdditive\n"
          f"ADD24Nov263\tsushant@example.com\tADD24Nov263\tOutsource Offshore\t{CCH}\tIrvine\t1\t1\n")


# ------------------------------------------------------------------ parsing
def test_parse_tab_table_csv_and_field_value_lines():
    headers, rows = chat_request.parse_pasted(PASTED)
    assert headers[0] == "unique_Identifier" and rows[0]["template_ID"] == CCH and rows[0]["IsProcessedByAdditive"] == "1"
    _, rows = chat_request.parse_pasted("locator_No,email,unique_Identifier\nL1,a@b.com,U1\nL2,c@d.com,U2")
    assert [r["locator_No"] for r in rows] == ["L1", "L2"]
    _, rows = chat_request.parse_pasted("| locator_No | email |\n|---|---|\n| L1 | a@b.com |")  # markdown table
    assert rows[0] == {"locator_No": "L1", "email": "a@b.com"}
    _, rows = chat_request.parse_pasted("locator_No: L9\nemail: x@y.com\nservice_Type_ID: SPbinder")
    assert rows == [{"locator_No": "L9", "email": "x@y.com", "service_Type_ID": "SPbinder"}]


def test_parse_errors_are_readable():
    for text, expected in (("", "No binder details"), ("just some words", "Could not read"),
                           ("locator_No\temail", "Only a header row"), ("locator_No\temail\nL1", "has 1 values")):
        with pytest.raises(ValueError, match=expected):
            chat_request.parse_pasted(text)


def test_values_kept_exactly(tmp_path):
    _, rows = chat_request.parse_pasted("locator_No\tclient_ID\nL1\t000123")
    chat_request.write_request(tmp_path / "r.xlsx", ["locator_No", "client_ID"], rows)
    from excel_io import read_rows
    _, read = read_rows(tmp_path / "r.xlsx")
    assert read[0][1]["client_ID"] == "000123"  # leading zeros survive


# ------------------------------------------------------------------ tools
async def start(tmp_path, monkeypatch, fake_api, env="Stage"):
    monkeypatch.setenv("SUREPREP_CHAT_UPLOAD_DIR", str(tmp_path / "ChatUploads"))
    srv = load(tmp_path, monkeypatch, fake_api)
    add_lookups(fake_api)
    await srv.call_tool("select_environment", {"environment": env})
    reply = (await srv.call_tool("prepare_chat_upload", {"Locator_No": "ADD24Nov263"}))[0].text
    folder = (tmp_path / "ChatUploads").iterdir().__next__()
    assert str(folder) in reply and folder.name.endswith("ADD24Nov263")
    (folder / "W2.pdf").write_bytes(b"%PDF-1.4 w2")  # as attached in chat, no locator prefix
    return srv, folder


async def chat(srv, folder, **args):
    return (await srv.call_tool("create_binders_from_chat", {"pasted_text": PASTED, "documents_folder": str(folder), **args}))[0].text


async def test_preview_then_go_creates_one_binder(tmp_path, monkeypatch, fake_api):
    srv, folder = await start(tmp_path, monkeypatch, fake_api)
    preview = await chat(srv, folder)
    assert "dry run" in preview and "READY - NEW binder · Additive 1" in preview
    assert "W2.pdf → ADD24Nov263_W2.pdf" in preview  # single binder: prefix added
    assert "office location 'Irvine' → 21741" in preview and "BinderTypeId 1 (from the template)" in preview
    assert not fake_api.calls("/Binder/CreateBinder")  # preview sends nothing

    done = await chat(srv, folder, preview=False)
    assert "SUBMITTED" in done and " s" in done
    body = fake_api.body(fake_api.calls("/Binder/CreateBinder")[0])
    assert body["Template_Id"] == 41947001 and body["Has_Leadsheet"] == 1 and body["Office_Location_Id"] == 21741
    submit = fake_api.body(fake_api.calls("/Binder/SubmitBinder")[0])
    assert submit["IsProcessedByAdditive"] == 1
    archive = next((folder / "Archive").iterdir())
    assert (archive / "Processed" / "ADD24Nov263_W2.pdf").exists() and (archive / "Results.xlsx").exists()

    # the same request again is refused (no duplicate binder)
    (folder / "W2.pdf").write_bytes(b"%PDF-1.4 w2")
    again = await chat(srv, folder, preview=False)
    assert "already created binders" in again and len(fake_api.calls("/Binder/CreateBinder")) == 1
    sys.modules.pop("mcp_server", None)


async def test_prod_needs_confirmation_and_unknown_names_are_caught(tmp_path, monkeypatch, fake_api):
    from credential_prompt import PromptResult
    from test_credentials_popup import Window

    monkeypatch.setenv("SUREPREP_CHAT_UPLOAD_DIR", str(tmp_path / "ChatUploads"))
    srv = load(tmp_path, monkeypatch, fake_api)
    srv.credential_prompt_fn = Window([PromptResult("id", "s", "", False)])
    add_lookups(fake_api)
    await srv.call_tool("select_environment", {"environment": "Prod"})
    await srv.call_tool("prepare_chat_upload", {})
    folder = next((tmp_path / "ChatUploads").iterdir())
    (folder / "W2.pdf").write_bytes(b"%PDF")
    bad = PASTED.replace("Irvine", "California")
    preview = (await srv.call_tool("create_binders_from_chat", {"pasted_text": bad, "documents_folder": str(folder)}))[0].text
    assert "INVALID" in preview and "'California' is not an office location" in preview and "PROD" in preview
    blocked = (await srv.call_tool("create_binders_from_chat", {"pasted_text": PASTED, "documents_folder": str(folder),
                                                                 "preview": False}))[0].text
    assert "confirm_production=true" in blocked and not fake_api.calls("/Binder/CreateBinder")
    sys.modules.pop("mcp_server", None)


async def test_limits_and_missing_folder(tmp_path, monkeypatch, fake_api):
    srv, folder = await start(tmp_path, monkeypatch, fake_api)
    missing = (await srv.call_tool("create_binders_from_chat", {"pasted_text": PASTED, "documents_folder": str(tmp_path / "nope")}))[0].text
    assert "does not exist" in missing
    many = "locator_No\temail\n" + "\n".join(f"L{i}\ta@b.com" for i in range(21))
    too_many = (await srv.call_tool("create_binders_from_chat", {"pasted_text": many, "documents_folder": str(folder)}))[0].text
    assert "at most 20" in too_many
    sys.modules.pop("mcp_server", None)


async def test_drop_box_and_automation_untouched(tmp_path, monkeypatch, fake_api):
    srv, folder = await start(tmp_path, monkeypatch, fake_api)
    assert srv.settings.chat_upload_dir != srv.current_folder()
    assert "ChatUploads" in str(folder)
    sys.modules.pop("mcp_server", None)

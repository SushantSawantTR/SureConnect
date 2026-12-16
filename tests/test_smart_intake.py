"""v2.16 Smart document intake (option A): local PDF text -> client suggestions; preview, apply, undo; nothing shown/sent."""
import logging
import sys

from openpyxl import Workbook
from reportlab.pdfgen import canvas

import smart_intake

HEADERS = ["unique_Identifier", "email", "locator_No", "service_Type_ID", "template_ID", "office_Location_ID",
           "first_Name", "last_Name", "taxPayer_SSN", "spouseFirstName", "spouseLastName", "Spouse_SSN"]
ROWS = [["U-1", "a@x.test", "LOCA1", 1, 2, 3, "Jane", "Rivera", "123-45-6789", "", "", ""],
        ["U-2", "b@x.test", "LOCB2", 1, 2, 3, "Raj", "Patel", "987-65-4321", "Mira", "Patel", "555-44-3333"],
        ["U-3", "c@x.test", "LOCC3", 1, 2, 3, "Ann", "Rivera", "", "", "", ""]]


def pdf(path, lines):
    c = canvas.Canvas(str(path))
    y = 800
    for line in lines:
        c.drawString(50, y, line)
        y -= 20
    c.save()


def drop(tmp_path):
    folder = tmp_path / "drop"
    folder.mkdir()
    wb = Workbook()
    wb.active.append(HEADERS)
    for r in ROWS:
        wb.active.append(r)
    wb.save(folder / "Bulk Binder Creation.xlsx")
    pdf(folder / "scan001.pdf", ["Form W-2 Wage and Tax Statement 2025", "Employee SSN XXX-XX-6789", "JANE RIVERA"])
    pdf(folder / "brokerage.pdf", ["Form 1099-DIV Dividends and Distributions", "Recipient: Mira Patel", "TIN 555443333"])
    pdf(folder / "rivera_k1.pdf", ["Schedule K-1 (Form 1065)", "Partner: Rivera"])  # two Riveras -> unsure
    pdf(folder / "LOCA1_already.pdf", ["Form 1098 Mortgage Interest", "Jane Rivera"])  # already named -> not touched
    c = canvas.Canvas(str(folder / "photo.pdf"))  # no text, like a scan
    c.rect(10, 10, 100, 100)
    c.save()
    (folder / "letter.docx").write_bytes(b"PK")
    return folder


def test_matching_rules(tmp_path):
    folder = drop(tmp_path)
    from excel_io import read_rows
    _, rows = read_rows(folder / "Bulk Binder Creation.xlsx")
    plan = smart_intake.build_plan(folder, rows, folder / "Bulk Binder Creation.xlsx")
    by = {s.path.name: s for s in plan.items}
    assert "LOCA1_already.pdf" not in by and "Bulk Binder Creation.xlsx" not in by
    w2 = by["scan001.pdf"]
    assert w2.kind == "match" and w2.locator == "LOCA1" and w2.doc_type == "W-2"
    assert w2.new_name == "LOCA1_W-2 - scan001.pdf" and "SSN last 4" in w2.signals
    div = by["brokerage.pdf"]
    assert div.kind == "match" and div.locator == "LOCB2" and div.signals == ["full SSN", "first + last name"] and div.doc_type == "1099-DIV"
    k1 = by["rivera_k1.pdf"]
    assert k1.kind == "unsure" and set(k1.candidates) == {"LOCA1", "LOCC3"} and k1.doc_type == "K-1"
    assert by["photo.pdf"].kind == "no text" and by["letter.docx"].kind == "not a PDF"


async def test_tool_preview_apply_undo_never_shows_text(tmp_path, monkeypatch, fake_api, caplog):
    from test_manual_archive import load

    caplog.set_level(logging.DEBUG)
    folder = drop(tmp_path)
    srv = load(tmp_path, monkeypatch, fake_api)
    try:
        preview = (await srv.call_tool("sort_documents", {"folder": str(folder)}))[0].text  # works without an environment
        assert "read on this PC only" in preview and "scan001.pdf → LOCA1_W-2 - scan001.pdf" in preview
        assert "matched on: SSN last 4" in preview and "rivera_k1.pdf - not sure (closest:" in preview
        assert "photo.pdf - no readable text" in preview and "letter.docx - not a PDF" in preview
        for secret in ("6789", "123-45", "555443333", "Wage and Tax", "Mira"):
            assert secret not in preview and secret not in caplog.text
        assert not fake_api.requests  # nothing goes to SurePrep (or anywhere)
        assert (folder / "scan001.pdf").exists()  # preview renames nothing
        plan_id = list(smart_intake.PLANS)[-1]
        applied = (await srv.call_tool("sort_documents", {"apply_plan_id": plan_id}))[0].text
        assert "Renamed 2 of 2" in applied
        assert (folder / "LOCA1_W-2 - scan001.pdf").exists() and (folder / "LOCB2_1099-DIV - brokerage.pdf").exists()
        assert (folder / "rivera_k1.pdf").exists()  # unsure ones are left alone
        assert "already applied" in (await srv.call_tool("sort_documents", {"apply_plan_id": plan_id}))[0].text
        undone = (await srv.call_tool("sort_documents", {"undo_plan_id": plan_id}))[0].text
        assert "Undid 2 of 2" in undone and (folder / "scan001.pdf").exists() and (folder / "brokerage.pdf").exists()
    finally:
        sys.modules.pop("mcp_server", None)


async def test_changed_file_and_existing_target_are_skipped(tmp_path, monkeypatch, fake_api):
    from test_manual_archive import load

    folder = drop(tmp_path)
    srv = load(tmp_path, monkeypatch, fake_api)
    try:
        await srv.call_tool("sort_documents", {"folder": str(folder)})
        plan_id = list(smart_intake.PLANS)[-1]
        (folder / "brokerage.pdf").write_bytes(b"%PDF changed")
        (folder / "LOCA1_W-2 - scan001.pdf").write_bytes(b"x")
        applied = (await srv.call_tool("sort_documents", {"apply_plan_id": plan_id}))[0].text
        assert "Renamed 0 of 2" in applied and "changed since the preview" in applied and "already exists" in applied
        assert (folder / "scan001.pdf").exists() and (folder / "brokerage.pdf").exists()
    finally:
        sys.modules.pop("mcp_server", None)


async def test_no_excel(tmp_path, monkeypatch, fake_api):
    from test_manual_archive import load

    folder = tmp_path / "empty"
    folder.mkdir()
    srv = load(tmp_path, monkeypatch, fake_api)
    try:
        assert "No bulk Excel" in (await srv.call_tool("sort_documents", {"folder": str(folder)}))[0].text
    finally:
        sys.modules.pop("mcp_server", None)

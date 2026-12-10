"""Time taken per binder (create -> uploads -> submit) and per run: chat lines, Results.xlsx, history, export."""
from pathlib import Path

from openpyxl import Workbook, load_workbook

from processor import BinderProcessor, format_seconds

HEADERS = ["unique_Identifier", "email", "locator_No", "service_Type_ID", "template_ID", "office_Location_ID"]


def make_folder(tmp_path):
    folder = tmp_path / "drop"
    folder.mkdir()
    wb = Workbook()
    wb.active.append(HEADERS)
    wb.active.append(["U1", "a@b.com", "OK1", 3, 577872, 2456])
    wb.active.append(["U2", "a@b.com", "OK2", 3, 577872, 2456])
    wb.save(folder / "Bulk Binder Creation.xlsx")
    for name in ("OK1_W2.pdf", "OK1_1099.pdf", "OK2_W2.pdf"):
        (folder / name).write_bytes(b"%PDF-1.4")
    return folder


def test_format_seconds():
    assert format_seconds(12.44) == "12.4 s" and format_seconds(136) == "2 min 16 s" and format_seconds(None) == "-"


async def test_each_binder_and_the_run_are_timed(tmp_path, settings, make_client, fake_api):
    folder = make_folder(tmp_path)
    processor = BinderProcessor(make_client(), settings)
    report = await processor.run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "manual", archive=False)
    assert report.submitted == 2
    for outcome in report.outcomes:
        assert outcome.seconds is not None and outcome.seconds >= 0
        assert outcome.line().endswith(" s")  # "... (2/2 docs) · 0.0 s"
    assert report.duration_seconds is not None
    assert "Total time:" in report.summary() and "for 2 binders" in report.summary()

    ws = load_workbook(report.results_file)["Results"]
    headers = [c.value for c in ws[1]]
    assert headers[:9] == ["Excel row", "Locator_No", "Unique_Identifier", "Status", "Binder ID", "Documents uploaded",
                           "Documents", "Error", "Warnings"]  # existing columns unchanged
    assert headers[9] == "Time taken (s)" and ws.cell(row=2, column=10).value is not None

    record = processor.read_history(1)[0]
    assert record["duration_seconds"] is not None and record["binders"][0]["seconds"] is not None
    binders, runs = processor.export_rows()
    assert binders[0]["Time taken (s)"] is not None and runs[0]["Total time (s)"] is not None


async def test_dry_run_has_no_times(tmp_path, settings, make_client, fake_api):
    folder = make_folder(tmp_path)
    report = BinderProcessor(make_client(), settings).validate_file(folder / "Bulk Binder Creation.xlsx", folder)
    assert all(o.seconds is None for o in report.outcomes) and "Total time" not in report.summary()
    assert Path(folder / "Bulk Binder Creation.xlsx").exists()

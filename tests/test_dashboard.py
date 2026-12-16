"""v2.11 team dashboard: numbers from run history, estimate only when manual minutes are known, no personal data."""
from datetime import date

import dashboard


def b(finished, status="SUBMITTED", mode="create", seconds=10.0, env="STAGE", domain="ADDITIVE-01", binder=730001,
      docs=2, error=None, locator="LOC1"):
    return {"Finished": finished, "Environment": env, "Domain": domain, "Run ID": "R", "Trigger": "manual",
            "Locator_No": locator, "Binder ID": binder if status in ("SUBMITTED", "UPLOADED", "SUBMIT_FAILED") else None,
            "Mode": mode, "Status": status, "Documents uploaded": docs, "Error": error, "Time taken (s)": seconds}


ROWS = [
    b("2026-12-02T10:00:00", seconds=8.0),
    b("2026-12-02T11:00:00", seconds=12.0, binder=730002),
    b("2026-12-05T09:00:00", seconds=16.0, env="PROD", domain="ADDITIVE-01", binder=49795587),
    b("2026-12-06T09:00:00", mode="add", seconds=5.0, binder=730001, docs=1),
    b("2026-12-07T09:00:00", status="CREATE_FAILED", seconds=None, docs=0,
      error="[1042] Insufficient binder units for 'LOC9'"),
    b("2026-12-08T09:00:00", status="NO_DOCUMENTS", seconds=None, docs=0, error="No documents named 'LOC7_*' found in C:\\Drop"),
    b("2026-11-28T09:00:00", seconds=30.0, binder=720000),  # last month - outside
]
RUNS = [{"Finished": "2026-12-02T11:00:00", "Trigger": "manual"}, {"Finished": "2026-12-07T09:00:00", "Trigger": "automation"},
        {"Finished": "2026-11-28T09:00:00", "Trigger": "manual"}]
TODAY = date(2026, 12, 15)


def test_period_ranges():
    assert dashboard.period_range(today=TODAY)[:2] == (date(2026, 12, 1), TODAY)
    assert dashboard.period_range("last_month", today=TODAY) == (date(2026, 11, 1), date(2026, 11, 30), "November 2026")
    assert dashboard.period_range(days=7, today=TODAY)[:2] == (date(2026, 12, 9), TODAY)


def test_counts_and_times():
    start, end, label = dashboard.period_range(today=TODAY)
    s = dashboard.compute(ROWS, RUNS, start, end, label)
    assert (s.created, s.added, s.attention, s.runs) == (3, 1, 2, 2)
    assert s.documents == 2 + 2 + 2 + 1
    assert s.median_seconds == 12.0 and s.average_seconds == 12.0  # only NEW binders count for time per binder
    assert s.per_day == {date(2026, 12, 2): 2, date(2026, 12, 5): 1}
    assert s.per_scope[("PROD", "ADDITIVE-01")]["created"] == 1
    assert s.saved_hours is None  # no manual minutes -> no estimate


def test_time_saved_estimate():
    start, end, label = dashboard.period_range(today=TODAY)
    s = dashboard.compute(ROWS, RUNS, start, end, label, manual_minutes=10)
    assert round(s.saved_hours, 3) == round((3 * 600 - 36) / 3600, 3)


def test_problems_group_by_code_and_hide_quoted_text():
    assert dashboard.problem_key("[1042] Insufficient binder units for 'LOC9'") == "[1042] Insufficient binder units for '…'"
    assert dashboard.problem_key("No documents named 'LOC7_*' found") == "No documents named '…' found"
    assert "730585" not in dashboard.problem_key("Binder 730585: upload failed")
    assert "6124603" not in dashboard.problem_key("No documents named 'X_*' found in C:\\Users\\6124603\\Drop")


def test_latest_binders_newest_first():
    start, end, label = dashboard.period_range(today=TODAY)
    s = dashboard.compute(ROWS, RUNS, start, end, label)
    assert [r["Finished"] for r in s.recent] == sorted((r["Finished"] for r in s.recent), reverse=True)


def test_html_is_self_contained_escaped_and_hides_locators():
    rows = ROWS + [b("2026-12-09T09:00:00", status="INVALID", error="<script>alert(1)</script>", seconds=None)]
    start, end, label = dashboard.period_range(today=TODAY)
    page = dashboard.render_html(dashboard.compute(rows, RUNS, start, end, label, 10), {"scope_label": "all", "made": "x"})
    assert "<script>" not in page and "&lt;script&gt;" in page
    assert "http://" not in page and "https://" not in page  # no internet resources
    assert "LOC1" not in page and "LOC9" not in page
    assert "estimated time saved (10 min by hand each)" in page
    with_loc = dashboard.render_html(dashboard.compute(rows, RUNS, start, end, label), {}, include_locators=True)
    assert "LOC1" in with_loc and "set the minutes a binder takes by hand" in with_loc


def test_empty_period():
    s = dashboard.compute([], [], date(2026, 12, 1), TODAY, "December 2026")
    page = dashboard.render_html(s, {})
    assert "No new binders in this period." in page and "Nothing - every row went through." in page
    assert any("not estimated" in line for line in dashboard.chat_summary(s))


async def test_handler_writes_file(tmp_path, monkeypatch, fake_api):
    import sys

    from test_manual_archive import load
    from processor import BinderOutcome, RunReport

    srv = load(tmp_path, monkeypatch, fake_api)
    try:
        report = RunReport("STAGE-1", "manual", "STAGE", None, "2026-12-02T10:00:00")
        report.outcomes.append(BinderOutcome(1, "LOC1", "U1", status="SUBMITTED", binder_id=730001, uploaded=["a.pdf"], seconds=9.0))
        report.finished = date.today().isoformat() + "T10:00:09"
        srv.settings.apply_environment(srv.settings.profiles["stage"])
        srv.processor._append_history(report)
        srv.settings.apply_environment(None)
        # works without choosing an environment (local data only)
        reply = (await srv.call_tool("create_dashboard", {"destination_folder": str(tmp_path), "open_file": False,
                                                          "manual_minutes": 12}))[0].text
        assert "1 new binder created and submitted" in reply and "Estimated time saved" in reply
        files = list(tmp_path.glob("SurePrep Binder dashboard*.html"))
        assert len(files) == 1 and "LOC1" not in files[0].read_text(encoding="utf-8")
        bad = (await srv.call_tool("create_dashboard", {"manual_minutes": "abc", "open_file": False}))[0].text
        assert "must be a number" in bad
        assert not fake_api.requests  # no SurePrep call at all
    finally:
        sys.modules.pop("mcp_server", None)

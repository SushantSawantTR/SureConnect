"""v2.12 attention briefing: this tool's recent binders sorted by next step, read-only and capped."""
import json
from datetime import datetime, timedelta, timezone

import httpx

import briefing
from processor import BinderOutcome, BinderProcessor, RunReport

NOW = datetime(2026, 12, 15, 12, 0, tzinfo=timezone.utc)
STATUS = {701: "Ready for Review", 702: "In Verification", 703: "In Verification", 704: "Completed", 705: "In Verification"}
AUDIT_DAY = {702: "2026-12-14T09:00:00", 703: "2026-11-20T09:00:00", 705: "2026-12-14T09:00:00"}
CLIENT = {702: "C702", 703: "C703", 705: "C705"}
PENDING = {"C705": 3}


def history(proc, settings, outcomes, finished):
    report = RunReport(f"R-{finished}", "manual", settings.label, None, finished)
    report.outcomes.extend(outcomes)
    report.finished = finished
    proc._append_history(report)


def routes(fake_api):
    def status(r):
        bid = json.loads(r.content)["Binder_Id"]
        if bid == 799:
            return httpx.Response(400, json={"ErrorCode": "1147", "ErrorDesc": "Binder deleted"})
        return httpx.Response(200, json={"Id": 2, "Name": STATUS.get(bid, "In Verification"), "Date": "2026-12-15T00:00:00Z"})

    def audit(r):
        bid = json.loads(r.content)["Binder_Id"]
        return httpx.Response(200, json=[{"Event": "Add Documents", "EventTime": AUDIT_DAY.get(bid, "2026-12-14T09:00:00")}])

    def pending(r):
        cid = json.loads(r.content)["ClientID"]
        return httpx.Response(200, json={"RequestedDocumentPendingUpload": [{"resultCount": PENDING.get(cid, 0)}]})

    fake_api.routes["/V7/Binder/GetStatus"] = status
    fake_api.routes["/V7/Binder/GetBinderAuditLog"] = audit
    fake_api.routes["/V7/BinderInfo/GetBinderPendingItems"] = pending
    for bid, cid in CLIENT.items():
        fake_api.routes[f"/V7/BinderInfo/GetBinderDetails/{bid}"] = (
            lambda r, cid=cid, bid=bid: httpx.Response(200, json={"BinderID": bid, "ClientID": cid, "TaxYear": 2025}))


def seed(settings, make_client):
    proc = BinderProcessor(make_client(), settings)
    today = datetime.now().replace(microsecond=0)
    t = lambda d: (today - timedelta(days=d)).isoformat()  # noqa: E731
    history(proc, settings, [BinderOutcome(1, f"L{b}", "U", status="SUBMITTED", binder_id=b) for b in (701, 702, 703, 704, 705)], t(3))
    history(proc, settings, [BinderOutcome(1, "BAD1", "U", status="CREATE_FAILED", error="[1042] Insufficient units for 'BAD1'"),
                             BinderOutcome(2, "FIXED", "U", status="CREATE_FAILED", error="[1088] exists")], t(2))
    history(proc, settings, [BinderOutcome(1, "FIXED", "U", status="SUBMITTED", binder_id=706)], t(1))
    history(proc, settings, [BinderOutcome(1, "SUB", "U", status="SUBMIT_FAILED", binder_id=707)], t(1))
    history(proc, settings, [BinderOutcome(1, "OLD", "U", status="SUBMITTED", binder_id=700)], t(60))  # outside 30 days
    return proc


async def test_buckets_and_next_steps(settings, make_client, fake_api):
    routes(fake_api)
    proc = seed(settings, make_client)
    brief = await briefing.build(proc.client, proc, settings, now=NOW, pause=0, sleep=briefing._no_sleep)
    by = {k: [i.binder_id or i.locator for i in brief.bucket(k)] for k, _ in briefing.BUCKETS}
    assert by["review"] == [701]
    assert by["client"] == [705]
    assert by["quiet"] == [703]
    assert 702 in by["progress"] and 706 in by["progress"]
    assert by["fix"] == ["BAD1", 707]  # FIXED got a binder later -> not listed
    assert brief.finished == 1 and brief.checked == 7  # 700 is older than 30 days
    text = "\n".join(briefing.render(brief))
    assert 'open the review wizard for binder 701' in text
    assert '3 requests open with the client → "draft the follow-up for binder 705"' in text
    assert "no recorded activity for 25 days" in text
    assert "[1042] Insufficient units for '…'" in text  # quoted locator stripped from the reason
    assert "Finished (1)" in text
    # finished binders get a status call only
    assert not [r for r in fake_api.calls("/GetBinderAuditLog") if json.loads(r.content)["Binder_Id"] == 704]


async def test_caps_limit_calls(settings, make_client, fake_api):
    routes(fake_api)
    proc = seed(settings, make_client)
    brief = await briefing.build(proc.client, proc, settings, now=NOW, max_binders=3, max_deep=1, pause=0,
                                 sleep=briefing._no_sleep)
    assert brief.checked == 3 and brief.skipped_binders == 4
    assert len(fake_api.calls("/GetBinderAuditLog")) == 1 and brief.skipped_deep >= 1
    assert "older binders were not checked" in "\n".join(briefing.render(brief))


async def test_unreadable_binder_and_other_domain(settings, make_client, fake_api):
    routes(fake_api)
    proc = BinderProcessor(make_client(), settings)
    history(proc, settings, [BinderOutcome(1, "GONE", "U", status="SUBMITTED", binder_id=799)], datetime.now().isoformat())
    settings.apply_environment(settings.profiles["stage"], "OTHER-01")
    history(proc, settings, [BinderOutcome(1, "ELSE", "U", status="SUBMITTED", binder_id=798)], datetime.now().isoformat())
    settings.apply_environment(settings.profiles["stage"])
    brief = await briefing.build(proc.client, proc, settings, now=NOW, pause=0, sleep=briefing._no_sleep)
    assert [i.binder_id for i in brief.bucket("unread")] == [799] and brief.checked == 1  # 798 belongs to OTHER-01


async def test_nothing_to_report(settings, make_client, fake_api):
    proc = BinderProcessor(make_client(), settings)
    brief = await briefing.build(proc.client, proc, settings, now=NOW, pause=0, sleep=briefing._no_sleep)
    assert "No binders made with this tool in the last 30 days" in "\n".join(briefing.render(brief))
    assert not fake_api.requests


async def test_digest_lines_hide_locators(settings, make_client, fake_api):
    routes(fake_api)
    proc = seed(settings, make_client)
    brief = await briefing.build(proc.client, proc, settings, now=NOW, pause=0, sleep=briefing._no_sleep)
    lines = "\n".join(briefing.notification_lines(brief))
    assert "701" in lines and "L701" not in lines and "BAD1" not in lines
    assert "L701" in "\n".join(briefing.notification_lines(brief, include_locators=True))


async def test_tool_level(tmp_path, monkeypatch, fake_api):
    import sys

    from test_manual_archive import load

    srv = load(tmp_path, monkeypatch, fake_api)
    try:
        routes(fake_api)
        monkeypatch.setenv("SUREPREP_CALL_PAUSE_SECONDS", "0")
        await srv.call_tool("select_environment", {"environment": "Stage"})
        srv.settings.briefing_pause_seconds = 0
        seed(srv.settings, lambda: srv.client)
        reply = (await srv.call_tool("get_attention_briefing", {"days": 30}))[0].text
        assert "What needs your attention" in reply and "Ready for review (1)" in reply
        assert "whole numbers" in (await srv.call_tool("get_attention_briefing", {"days": "x"}))[0].text
    finally:
        sys.modules.pop("mcp_server", None)


async def test_verified_without_firm_status_is_ready_for_review(settings, make_client, fake_api):
    """GetStatus Id 0 with no name = SurePrep verification done, no firm status yet (API.Proc_GetBinderStatus)."""
    routes(fake_api)
    fake_api.routes["/V7/Binder/GetStatus"] = lambda r: httpx.Response(200, json={"Id": 0, "Name": "", "Date": "2026-12-15T00:00:00Z"})
    proc = BinderProcessor(make_client(), settings)
    history(proc, settings, [BinderOutcome(1, "V1", "U", status="SUBMITTED", binder_id=703)], datetime.now().isoformat())
    brief = await briefing.build(proc.client, proc, settings, now=NOW, pause=0, sleep=briefing._no_sleep)
    assert [i.binder_id for i in brief.bucket("review")] == [703] and not brief.bucket("quiet")  # 703 is 25 days quiet
    text = "\n".join(briefing.render(brief))
    assert "Completed by SurePrep - no firm status set yet" in text and "?" not in text.split("Ready for review")[1].splitlines()[1]
    assert "open the review wizard for binder 703" in text

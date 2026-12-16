"""v2.12 status-change alerts and morning digest (background worker), read-only."""
import asyncio
import importlib
import json
import sys
from datetime import datetime

import httpx

import credentials
from config import load_settings
from credentials import ClientCredentials
from jobs import JobStore, is_folder_job
from processor import BinderOutcome, BinderProcessor, RunReport
from status_watch import StatusWatch, parse_digest_time
from sureprep_client import SurePrepV7Client


class FakeNotifier:
    def __init__(self):
        self.sent = []

    def channels(self):
        return ["teams"]

    async def notify(self, title, lines, level="info", force=False):
        self.sent.append((title, list(lines), level))
        return ["teams"]


class Clock:
    def __init__(self, when):
        self.when = when

    def __call__(self):
        return self.when


def seed(settings, client, binders=(801, 802)):
    proc = BinderProcessor(client, settings)
    report = RunReport("R1", "manual", settings.label, None, datetime.now().isoformat())
    report.outcomes.extend(BinderOutcome(i, f"LOC{b}", "U", status="SUBMITTED", binder_id=b) for i, b in enumerate(binders))
    report.finished = datetime.now().isoformat(timespec="seconds")
    proc._append_history(report)
    return proc


def status_routes(fake_api, statuses):
    def status(r):
        bid = json.loads(r.content)["Binder_Id"]
        value = statuses.get(bid)
        if isinstance(value, int):
            return httpx.Response(value, json={"Message": "nope"})
        return httpx.Response(200, json={"Id": 2, "Name": value, "Date": "2026-12-15T00:00:00Z"})
    fake_api.routes["/V7/Binder/GetStatus"] = status


async def no_sleep(_):
    return None


def make_watch(settings, client, proc, notifier, clock, digest=""):
    settings.briefing_pause_seconds = 0
    job = {"id": "w1", "kind": "status_watch", "check_seconds": 900, "digest_time": digest, "days": 30}
    return StatusWatch(job, settings, client, proc, notifier, sleep=no_sleep, clock=clock)


async def test_first_round_is_baseline_then_changes_are_alerted(settings, make_client, fake_api):
    statuses = {801: "In Verification", 802: "In Verification"}
    status_routes(fake_api, statuses)
    client = make_client()
    proc = seed(settings, client)
    notifier = FakeNotifier()
    watch = make_watch(settings, client, proc, notifier, Clock(datetime(2026, 12, 16, 7, 0)))
    assert await watch.check_once() == [] and notifier.sent == []  # baseline only
    statuses[801] = "Ready for Review"
    changes = await watch.check_once()
    assert [c["binder_id"] for c in changes] == [801]
    title, lines, _ = notifier.sent[0]
    assert title.startswith("1 binder changed status") and "STAGE" in title
    assert lines == ['801: In Verification → Ready for Review - ask Claude: "open the review wizard for binder 801"']
    assert await watch.check_once() == [] and len(notifier.sent) == 1  # no repeat
    state = json.loads(watch.state_file.read_text())
    assert state["binders"]["801"]["status"] == "Ready for Review"
    assert "LOC801" not in watch.state_file.read_text()  # no locators / personal data stored


async def test_locators_only_when_allowed(settings, make_client, fake_api):
    statuses = {801: "A", 802: "A"}
    status_routes(fake_api, statuses)
    client = make_client()
    proc = seed(settings, client)
    settings.notify_include_locators = True
    notifier = FakeNotifier()
    watch = make_watch(settings, client, proc, notifier, Clock(datetime(2026, 12, 16, 7, 0)))
    await watch.check_once()
    statuses[802] = "Completed"
    await watch.check_once()
    assert notifier.sent[0][1] == ["802 (LOC802): A → Completed - finished"]


async def test_morning_digest_once_a_day(settings, make_client, fake_api):
    status_routes(fake_api, {801: "Ready for Review", 802: "In Verification"})
    fake_api.routes["/V7/Binder/GetBinderAuditLog"] = lambda r: httpx.Response(200, json=[])
    client = make_client()
    proc = seed(settings, client)
    notifier = FakeNotifier()
    clock = Clock(datetime(2026, 12, 16, 8, 0))
    watch = make_watch(settings, client, proc, notifier, clock, digest="08:30")
    await watch.check_once()
    assert notifier.sent == []  # before 08:30
    clock.when = datetime(2026, 12, 16, 8, 45)
    await watch.check_once()
    titles = [t for t, _, _ in notifier.sent]
    assert titles == ["Morning briefing - STAGE"]
    assert "1 ready for review" in notifier.sent[0][1][0]
    await watch.check_once()
    assert len(notifier.sent) == 1  # once a day
    clock.when = datetime(2026, 12, 17, 8, 31)
    await watch.check_once()
    assert len(notifier.sent) == 2


async def test_login_problem_reported_once(settings, make_client, fake_api):
    status_routes(fake_api, {801: 403, 802: 403})
    client = make_client()
    proc = seed(settings, client)
    notifier = FakeNotifier()
    watch = make_watch(settings, client, proc, notifier, Clock(datetime(2026, 12, 16, 7, 0)))
    await watch.check_once()
    await watch.check_once()
    assert len(notifier.sent) == 1 and notifier.sent[0][0].startswith("Status alerts paused") and notifier.sent[0][2] == "warning"
    assert watch.status()["last_error"].startswith("Could not read any binder status")


def test_digest_time_parsing():
    assert parse_digest_time("8:30") == "08:30" and parse_digest_time("") == ""
    assert parse_digest_time("25:00") is None and parse_digest_time("soon") is None


def test_job_store_keeps_watch_jobs_apart(tmp_path):
    store = JobStore(tmp_path / "w", tmp_path / "l")
    folder = tmp_path / "drop"
    folder.mkdir()
    watch = store.add_watch("stage", "ADDITIVE-01", 900, "08:30")
    store.add(str(folder), "stage", 60, "ADDITIVE-01")  # a folder job in the same domain is fine
    assert not is_folder_job(watch)
    assert is_folder_job(store.find_by_folder(str(folder)))  # a watch job is never mistaken for a folder
    try:
        store.add_watch("stage", "additive-01", 900)
        raise AssertionError("duplicate watch allowed")
    except ValueError:
        pass
    store.add_watch("prod", "ADDITIVE-01", 900)  # other environment is fine


async def test_worker_runs_a_watch_job(tmp_path, monkeypatch, fake_api):
    from worker import Worker

    monkeypatch.setenv("SUREPREP_LOG_DIR", str(tmp_path / "logs"))
    monkeypatch.setenv("SUREPREP_WORKER_DIR", str(tmp_path / "worker"))
    monkeypatch.setenv("SUREPREP_CALL_PAUSE_SECONDS", "0")
    status_routes(fake_api, {801: "In Verification", 802: "In Verification"})
    base = load_settings()
    stage = load_settings()
    stage.apply_environment(stage.profiles["stage"], "ADDITIVE-01")
    seed(stage, None)
    store = JobStore(base.worker_dir, base.lock_dir)
    store.add_watch("stage", "ADDITIVE-01", 300)

    def client_factory(s):
        return SurePrepV7Client(s, lambda: ClientCredentials("id", "secret", "t"), transport=httpx.MockTransport(fake_api.handler))

    notifier = FakeNotifier()
    worker = Worker(base, client_factory=client_factory, notifier_factory=lambda s: notifier, tick_seconds=0.05)

    async def stop_soon():
        for _ in range(100):
            await asyncio.sleep(0.05)
            jobs = store.read_status().get("jobs", {})
            if any(j.get("last_check") for j in jobs.values()):
                break
        store.request_stop()

    await asyncio.gather(worker.run(), stop_soon())
    assert len(fake_api.calls("/Binder/GetStatus")) == 2
    assert (base.worker_dir / "status_watch_stage-additive-01.json").exists()
    assert store.read_status()["state"] == "stopped"


async def test_tool_and_listing(tmp_path, monkeypatch, fake_api):
    monkeypatch.setenv("SUREPREP_LOG_DIR", str(tmp_path / "logs"))
    monkeypatch.setenv("SUREPREP_WORKER_DIR", str(tmp_path / "worker"))
    monkeypatch.setattr(credentials, "_keyring", lambda: None)
    sys.modules.pop("mcp_server", None)
    srv = importlib.import_module("mcp_server")
    try:
        monkeypatch.setattr(srv, "STATE_FILE", tmp_path / "state.json")
        srv.client._transport = httpx.MockTransport(fake_api.handler)
        from credential_prompt import PromptResult
        srv.credential_prompt_fn = lambda who, domain, timeout, saved: PromptResult("a", "b", domain, False)
        await srv.call_tool("select_environment", {"environment": "prod"})
        no_creds = (await srv.call_tool("watch_binder_status", {}))[0].text
        assert "No REMEMBERED login for PROD" in no_creds
        monkeypatch.setenv("SUREPREP_CLIENT_ID_PROD", "x")
        monkeypatch.setenv("SUREPREP_CLIENT_SECRET_PROD", "y")
        assert "not a time" in (await srv.call_tool("watch_binder_status", {"digest_time": "9am"}))[0].text
        added = (await srv.call_tool("watch_binder_status", {"check_minutes": 10, "digest_time": "8:30"}))[0].text
        assert "Status alerts" in added and "08:30" in added and "no Prod confirmation is needed" in added
        assert "No Teams, Outlook or email channel" in added and "NOT running" in added
        assert "already set up" in (await srv.call_tool("watch_binder_status", {}))[0].text
        listing = (await srv.call_tool("list_background_jobs", {}))[0].text
        assert "🔔 status alerts every 10 min" in listing and "morning digest 08:30" in listing
        job_id = srv.job_store.load()[0]["id"]
        assert "paused" in (await srv.call_tool("update_background_job", {"job_id": job_id, "action": "pause"}))[0].text
        resumed = (await srv.call_tool("update_background_job", {"job_id": job_id, "action": "resume"}))[0].text
        assert "resumed" in resumed  # read-only job: no Prod confirmation
    finally:
        sys.modules.pop("mcp_server", None)


def test_verified_status_is_not_finished():
    from status_watch import StatusWatch
    from sureprep_client import VERIFIED_NO_STATUS
    import briefing

    assert "review wizard for binder 5" in StatusWatch.next_step(5, VERIFIED_NO_STATUS)
    assert not briefing.is_final(VERIFIED_NO_STATUS, 0) and not briefing.is_final("", "0")
    assert briefing.is_final("Completed", 120) and briefing.is_final("Deleted", 5)

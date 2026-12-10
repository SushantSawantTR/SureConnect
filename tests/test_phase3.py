"""Phase 3: parallel binders, cross-process locks, notifications, background worker, export."""
import asyncio
import importlib
import json
import sys
from datetime import datetime, timedelta
from pathlib import Path

import httpx
from openpyxl import Workbook, load_workbook

import credentials
from automation_scheduler import AutomationScheduler
from config import load_settings
from credentials import ClientCredentials
from file_lock import folder_lock_path, lock_owner, locked, release, try_acquire
from jobs import JobStore
from notifier import Notifier
from processor import BinderProcessor
from sureprep_client import SurePrepV7Client
from worker import Worker

HEADERS = ["unique_Identifier", "email", "locator_No", "service_Type_ID", "template_ID", "office_Location_ID"]


def make_drop(tmp_path, n, name="drop"):
    folder = tmp_path / name
    folder.mkdir()
    wb = Workbook()
    ws = wb.active
    ws.append(HEADERS)
    for i in range(1, n + 1):
        ws.append([i, "a@b.com", f"L{i}", 3, 1, 2])
        (folder / f"L{i}_W2.pdf").write_bytes(b"%PDF")
    wb.save(folder / "Bulk Binder Creation.xlsx")
    return folder


# ------------------------------------------------------------------ concurrency
async def test_parallel_binders_keep_row_order(tmp_path, settings, fake_api):
    settings.max_concurrency = 3
    state = {"inflight": 0, "max": 0, "next": 41900000}

    async def create(request):
        state["inflight"] += 1
        state["max"] = max(state["max"], state["inflight"])
        await asyncio.sleep(0.02)
        state["inflight"] -= 1
        state["next"] += 1
        return httpx.Response(200, json=state["next"])

    fake_api.routes["/V7/Binder/CreateBinder"] = create

    async def handler(request):
        route = fake_api.routes.get(request.url.path)
        fake_api.requests.append(request)
        result = route(request)
        return await result if asyncio.iscoroutine(result) else result

    client = SurePrepV7Client(settings, lambda: ClientCredentials("a", "b", "t"), transport=httpx.MockTransport(handler))
    folder = make_drop(tmp_path, 6)
    report = await BinderProcessor(client, settings).run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "manual", archive=False)
    assert [o.status for o in report.outcomes] == ["SUBMITTED"] * 6
    assert [o.locator_no for o in report.outcomes] == [f"L{i}" for i in range(1, 7)]
    assert 1 < state["max"] <= 3


async def test_parallel_run_still_halts_when_unreachable(tmp_path, settings, make_client, fake_api):
    settings.max_concurrency = 2

    def down(request):
        raise httpx.ConnectError("down", request=request)

    fake_api.routes["/V7/Binder/CreateBinder"] = down
    folder = make_drop(tmp_path, 5)
    report = await BinderProcessor(make_client(), settings).run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "automation", archive=True)
    statuses = [o.status for o in report.outcomes]
    assert statuses.count("NOT_PROCESSED") >= 3 and "SUBMITTED" not in statuses
    assert report.retry_file


# ------------------------------------------------------------------ locks
def test_file_lock_is_exclusive_and_recovers_dead_owner(tmp_path):
    lock = tmp_path / "x.lock"
    assert try_acquire(lock, purpose="first")
    assert not try_acquire(lock)  # second holder in the same process is refused
    assert lock_owner(lock)["purpose"] == "first"
    release(lock)
    assert try_acquire(lock)
    release(lock)
    with locked(tmp_path / "y.lock"):
        assert not try_acquire(tmp_path / "y.lock")
    assert try_acquire(tmp_path / "y.lock")
    release(tmp_path / "y.lock")


def test_lock_held_by_another_process_and_freed_when_it_dies(tmp_path):
    import subprocess
    import time as _time

    lock = tmp_path / "folder.lock"
    src = str(Path(__file__).resolve().parent.parent / "src")
    holder = subprocess.Popen([sys.executable, "-c",
                               f"import sys,time; sys.path.insert(0, {src!r}); from file_lock import try_acquire; "
                               f"assert try_acquire(__import__('pathlib').Path({str(lock)!r}), purpose='other process'); "
                               "print('held', flush=True); time.sleep(60)"], stdout=subprocess.PIPE, text=True)
    try:
        assert holder.stdout.readline().strip() == "held"
        assert not try_acquire(lock)
        assert lock_owner(lock)["purpose"] == "other process"
    finally:
        holder.kill()
        holder.wait()
    for _ in range(50):  # the OS releases the lock of a killed process - no stale-lock cleanup needed
        if try_acquire(lock):
            break
        _time.sleep(0.05)
    else:
        raise AssertionError("lock not released after holder was killed")
    release(lock)


async def test_scheduler_skips_folder_locked_by_another_process(tmp_path, settings, make_client, fake_api):
    folder = make_drop(tmp_path, 1)
    lock = folder_lock_path(settings.lock_dir, folder)
    assert try_acquire(lock, purpose="background worker job abc")
    scheduler = AutomationScheduler(BinderProcessor(make_client(), settings))
    scheduler.folder, scheduler.interval_minutes = folder, 1
    assert await scheduler.run_once() is None
    assert "Another process is processing this folder (background worker job abc)" in scheduler.last_error
    assert fake_api.requests == [] and (folder / "Bulk Binder Creation.xlsx").exists()
    release(lock)


# ------------------------------------------------------------------ notifications
class FakeSMTP:
    sent = []
    tls_context = None
    logged_in = None

    def __init__(self, host, port, timeout=None):
        self.host, self.port = host, port

    def __enter__(self):
        return self

    def __exit__(self, *a):
        return False

    def __init_subclass__(cls):
        pass

    def starttls(self, context=None):
        FakeSMTP.tls_context = context

    def login(self, user, password):
        FakeSMTP.logged_in = user

    def send_message(self, message):
        FakeSMTP.sent.append(message)


async def test_teams_and_email_notifications(settings):
    posted = []

    def teams(request):
        posted.append(json.loads(request.content))
        return httpx.Response(202)

    settings.smtp_host, settings.smtp_from, settings.notify_email_to = "smtp.example.com", "bot@example.com", ["me@example.com"]
    secrets = {"teams_webhook_url": "https://example.webhook.office.com/x", "smtp_password": "pw"}
    n = Notifier(settings, secret_provider=secrets.get, transport=httpx.MockTransport(teams), smtp_factory=FakeSMTP)
    assert n.channels() == ["teams", "email"]
    FakeSMTP.sent.clear()
    sent = await n.notify("Hello", ["line 1"], "success")
    assert sent == ["teams", "email"]
    card = posted[0]["attachments"][0]["content"]
    assert posted[0]["type"] == "message" and card["type"] == "AdaptiveCard" and card["body"][0]["text"] == "Hello"
    assert FakeSMTP.sent[0]["Subject"] == "[SurePrep Binder] Hello"

    assert FakeSMTP.tls_context is not None and FakeSMTP.tls_context.check_hostname  # certificate verified

    settings.notify_on = "failures"
    assert await n.notify("ok", ["x"], "success") == []
    assert await n.notify("bad", ["x"], "error") == ["teams", "email"]


async def test_smtp_password_never_sent_without_tls(settings):
    settings.smtp_host, settings.smtp_from, settings.notify_email_to = "smtp.example.com", "bot@example.com", ["me@example.com"]
    settings.smtp_user, settings.smtp_starttls, settings.smtp_ssl = "bot", False, False
    FakeSMTP.logged_in, FakeSMTP.sent = None, []
    n = Notifier(settings, secret_provider={"smtp_password": "pw"}.get, smtp_factory=FakeSMTP)
    assert await n.notify("x", ["y"], "error") == []  # refused, logged
    assert FakeSMTP.logged_in is None and FakeSMTP.sent == []

    used = {}

    class FakeSSL(FakeSMTP):
        def __init__(self, host, port, timeout=None, context=None):
            used["context"] = context

    settings.smtp_ssl, settings.smtp_port = True, 465
    n = Notifier(settings, secret_provider={"smtp_password": "pw"}.get, smtp_factory=FakeSMTP, ssl_factory=FakeSSL)
    assert await n.notify("x", ["y"], "error") == ["email"]
    assert used["context"].check_hostname and FakeSMTP.logged_in == "bot"


async def test_failing_channel_never_breaks_and_run_message_has_no_locators(tmp_path, settings, make_client, fake_api):
    def teams(request):
        return httpx.Response(500)

    n = Notifier(settings, secret_provider={"teams_webhook_url": "https://x"}.get, transport=httpx.MockTransport(teams))
    assert await n.notify("x", ["y"], "error") == []  # logged, not raised

    folder = make_drop(tmp_path, 2)
    report = await BinderProcessor(make_client(), settings).run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "manual", archive=False)
    title, lines, level = n.run_message(report, "test")
    assert "2 submitted" in title and level == "success"
    assert not any("L1" in line for line in lines)  # locators only when SUREPREP_NOTIFY_INCLUDE_LOCATORS=1


async def test_automation_notifies_after_run_and_dedupes_errors(tmp_path, settings, make_client, fake_api):
    messages = []

    class Recorder:
        def run_message(self, report, source):
            return Notifier(settings, secret_provider=lambda k: None).run_message(report, source)

        async def notify(self, title, lines, level="info", force=False):
            messages.append((title, level))
            return ["test"]

    folder = make_drop(tmp_path, 1)
    scheduler = AutomationScheduler(BinderProcessor(make_client(), settings), Recorder())
    scheduler.folder, scheduler.interval_minutes = folder, 1
    await scheduler.run_once()
    assert messages and "1 submitted" in messages[0][0]

    messages.clear()
    fake_api.routes["/V7/Authenticate/GetToken"] = lambda r: httpx.Response(401, json={"Message": "Unauthorized"})
    make_drop(tmp_path, 1, name="drop2")
    scheduler.folder = tmp_path / "drop2"
    for _ in range(3):
        await scheduler.run_once()
    assert [lvl for _, lvl in messages] == ["error"]  # one alert when automation stops, not one per cycle


# ------------------------------------------------------------------ jobs + worker
def test_job_store_round_trip(tmp_path, settings):
    store = JobStore(tmp_path / "w", settings.lock_dir)
    job = store.add(str(tmp_path), "prod", 30)
    assert store.get(job["id"])["environment"] == "prod"
    try:
        store.add(str(tmp_path), "stage", 30)
        raise AssertionError("duplicate folder accepted")
    except ValueError:
        pass
    store.update(job["id"], enabled=False)
    assert store.get(job["id"])["enabled"] is False
    assert store.remove(job["id"]) and store.load() == []
    assert not store.worker_alive()
    store.write_status({"state": "running", "heartbeat": datetime.now().isoformat(timespec="seconds")})
    assert store.worker_alive()
    store.write_status({"state": "running", "heartbeat": (datetime.now() - timedelta(minutes=5)).isoformat()})
    assert not store.worker_alive()


async def test_worker_runs_jobs_in_their_own_environments_and_stops_cleanly(tmp_path, monkeypatch, fake_api):
    monkeypatch.setenv("SUREPREP_LOG_DIR", str(tmp_path / "logs"))
    monkeypatch.setenv("SUREPREP_WORKER_DIR", str(tmp_path / "worker"))
    monkeypatch.setenv("SUREPREP_FILE_STABLE_SECONDS", "0")

    def token(request):
        key = "Token" if request.url.host == "api.sureprep.com" else "token"
        return httpx.Response(200, json={key: f"tok-{request.url.host}", "tokenExpiry": "2099-01-01T00:00:00Z"})

    fake_api.routes["/V7/Authenticate/GetToken"] = token
    base = load_settings()
    store = JobStore(base.worker_dir, base.lock_dir)
    stage_folder = make_drop(tmp_path, 2, "stage_drop")
    prod_folder = make_drop(tmp_path, 1, "prod_drop")
    store.add(str(stage_folder), "stage", 15)
    store.add(str(prod_folder), "prod", 15)

    def client_factory(s):
        return SurePrepV7Client(s, lambda: ClientCredentials("id", "secret", "t"), transport=httpx.MockTransport(fake_api.handler))

    worker = Worker(base, client_factory=client_factory, notifier_factory=lambda s: None, tick_seconds=0.05)

    async def stop_when_done():
        for _ in range(200):
            await asyncio.sleep(0.05)
            if not (stage_folder / "Bulk Binder Creation.xlsx").exists() and not (prod_folder / "Bulk Binder Creation.xlsx").exists():
                await asyncio.sleep(0.2)
                store.request_stop()
                return
        store.request_stop()

    await asyncio.gather(worker.run(), stop_when_done())

    creates = fake_api.calls("/Binder/CreateBinder")
    hosts = sorted(r.url.host for r in creates)
    assert hosts == ["api.sureprep.com", "apistage.sureprep.com", "apistage.sureprep.com"]
    assert (stage_folder / "Archive").exists() and (prod_folder / "Archive").exists()
    status = store.read_status()
    assert status["state"] == "stopped" and not store.stop_file.exists()
    history = [json.loads(line) for line in (base.log_dir / "run_history.jsonl").read_text().splitlines()]
    assert sorted(r["env"] for r in history) == ["prod", "stage"]
    assert try_acquire(base.lock_dir / "worker.lock")  # released on exit
    release(base.lock_dir / "worker.lock")


async def test_only_one_worker_per_computer(tmp_path, monkeypatch):
    monkeypatch.setenv("SUREPREP_LOG_DIR", str(tmp_path / "logs"))
    monkeypatch.setenv("SUREPREP_WORKER_DIR", str(tmp_path / "worker"))
    base = load_settings()
    lock = base.lock_dir / "worker.lock"
    assert try_acquire(lock, purpose="background worker")  # "another" worker holds it
    await Worker(base, tick_seconds=0.01).run(max_ticks=1)
    assert not JobStore(base.worker_dir, base.lock_dir).status_file.exists()
    release(lock)


# ------------------------------------------------------------------ MCP tools + export
async def test_background_job_tools_and_export(tmp_path, monkeypatch, fake_api):
    monkeypatch.setenv("SUREPREP_LOG_DIR", str(tmp_path / "logs"))
    monkeypatch.setenv("SUREPREP_WORKER_DIR", str(tmp_path / "worker"))
    monkeypatch.setattr(credentials, "_keyring", lambda: None)
    sys.modules.pop("mcp_server", None)
    srv = importlib.import_module("mcp_server")
    monkeypatch.setattr(srv, "STATE_FILE", tmp_path / "state.json")
    monkeypatch.setattr(srv, "PROJECT_ROOT", tmp_path)
    srv.client._transport = httpx.MockTransport(fake_api.handler)
    from credential_prompt import PromptResult
    srv_mod = srv
    srv_mod.credential_prompt_fn = lambda who, domain, timeout, saved: PromptResult("a", "b", domain, False)
    folder = make_drop(tmp_path, 2)

    gated = (await srv.call_tool("add_background_job", {"folder_path": str(folder)}))[0].text
    assert "No SurePrep environment is selected" in gated

    await srv.call_tool("select_environment", {"environment": "prod"})
    no_confirm = (await srv.call_tool("add_background_job", {"folder_path": str(folder)}))[0].text
    assert "confirm_production=true" in no_confirm
    no_creds = (await srv.call_tool("add_background_job", {"folder_path": str(folder), "confirm_production": True}))[0].text
    assert "No REMEMBERED login for PROD" in no_creds

    monkeypatch.setenv("SUREPREP_CLIENT_ID_PROD", "x")
    monkeypatch.setenv("SUREPREP_CLIENT_SECRET_PROD", "y")
    added = (await srv.call_tool("add_background_job", {"folder_path": str(folder), "confirm_production": True}))[0].text
    assert "Background job" in added and "always uses PROD" in added and "NOT running" in added
    job_id = srv.job_store.load()[0]["id"]

    dup = (await srv.call_tool("add_background_job", {"folder_path": str(folder), "confirm_production": True}))[0].text
    assert "already watches this folder" in dup
    blocked = (await srv.call_tool("enable_automation", {"interval_minutes": 5, "folder_path": str(folder), "confirm_production": True}))[0].text
    assert f"Background job {job_id} already watches this folder" in blocked

    listing = (await srv.call_tool("list_background_jobs", {}))[0].text
    assert job_id in listing and "PROD" in listing and "[active]" in listing
    assert "paused" in (await srv.call_tool("update_background_job", {"job_id": job_id, "action": "pause"}))[0].text
    assert "confirm_production=true" in (await srv.call_tool("update_background_job", {"job_id": job_id, "action": "resume"}))[0].text
    assert "resumed" in (await srv.call_tool("update_background_job", {"job_id": job_id, "action": "resume", "confirm_production": True}))[0].text
    assert "removed" in (await srv.call_tool("update_background_job", {"job_id": job_id, "action": "remove"}))[0].text

    # A real run, then export
    await srv.call_tool("set_folder_path", {"folder_path": str(folder)})
    await srv.call_tool("create_bulk_binders", {"confirm_production": True})
    exported = (await srv.call_tool("export_run_history", {"environment": "PROD"}))[0].text
    assert "2 submitted" in exported
    path = Path(exported.split("File: ")[1].strip())
    ws = load_workbook(path)["Binders"]
    assert ws.max_row == 3 and ws["B2"].value == "PROD" and ws["J2"].value == "SUBMITTED"
    assert "No runs" in (await srv.call_tool("export_run_history", {"environment": "STAGE"}))[0].text
    sys.modules.pop("mcp_server", None)


# ------------------------------------------------------------------ review regressions
async def test_unexpected_error_keeps_binder_id_and_other_binders_finish(tmp_path, settings, make_client, fake_api):
    settings.max_concurrency = 2
    client = make_client()
    real_submit = client.submit_binder
    first_binder = {}

    async def flaky_submit(binder_id, *a, **k):
        if not first_binder:
            first_binder["id"] = binder_id
            raise RuntimeError("keyring exploded")  # not an API error - escapes execute()
        await asyncio.sleep(0.02)
        return await real_submit(binder_id, *a, **k)

    client.submit_binder = flaky_submit
    folder = make_drop(tmp_path, 3)
    report = await BinderProcessor(client, settings).run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "automation", archive=True)
    broken = next(o for o in report.outcomes if o.binder_id == first_binder["id"])
    assert broken.status == "UNKNOWN" and "retry workbook continues it" in broken.error
    assert sorted(o.status for o in report.outcomes) == ["SUBMITTED", "SUBMITTED", "UNKNOWN"]  # others not cut short
    import excel_io
    _, retry = excel_io.read_rows(Path(report.retry_file))
    assert retry[0][1]["Binder_Id"] == broken.binder_id  # retry continues the binder - no duplicate


async def test_cancel_mid_binder_records_binder_for_retry(tmp_path, settings, fake_api):
    gate = asyncio.Event()

    async def handler(request):
        fake_api.requests.append(request)
        if request.url.path.endswith("UploadBinderDocuments"):
            await gate.wait()  # hang until cancelled
        return fake_api.routes[request.url.path](request)

    client = SurePrepV7Client(settings, lambda: ClientCredentials("a", "b", "t"), transport=httpx.MockTransport(handler))
    proc = BinderProcessor(client, settings)
    folder = make_drop(tmp_path, 1)
    task = asyncio.create_task(proc.run_bulk(folder / "Bulk Binder Creation.xlsx", folder, "automation", archive=True))
    for _ in range(100):
        await asyncio.sleep(0.01)
        if fake_api.calls("/Binder/UploadBinderDocuments"):
            break
    task.cancel()
    try:
        await task
    except asyncio.CancelledError:
        pass
    record = proc.read_history(1)[0]
    binder = record["binders"][0]
    assert binder["status"] == "UNKNOWN" and binder["binder_id"]
    import excel_io
    retry_file = Path(record["archive_dir"]) / "Failed" / "Retry - Bulk Binder Creation.xlsx"
    assert excel_io.read_rows(retry_file)[1][0][1]["Binder_Id"] == binder["binder_id"]


async def test_disabled_automation_queued_behind_another_run_does_nothing(tmp_path, settings, make_client, fake_api):
    folder = make_drop(tmp_path, 1)
    proc = BinderProcessor(make_client(), settings)
    scheduler = AutomationScheduler(proc)
    scheduler.folder, scheduler.interval_minutes = folder, 1
    await proc.lock.acquire()  # another (manual) run holds the processor
    queued = asyncio.create_task(scheduler.run_once())
    await asyncio.sleep(0.05)
    scheduler._stopping = True  # user disables automation while it waits
    proc.lock.release()
    report = await queued
    assert not report.consumed and "disabled before this run started" in report.fatal_error
    assert (folder / "Bulk Binder Creation.xlsx").exists() and fake_api.calls("/Binder/CreateBinder") == []


async def test_parallel_401s_share_one_token_refresh(settings, fake_api):
    tokens = iter(["t1", "t2", "t3", "t4"])
    fake_api.routes["/V7/Authenticate/GetToken"] = lambda r: httpx.Response(200, json={"token": next(tokens), "tokenExpiry": "2099-01-01T00:00:00Z"})
    rejected = set()

    async def create(request):
        await asyncio.sleep(0.01)
        token = request.headers["Authorization"]
        if token == "Bearer t1":
            rejected.add(id(request))
            return httpx.Response(401, json={"Message": "Unauthorized"})
        return httpx.Response(200, json=41900099)

    async def handler(request):
        fake_api.requests.append(request)
        result = (create if request.url.path.endswith("CreateBinder") else fake_api.routes[request.url.path])(request)
        return await result if asyncio.iscoroutine(result) else result

    client = SurePrepV7Client(settings, lambda: ClientCredentials("a", "b", "t"), transport=httpx.MockTransport(handler))
    await client.authenticate()
    results = await asyncio.gather(*(client.create_binder({"Locator_No": f"L{i}"}) for i in range(4)))
    assert all(r.success for r in results)
    assert len(fake_api.calls("/Authenticate/GetToken")) == 2  # initial + ONE shared refresh

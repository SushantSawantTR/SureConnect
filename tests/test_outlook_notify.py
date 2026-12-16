"""v2.12.2 Outlook channel: email through this PC's Outlook, no server or password; message text only via env vars."""
import notifier as notifier_module
from config import set_env_values
from notifier import OUTLOOK_SCRIPT, Notifier


def make(settings, runner, platform="win32"):
    return Notifier(settings, secret_provider={}.get, outlook_runner=runner, platform=platform)


async def test_outlook_channel_sends_through_runner(settings):
    calls = []
    settings.notify_outlook, settings.notify_email_to = True, ["sushant@firm.test", "not-an-address"]
    n = make(settings, calls.append)
    assert n.channels() == ["outlook"] and n.outlook_problem() is None
    sent = await n.notify("2 binder(s) changed status - STAGE / ADDITIVE-01", ["730797: In Verification → Verified"], "info")
    assert sent == ["outlook"]
    env = calls[0]
    assert env["SUREPREP_OUTLOOK_TO"] == "sushant@firm.test"  # invalid entries are dropped
    assert env["SUREPREP_OUTLOOK_SUBJECT"] == "[SurePrep Binder] 2 binder(s) changed status - STAGE / ADDITIVE-01"
    assert "730797: In Verification → Verified" in env["SUREPREP_OUTLOOK_BODY"]


def test_message_text_never_enters_the_command():
    assert "$env:SUREPREP_OUTLOOK_BODY" in OUTLOOK_SCRIPT and "$mail.Send()" in OUTLOOK_SCRIPT
    assert "{" not in OUTLOOK_SCRIPT  # fixed text, nothing formatted into it


def test_outlook_off_by_default_and_reasons(settings):
    settings.notify_email_to = ["me@firm.test"]
    assert make(settings, lambda e: None).channels() == []  # SUREPREP_NOTIFY_OUTLOOK not set
    settings.notify_outlook = True
    assert "Windows" in make(settings, lambda e: None, platform="linux").outlook_problem()
    settings.notify_email_to = []
    assert "no valid address" in make(settings, lambda e: None).outlook_problem()


async def test_outlook_failure_is_logged_not_raised(settings, caplog):
    def broken(env):
        raise RuntimeError("Outlook could not send the message (exit 1): class not registered")

    settings.notify_outlook, settings.notify_email_to = True, ["me@firm.test"]
    assert await make(settings, broken).notify("x", ["secret line"], "error") == []
    assert "secret line" not in caplog.text


def test_runner_passes_text_as_env(monkeypatch):
    seen = {}

    class Done:
        returncode, stderr = 0, ""

    def fake_run(cmd, env, **kw):
        seen["cmd"], seen["env"] = cmd, env
        return Done()

    monkeypatch.setattr(notifier_module.subprocess, "run", fake_run)
    notifier_module.run_outlook_script({"SUREPREP_OUTLOOK_BODY": "a'; Remove-Item x; '"})
    assert seen["cmd"][-1] == OUTLOOK_SCRIPT and seen["env"]["SUREPREP_OUTLOOK_BODY"] == "a'; Remove-Item x; '"


def test_set_env_values_keeps_other_lines(tmp_path):
    env = tmp_path / ".env"
    env.write_bytes(b"\xef\xbb\xbfSUREPREP_UPLOAD_IS_K1=1\r\n# SUREPREP_NOTIFY_EMAIL_TO=old@x.com\r\nSUREPREP_NOTIFY_EMAIL_TO=a@b.com\r\n")
    set_env_values(env, {"SUREPREP_NOTIFY_OUTLOOK": "1", "SUREPREP_NOTIFY_EMAIL_TO": "me@firm.test"})
    text = env.read_bytes().decode("utf-8")
    assert text == ("SUREPREP_UPLOAD_IS_K1=1\r\n# SUREPREP_NOTIFY_EMAIL_TO=old@x.com\r\n"
                    "SUREPREP_NOTIFY_EMAIL_TO=me@firm.test\r\nSUREPREP_NOTIFY_OUTLOOK=1\r\n")
    set_env_values(env, {"SUREPREP_NOTIFY_OUTLOOK": None})
    assert "SUREPREP_NOTIFY_OUTLOOK" not in env.read_text(encoding="utf-8") and "me@firm.test" in env.read_text(encoding="utf-8")
    new = tmp_path / "new.env"
    set_env_values(new, {"A": "1"})
    assert new.read_text(encoding="utf-8") == "A=1\n"

"""
Teams and email notifications for unattended runs (folder automation and the
background worker). Manual chat runs report in the chat and don't notify.

Channels (each optional, configure with scripts/configure_notifications.py):
  * Teams  - a Teams "Workflows" webhook URL (Teams channel > ... > Workflows >
             "Post to a channel when a webhook request is received"). The URL is a
             secret: stored in Windows Credential Manager, never in a file or log.
  * Email  - SMTP (SUREPREP_SMTP_HOST / _PORT / _FROM / _USER, password in
             Credential Manager) to SUREPREP_NOTIFY_EMAIL_TO.
  * Outlook - (v2.12.2) SUREPREP_NOTIFY_OUTLOOK=1: the message is sent to
             SUREPREP_NOTIFY_EMAIL_TO by this PC's Outlook (your own mailbox), so no
             mail server or password is needed. Windows only; Outlook must be set up.

Content is counts, run ID, environment and file paths. Client locators are
added only if SUREPREP_NOTIFY_INCLUDE_LOCATORS=1. Names, emails and SSNs are
never included. A failing channel is logged and never breaks a run.
"""

from __future__ import annotations

import asyncio
import logging
import os
import re
import smtplib
import subprocess
import sys
from email.message import EmailMessage
from typing import Callable, List, Optional

import httpx

from config import Settings
from credentials import get_secret
from tls import ssl_context

logger = logging.getLogger(__name__)

EMAIL_PATTERN = re.compile(r"^[^@\s;,<>\"']+@[^@\s;,<>\"']+\.[^@\s;,<>\"']+$")

# Subject, body and recipients reach PowerShell only as environment variables, never inside the
# command text, so nothing in a message can change what the script does.
OUTLOOK_SCRIPT = (
    "$ErrorActionPreference = 'Stop'; "
    "$outlook = New-Object -ComObject Outlook.Application; "
    "$mail = $outlook.CreateItem(0); "
    "$mail.To = $env:SUREPREP_OUTLOOK_TO; "
    "$mail.Subject = $env:SUREPREP_OUTLOOK_SUBJECT; "
    "$mail.Body = $env:SUREPREP_OUTLOOK_BODY; "
    "$mail.Send()"
)


def run_outlook_script(env_vars: dict) -> None:
    """Send one email with the local Outlook (COM) through PowerShell. Raises on failure; message text is never logged."""
    env = dict(os.environ)
    env.update(env_vars)
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    result = subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                             "-Command", OUTLOOK_SCRIPT],
                            env=env, capture_output=True, text=True, timeout=90, creationflags=flags)
    if result.returncode != 0:
        first = next((line.strip() for line in (result.stderr or "").splitlines() if line.strip()), "")
        raise RuntimeError(f"Outlook could not send the message (exit {result.returncode}): {first[:200]}")


LEVEL_COLORS = {"success": "Good", "warning": "Warning", "error": "Attention", "info": "Default"}


class Notifier:
    def __init__(self, settings: Settings, secret_provider: Callable[[str], Optional[str]] = get_secret,
                 transport: Optional[httpx.AsyncBaseTransport] = None, smtp_factory=smtplib.SMTP,
                 ssl_factory=smtplib.SMTP_SSL, outlook_runner: Optional[Callable[[dict], None]] = None,
                 platform: str = sys.platform) -> None:
        self.settings = settings
        self._secret = secret_provider
        self._transport = transport
        self._smtp_factory = smtp_factory
        self._ssl_factory = ssl_factory
        self._outlook_runner = outlook_runner or run_outlook_script
        self._platform = platform

    # ------------------------------------------------------------- channels
    def channels(self) -> List[str]:
        found = []
        if self._secret("teams_webhook_url"):
            found.append("teams")
        if self.settings.smtp_host and self.settings.notify_email_to and self.settings.smtp_from:
            found.append("email")
        if self.outlook_problem() is None:
            found.append("outlook")
        return found

    def outlook_recipients(self) -> List[str]:
        return [a for a in self.settings.notify_email_to if EMAIL_PATTERN.match(a)]

    def outlook_problem(self) -> Optional[str]:
        """None when the Outlook channel can be used, otherwise why not (for --show and the chat)."""
        if not self.settings.notify_outlook:
            return "off (SUREPREP_NOTIFY_OUTLOOK is not 1)"
        if not self._platform.startswith("win"):
            return "needs Windows with Outlook"
        if not self.outlook_recipients():
            return "no valid address in SUREPREP_NOTIFY_EMAIL_TO"
        return None

    def wants(self, level: str) -> bool:
        mode = self.settings.notify_on
        if mode == "off":
            return False
        if mode == "failures":
            return level in ("warning", "error")
        return True

    async def notify(self, title: str, lines: List[str], level: str = "info", force: bool = False) -> List[str]:
        """Send to every configured channel. Returns the channels that succeeded."""
        if not force and not self.wants(level):
            return []
        sent = []
        for channel in self.channels():
            try:
                if channel == "teams":
                    await self._send_teams(title, lines, level)
                elif channel == "outlook":
                    await asyncio.to_thread(self._send_outlook, title, lines)
                else:
                    await asyncio.to_thread(self._send_email, title, lines)
                sent.append(channel)
            except Exception as exc:
                logger.warning("Notification via %s failed: %s", channel, type(exc).__name__)
        return sent

    async def _send_teams(self, title: str, lines: List[str], level: str) -> None:
        url = self._secret("teams_webhook_url")
        card = {
            "type": "AdaptiveCard",
            "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
            "version": "1.4",
            "body": [{"type": "TextBlock", "text": title, "weight": "Bolder", "size": "Medium", "wrap": True,
                      "color": LEVEL_COLORS.get(level, "Default")}]
                    + [{"type": "TextBlock", "text": line, "wrap": True, "spacing": "Small"} for line in lines],
        }
        payload = {"type": "message",
                   "attachments": [{"contentType": "application/vnd.microsoft.card.adaptive", "content": card}]}
        async with httpx.AsyncClient(timeout=20, transport=self._transport, verify=ssl_context()) as client:
            response = await client.post(url, json=payload)
        if response.status_code >= 300:
            raise RuntimeError(f"Teams webhook returned HTTP {response.status_code}")

    def _send_outlook(self, title: str, lines: List[str]) -> None:
        self._outlook_runner({
            "SUREPREP_OUTLOOK_TO": "; ".join(self.outlook_recipients()),
            "SUREPREP_OUTLOOK_SUBJECT": f"[SurePrep Binder] {title}",
            "SUREPREP_OUTLOOK_BODY": "\n".join(lines) + "\n\n- SurePrep Binder MCP server (sent by your Outlook)",
        })

    def _send_email(self, title: str, lines: List[str]) -> None:
        s = self.settings
        message = EmailMessage()
        message["Subject"] = f"[SurePrep Binder] {title}"
        message["From"] = s.smtp_from
        message["To"] = ", ".join(s.notify_email_to)
        message.set_content("\n".join(lines) + "\n\n- SurePrep Binder MCP server")
        context = ssl_context()  # verifies certificate + host name, trusts the Windows certificate store
        if s.smtp_ssl:
            factory = self._ssl_factory
            smtp_cm = factory(s.smtp_host, s.smtp_port, timeout=30, context=context)
        else:
            smtp_cm = self._smtp_factory(s.smtp_host, s.smtp_port, timeout=30)
        with smtp_cm as smtp:
            encrypted = s.smtp_ssl
            if s.smtp_starttls and not s.smtp_ssl:
                smtp.starttls(context=context)
                encrypted = True
            password = self._secret("smtp_password")
            if s.smtp_user and password:
                if not encrypted:
                    raise RuntimeError("Refusing to send the SMTP password without TLS (set SUREPREP_SMTP_STARTTLS=1 or use port 465)")
                smtp.login(s.smtp_user, password)
            smtp.send_message(message)

    # ------------------------------------------------------------- messages
    def run_message(self, report, source: str) -> tuple[str, List[str], str]:
        """Title, lines and level for a finished run (no personal data)."""
        counts = report.counts
        failed = report.failed
        level = "success" if not failed and not report.fatal_error else ("error" if not report.submitted else "warning")
        title = f"{report.environment.split(' ')[0]}: {report.submitted} submitted, {failed} need attention"
        lines = [
            f"Source: {source}",
            f"Environment: {report.environment}",
            f"Run: {report.run_id}",
            "Totals: " + (", ".join(f"{k}={v}" for k, v in sorted(counts.items())) or "none"),
        ]
        if report.fatal_error:
            lines.append(f"Problem: {report.fatal_error}")
        if failed and self.settings.notify_include_locators:
            lines.append("Need attention: " + ", ".join(
                f"{o.locator_no} ({o.status})" for o in report.outcomes if o.status not in ("SUBMITTED", "UPLOADED"))[:900])
        for label, value in (("Results", report.results_file), ("Retry workbook", report.retry_file)):
            if value:
                lines.append(f"{label}: {value}")
        return title, lines, level

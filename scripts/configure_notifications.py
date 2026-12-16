#!/usr/bin/env python3
"""
Store notification secrets in Windows Credential Manager and send a test message.

    python scripts\\configure_notifications.py --teams          # paste the Teams Workflows webhook URL (hidden)
    python scripts\\configure_notifications.py --smtp-password  # SMTP password (hidden), if your SMTP server needs one
    python scripts\\configure_notifications.py --test           # send a test notification to every configured channel
    python scripts\\configure_notifications.py --show
    python scripts\\configure_notifications.py --remove-teams
    python scripts\\configure_notifications.py --outlook you@firm.com   # email through this PC's Outlook (no server)
    python scripts\\configure_notifications.py --remove-outlook

Non-secret email settings go in the Claude Desktop config "env" block (and are read
by the background worker from .env): SUREPREP_SMTP_HOST, SUREPREP_SMTP_PORT,
SUREPREP_SMTP_FROM, SUREPREP_SMTP_USER, SUREPREP_NOTIFY_EMAIL_TO.

Teams webhook: in the Teams channel choose ... > Workflows >
"Post to a channel when a webhook request is received", finish the wizard, copy the URL.
"""

from __future__ import annotations

import argparse
import asyncio
import getpass
import os
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))
if (Path(__file__).resolve().parent.parent / "lib").is_dir():  # one-click (.mcpb) install: bundled packages
    sys.path.insert(1, str(Path(__file__).resolve().parent.parent / "lib"))

from config import load_settings, set_env_values, settings_env_file  # noqa: E402
from credentials import delete_secret, get_secret, set_secret  # noqa: E402
from notifier import EMAIL_PATTERN, Notifier  # noqa: E402


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--teams", action="store_true", help="store the Teams Workflows webhook URL")
    parser.add_argument("--smtp-password", action="store_true", help="store the SMTP password")
    parser.add_argument("--remove-teams", action="store_true")
    parser.add_argument("--remove-smtp-password", action="store_true")
    parser.add_argument("--outlook", metavar="ADDRESS",
                        help="send notifications to ADDRESS (comma-separated for several) through this PC's Outlook")
    parser.add_argument("--remove-outlook", action="store_true")
    parser.add_argument("--show", action="store_true", help="show which channels are configured")
    parser.add_argument("--test", action="store_true", help="send a test notification")
    args = parser.parse_args()

    if args.teams:
        url = getpass.getpass("Teams Workflows webhook URL (hidden): ").strip()
        if not url.lower().startswith("https://"):
            print("That does not look like a webhook URL (must start with https://).")
            return 2
        set_secret("teams_webhook_url", url)
        print("Stored in Windows Credential Manager (sureprep-binder-mcp-notify).")
    if args.smtp_password:
        set_secret("smtp_password", getpass.getpass("SMTP password (hidden): "))
        print("Stored in Windows Credential Manager (sureprep-binder-mcp-notify).")
    if args.remove_teams:
        delete_secret("teams_webhook_url")
        print("Teams webhook removed.")
    if args.remove_smtp_password:
        delete_secret("smtp_password")
        print("SMTP password removed.")

    if args.outlook:
        addresses = [a.strip() for a in args.outlook.replace(";", ",").split(",") if a.strip()]
        bad = [a for a in addresses if not EMAIL_PATTERN.match(a)]
        if not addresses or bad:
            print("Not an email address:", ", ".join(bad) or "(empty)")
            return 2
        set_env_values(settings_env_file(), {"SUREPREP_NOTIFY_OUTLOOK": "1",
                                               "SUREPREP_NOTIFY_EMAIL_TO": ",".join(addresses)})
        os.environ["SUREPREP_NOTIFY_OUTLOOK"] = "1"
        os.environ["SUREPREP_NOTIFY_EMAIL_TO"] = ",".join(addresses)
        print(f"Saved in {settings_env_file()}: notifications go to {', '.join(addresses)} through Outlook.")
        print("Restart the background worker and Claude Desktop to use it.")
    if args.remove_outlook:
        set_env_values(settings_env_file(), {"SUREPREP_NOTIFY_OUTLOOK": None})
        os.environ.pop("SUREPREP_NOTIFY_OUTLOOK", None)
        print("Outlook notifications turned off (SUREPREP_NOTIFY_EMAIL_TO kept for SMTP, if used).")

    settings = load_settings()
    notifier = Notifier(settings)
    if args.show or args.test:
        channels = notifier.channels()
        print("Configured channels:", ", ".join(channels) or "none")
        print("Teams webhook:", "stored" if get_secret("teams_webhook_url") else "not set")
        print("Email:", f"{settings.smtp_host}:{settings.smtp_port} -> {', '.join(settings.notify_email_to)}"
              if "email" in channels else "not configured")
        problem = notifier.outlook_problem()
        print("Outlook:", f"-> {', '.join(notifier.outlook_recipients())}" if problem is None else problem)
        print("Notify on:", settings.notify_on)
    if args.test:
        sent = asyncio.run(notifier.notify("Test notification",
                                           ["If you can read this, SurePrep Binder notifications work."],
                                           level="info", force=True))
        print("Sent via:", ", ".join(sent) or "nothing (check the settings above and logs)")
        return 0 if sent else 1
    return 0


if __name__ == "__main__":
    sys.exit(main())

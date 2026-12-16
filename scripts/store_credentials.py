#!/usr/bin/env python3
"""
OPTIONAL. Normally you never need this script: when you choose an environment (and domain)
in Claude, a login window opens on your screen and can remember the login for you.
Use this only to manage remembered logins from PowerShell.

Store the SurePrep V7 Client ID / Client Secret in Windows Credential Manager.

Usage (from the project folder, with the venv active):
    python scripts\\store_credentials.py --env stage          # prompt and store
    python scripts\\store_credentials.py --env stage --test   # store, then call GetToken
    python scripts\\store_credentials.py --env stage --show   # show what is stored (ID only)
    python scripts\\store_credentials.py --env stage --delete
    python scripts\\store_credentials.py --env prod --test    # Prod uses its own, separate credentials
    python scripts\\store_credentials.py --env prod --domain FirmA --test   # one login per SurePrep domain

The secret is typed with hidden input and never written to a file or log.
Get the values from FileRoom > Admin > API > App Management > New Application
in the SAME environment (stage-rd.sureprep.com for Stage, production.sureprep.com
for Prod). The secret is only displayed for 60 seconds.
"""

from __future__ import annotations

import argparse
import asyncio
import getpass
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))
if (Path(__file__).resolve().parent.parent / "lib").is_dir():  # one-click (.mcpb) install: bundled packages
    sys.path.insert(1, str(Path(__file__).resolve().parent.parent / "lib"))

from credentials import delete_credentials, load_credentials, save_credentials  # noqa: E402


async def _test(environment: str, domain: str = "") -> int:
    from config import load_settings
    from sureprep_client import SurePrepV7Client

    settings = load_settings()
    settings.apply_environment(settings.profiles[environment], domain)
    client = SurePrepV7Client(settings, lambda: load_credentials(environment, domain))
    try:
        result = await client.authenticate()
    finally:
        await client.aclose()
    if result.success:
        print(f"OK - token issued by {settings.base_url}, valid until {result.data['token_expires_utc']} UTC")
        return 0
    print(f"FAILED - {result.message}")
    return 1


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--env", required=True, help="stage | prod")
    parser.add_argument("--domain", default="", help="SurePrep domain/firm name (optional; each domain has its own login)")
    parser.add_argument("--test", action="store_true", help="call GetToken after storing")
    parser.add_argument("--show", action="store_true", help="show what is stored")
    parser.add_argument("--delete", action="store_true", help="remove stored credentials")
    args = parser.parse_args()
    from config import load_profiles, resolve_environment_name

    environment = resolve_environment_name(args.env)
    if environment not in load_profiles():
        print(f"Unknown environment '{args.env}'. Use one of: {', '.join(load_profiles())}")
        return 2

    from credentials import normalize_domain, saved_domains

    domain = normalize_domain(args.domain)
    label = environment + (f" / {domain}" if domain else "")
    if args.delete:
        delete_credentials(environment, domain)
        print(f"Removed stored credentials for '{label}'.")
        return 0
    if args.show:
        creds = load_credentials(environment, domain)
        if creds:
            print(f"{label}: Client ID {creds.client_id[:4]}…{creds.client_id[-4:]} (from {creds.source})")
        else:
            print(f"{label}: nothing stored")
        print(f"Remembered logins for {environment}: {', '.join(saved_domains(environment)) or 'none'}")
        return 0

    client_id = input(f"[{label}] Client ID: ").strip()
    client_secret = getpass.getpass(f"[{label}] Client Secret (hidden): ").strip()
    if not client_id or not client_secret:
        print("Both values are required.")
        return 2
    save_credentials(environment, client_id, client_secret, domain)
    print(f"Stored in Windows Credential Manager for '{label}'.")
    return asyncio.run(_test(environment, domain)) if args.test else 0


if __name__ == "__main__":
    sys.exit(main())

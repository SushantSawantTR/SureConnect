"""
Client ID / Client Secret handling - per environment AND per SurePrep domain (firm).

Where credentials come from, in order:
  1. this session's memory - entered in the pop-up window without "Remember"
     (forgotten when Claude Desktop closes)
  2. Windows Credential Manager - entered in the pop-up WITH "Remember"
     (or saved with scripts/store_credentials.py); one entry per environment + domain
  3. environment variables SUREPREP_CLIENT_ID_<ENV>[_<DOMAIN>] / SUREPREP_CLIENT_SECRET_<ENV>[_<DOMAIN>]
     (for a locked-down service account)

Secrets are never written to project files or logs, and never go through the Claude chat.
"""

from __future__ import annotations

import logging
import os
import re
from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple

logger = logging.getLogger(__name__)

SERVICE_PREFIX = "sureprep-binder-mcp"
INDEX_SERVICE = f"{SERVICE_PREFIX}-saved-domains"  # names only (no secrets), for listing


@dataclass(frozen=True)
class ClientCredentials:
    client_id: str
    client_secret: str
    source: str  # "session" | "credential-manager" | "environment" | "test"

    def __repr__(self) -> str:  # never leak the secret in logs/tracebacks
        return f"ClientCredentials(client_id='{self.client_id[:4]}…', source='{self.source}')"


def normalize_domain(domain: Optional[str]) -> str:
    """'Firm A' -> 'FIRM-A'; blank -> '' (the environment's default login)."""
    if not domain:
        return ""
    return re.sub(r"[^A-Za-z0-9_-]+", "-", str(domain).strip()).strip("-").upper()


def _service_name(environment: str, domain: str = "") -> str:
    domain = normalize_domain(domain)
    return f"{SERVICE_PREFIX}-{environment}" + (f"-{domain}" if domain else "")


def _keyring():
    try:
        import keyring  # type: ignore

        return keyring
    except Exception:  # pragma: no cover - keyring missing/broken
        return None


# ------------------------------------------------------------------ session memory
_SESSION: Dict[Tuple[str, str], ClientCredentials] = {}


def remember_for_session(environment: str, domain: str, client_id: str, client_secret: str) -> None:
    _SESSION[(environment, normalize_domain(domain))] = ClientCredentials(client_id.strip(), client_secret.strip(), "session")


def forget_session(environment: str, domain: str = "") -> None:
    _SESSION.pop((environment, normalize_domain(domain)), None)


# ------------------------------------------------------------------ lookup / save
def load_credentials(environment: str, domain: str = "", include_session: bool = True) -> Optional[ClientCredentials]:
    domain = normalize_domain(domain)
    if include_session and (environment, domain) in _SESSION:
        return _SESSION[(environment, domain)]
    kr = _keyring()
    if kr is not None:
        try:
            service = _service_name(environment, domain)
            client_id = kr.get_password(service, "client_id")
            client_secret = kr.get_password(service, "client_secret")
            if client_id and client_secret:
                return ClientCredentials(client_id, client_secret, "credential-manager")
        except Exception as exc:  # pragma: no cover - backend specific
            logger.warning("Could not read Credential Manager: %s", type(exc).__name__)

    # Environment(+domain)-specific variables only, so Stage credentials can never be sent to Prod.
    suffix = environment.upper() + (f"_{domain.replace('-', '_')}" if domain else "")
    client_id = os.environ.get(f"SUREPREP_CLIENT_ID_{suffix}", "").strip()
    client_secret = os.environ.get(f"SUREPREP_CLIENT_SECRET_{suffix}", "").strip()
    if client_id and client_secret:
        return ClientCredentials(client_id, client_secret, "environment")
    return None


def save_credentials(environment: str, client_id: str, client_secret: str, domain: str = "") -> None:
    kr = _keyring()
    if kr is None:
        raise RuntimeError("The 'keyring' package is not installed. Run: pip install keyring")
    domain = normalize_domain(domain)
    service = _service_name(environment, domain)
    kr.set_password(service, "client_id", client_id.strip())
    kr.set_password(service, "client_secret", client_secret.strip())
    _update_index(environment, domain, add=True)


def delete_credentials(environment: str, domain: str = "") -> None:
    domain = normalize_domain(domain)
    forget_session(environment, domain)
    kr = _keyring()
    if kr is None:
        return
    service = _service_name(environment, domain)
    for key in ("client_id", "client_secret"):
        try:
            kr.delete_password(service, key)
        except Exception:
            pass
    _update_index(environment, domain, add=False)


def saved_domains(environment: str) -> List[str]:
    """Domains with a remembered login for this environment ('(default)' = no domain name)."""
    kr = _keyring()
    if kr is None:
        return []
    try:
        raw = kr.get_password(INDEX_SERVICE, environment) or ""
    except Exception:
        return []
    return [d for d in raw.split(",") if d]


def _update_index(environment: str, domain: str, add: bool) -> None:
    kr = _keyring()
    if kr is None:
        return
    name = domain or "(default)"
    current = saved_domains(environment)
    updated = sorted(set(current) | {name}) if add else [d for d in current if d != name]
    try:
        if updated:
            kr.set_password(INDEX_SERVICE, environment, ",".join(updated))
        else:
            kr.delete_password(INDEX_SERVICE, environment)
    except Exception:
        pass


# ---------------------------------------------------------------- other secrets
NOTIFY_SERVICE = f"{SERVICE_PREFIX}-notify"


def get_secret(name: str) -> Optional[str]:
    """Notification secrets (teams_webhook_url, smtp_password) from Credential Manager, else env var."""
    kr = _keyring()
    if kr is not None:
        try:
            value = kr.get_password(NOTIFY_SERVICE, name)
            if value:
                return value
        except Exception:
            pass
    return os.environ.get(f"SUREPREP_{name.upper()}") or None


def set_secret(name: str, value: str) -> None:
    kr = _keyring()
    if kr is None:
        raise RuntimeError("The 'keyring' package is not installed. Run: pip install keyring")
    kr.set_password(NOTIFY_SERVICE, name, value)


def delete_secret(name: str) -> None:
    kr = _keyring()
    if kr is None:
        return
    try:
        kr.delete_password(NOTIFY_SERVICE, name)
    except Exception:
        pass

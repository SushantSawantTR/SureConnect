"""
Runtime configuration for the SurePrep V7 MCP server.

The API environment is NOT configured here: the user chooses it in chat at the
start of every session (see environment.py). This module only holds the
catalogue of environments and the general settings.

General settings come from environment variables (Claude Desktop "env" block,
or a local .env file next to the project root). Client ID / Client Secret are
stored per environment in Windows Credential Manager (see credentials.py).
"""

from __future__ import annotations

import logging
import os
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional
from urllib.parse import urlparse

PROJECT_ROOT = Path(__file__).resolve().parent.parent
logger = logging.getLogger(__name__)


@dataclass(frozen=True)
class EnvironmentProfile:
    name: str  # key used in tools, credentials and file names: "stage" | "prod"
    display: str  # "STAGE" | "PROD"
    base_url: str
    # UploadBinderDocuments query-parameter spelling as shown on each Swagger page.
    upload_binder_param: str
    is_production: bool
    icon: str

    @property
    def banner(self) -> str:
        return f"{self.icon} {self.display} - {self.base_url}"


# Confirmed from the V7 Swagger pages:
#   Prod  https://api.sureprep.com/swagger/ui/index      (GetToken returns Token/TokenExpiry, upload uses binder_Id)
#   Stage https://apistage.sureprep.com/swagger/ui/index (GetToken returns token/tokenExpiry, upload uses binder_id)
# Dev is intentionally not offered yet. To add an environment later, add a profile here.
_BUILTIN_PROFILES: Dict[str, EnvironmentProfile] = {
    "stage": EnvironmentProfile("stage", "STAGE", "https://apistage.sureprep.com/V7", "binder_id", False, "🟢"),
    "prod": EnvironmentProfile("prod", "PROD", "https://api.sureprep.com/V7", "binder_Id", True, "🔴"),
}

ENV_ALIASES = {
    "stage": "stage", "stg": "stage", "staging": "stage", "stage env": "stage",
    "prod": "prod", "production": "prod", "prd": "prod", "prod env": "prod", "live": "prod",
}

DEFAULT_EXCEL_NAME = "Bulk Binder Creation.xlsx"

# File types accepted by UploadBinderDocuments (SurePrep V7 docs).
ALLOWED_UPLOAD_EXTENSIONS = (".pdf", ".xls", ".xlsx", ".docx", ".xml", ".xlsm")

def default_data_dir() -> Path:
    """
    Run history, ledgers, locks, worker files and logs live OUTSIDE the project folder
    (which is usually synced by OneDrive - syncing locks files and breaks atomic replaces).
    Windows: %LOCALAPPDATA%\\SurePrepBinderMCP. Both the MCP server and the worker compute the
    same path without any configuration, so they always share it.
    """
    local = os.environ.get("LOCALAPPDATA")
    if os.name == "nt" and local:
        return Path(local) / "SurePrepBinderMCP"
    return PROJECT_ROOT / ".data"


_NON_PROD_HOST_TAGS = ("stage", "staging", "dev", "uat", "qa", "test", "sandbox", "localhost")


def set_env_values(path: Path, updates: Dict[str, Optional[str]]) -> None:
    """Set (or, with None, remove) KEY=VALUE lines in a .env file; every other line is kept as it is."""
    raw = path.read_bytes().decode("utf-8-sig") if path.exists() else ""
    newline = "\r\n" if "\r\n" in raw else "\n"
    lines = raw.splitlines()
    done = set()
    kept = []
    for line in lines:
        key = line.split("=", 1)[0].strip() if "=" in line and not line.lstrip().startswith("#") else None
        if key in updates:
            if updates[key] is not None and key not in done:
                kept.append(f"{key}={updates[key]}")
            done.add(key)
            continue
        kept.append(line)
    kept.extend(f"{k}={v}" for k, v in updates.items() if v is not None and k not in done)
    path.write_text(newline.join(kept) + newline, encoding="utf-8", newline="")


def is_bundle_install() -> bool:
    """True for a one-click (.mcpb) install: packages in <root>/lib and no venv / project .env."""
    return (PROJECT_ROOT / "lib").is_dir() and not (PROJECT_ROOT / "venv").exists()


def settings_env_file() -> Path:
    """The .env file this install reads its local settings from (a one-click install keeps it in the data folder,
    because Claude Desktop replaces the extension folder on every update)."""
    if (PROJECT_ROOT / ".env").exists() or not is_bundle_install():
        return PROJECT_ROOT / ".env"
    return default_data_dir() / ".env"


def _load_dotenv(path: Path) -> None:
    """Minimal .env loader (KEY=VALUE lines). Real env vars always win."""
    if not path.exists():
        return
    for raw in path.read_text(encoding="utf-8").splitlines():
        line = raw.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key, value = key.strip(), value.strip().strip('"').strip("'")
        os.environ.setdefault(key, value)


def _env_int(name: str, default: Optional[int]) -> Optional[int]:
    value = os.environ.get(name, "").strip()
    if value == "":
        return default
    return int(value)


def _env_bool(name: str, default: bool) -> bool:
    value = os.environ.get(name, "").strip().lower()
    if value == "":
        return default
    return value in ("1", "true", "yes", "y", "on")


def _consent_setting() -> Optional[int]:
    """SUREPREP_7216_CONSENT: 1 (default) or 0 = always send that value; 'excel' = read it from each row."""
    raw = os.environ.get("SUREPREP_7216_CONSENT", "1").strip().lower()
    if raw in ("excel", "row", "none", ""):
        return None
    return 1 if raw in ("1", "true", "yes", "y") else 0


def host_is_production(base_url: str) -> bool:
    """Anything not clearly a test host counts as production (safe default)."""
    host = (urlparse(base_url).hostname or "").lower()
    return not any(tag in host for tag in _NON_PROD_HOST_TAGS)


def load_profiles() -> Dict[str, EnvironmentProfile]:
    """Built-in profiles, with optional URL overrides (SUREPREP_URL_STAGE / SUREPREP_URL_PROD)."""
    profiles: Dict[str, EnvironmentProfile] = {}
    for key, profile in _BUILTIN_PROFILES.items():
        override = os.environ.get(f"SUREPREP_URL_{key.upper()}", "").strip().rstrip("/")
        if override:
            profile = EnvironmentProfile(
                profile.name, profile.display, override, profile.upload_binder_param,
                profile.is_production or host_is_production(override), profile.icon,
            )
        profiles[key] = profile
    return profiles


@dataclass
class Settings:
    profiles: Dict[str, EnvironmentProfile]
    allowed_environments: List[str]
    environment_idle_minutes: int = 30
    auth_scheme: str = "Bearer"
    timeout_seconds: float = 60.0
    upload_timeout_seconds: float = 180.0
    max_retries: int = 3
    token_refresh_buffer_minutes: int = 5
    # Optional headers shown on the V7 Swagger page. Sent only when set.
    source_header: Optional[str] = None
    domain_id_header: Optional[str] = None
    # Extra fields a domain requires for CreateBinder (e.g. Custom_Field), checked in the dry run.
    # Read from SUREPREP_REQUIRED_FIELDS plus SUREPREP_REQUIRED_FIELDS_<ENV> and _<ENV>_<DOMAIN>.
    required_fields_raw: Dict[str, str] = field(default_factory=dict)
    # Is7216ConsentReceived sent with every new binder (SurePrep requires it). None = take it from the Excel row.
    consent_7216_default: Optional[int] = 1
    # SubmitBinder defaults (can be overridden per Excel row / per call).
    additive_default: int = 0
    in_house_default: int = 0
    # UploadBinderDocuments query defaults. None = parameter not sent.
    upload_defaults: Dict[str, Optional[int]] = field(default_factory=dict)
    excel_file_name: str = DEFAULT_EXCEL_NAME
    file_stable_seconds: int = 30
    log_dir: Path = PROJECT_ROOT / ".data" / "logs"
    log_level: str = "INFO"
    data_dir: Path = PROJECT_ROOT / ".data"
    # Phase 3
    max_concurrency: int = 1  # binders processed in parallel within one run
    manual_archive: bool = True  # chat runs move the Excel + documents into Archive/<run>/ like automation (never delete)
    chat_upload_dir: Path = PROJECT_ROOT / "ChatUploads"  # documents attached in chat (never the drop box)
    worker_dir: Path = PROJECT_ROOT / ".data" / "worker"  # jobs.json / status.json shared by server and worker
    worker_check_seconds: int = 60  # how often the background worker looks at each folder
    notify_on: str = "all"  # "all" | "failures" | "off"
    notify_include_locators: bool = False  # client locators in notifications (off = counts only)
    notify_email_to: List[str] = field(default_factory=list)
    smtp_host: Optional[str] = None
    smtp_port: int = 587
    smtp_from: Optional[str] = None
    smtp_user: Optional[str] = None
    smtp_starttls: bool = True
    smtp_ssl: bool = False  # implicit TLS (port 465)
    notify_outlook: bool = False  # v2.12.2: email SUREPREP_NOTIFY_EMAIL_TO through this PC's Outlook (no server/password)
    # v2.11: ask SurePrep what the domain requires (custom field, 7216 consent, Additive) before each run.
    domain_rules_enabled: bool = True
    # v2.11: minutes a binder takes by hand in FileRoom - used ONLY for the dashboard's "time saved" estimate.
    manual_minutes_per_binder: Optional[float] = None
    # v2.12: pause between SurePrep calls when many binders are checked (briefing, status alerts) - rate limits unknown.
    briefing_pause_seconds: float = 0.25
    # The environment (+ optional SurePrep domain/firm) chosen in chat for this session.
    profile: Optional[EnvironmentProfile] = None
    domain: str = ""

    # -- active-environment helpers (all safe when nothing is selected) --
    def apply_environment(self, profile: Optional[EnvironmentProfile], domain: str = "") -> None:
        self.profile = profile
        self.domain = domain if profile else ""

    @property
    def scope(self) -> str:
        """Key for per-environment+domain records (ledger, history): 'stage', 'prod-firm-a'."""
        if not self.profile:
            return "none"
        return self.profile.name + (f"-{self.domain.lower()}" if self.domain else "")

    @property
    def banner(self) -> str:
        if not self.profile:
            return "⚪ NO ENVIRONMENT SELECTED"
        return self.profile.banner + (f"  ·  domain {self.domain}" if self.domain else "")

    @property
    def environment(self) -> Optional[str]:
        return self.profile.name if self.profile else None

    @property
    def base_url(self) -> str:
        if not self.profile:
            raise RuntimeError("No SurePrep environment selected")
        return self.profile.base_url

    @property
    def upload_binder_param(self) -> str:
        return self.profile.upload_binder_param if self.profile else "binder_Id"

    @property
    def is_production(self) -> bool:
        return bool(self.profile and (self.profile.is_production or host_is_production(self.profile.base_url)))

    def required_fields(self) -> List[str]:
        """Field names required for new binders in the selected environment + domain."""
        keys = ["", self.environment or ""]
        if self.environment and self.domain:
            keys.append(f"{self.environment}_{self.domain}")
        names: List[str] = []
        for key in keys:
            for name in self.required_fields_raw.get(key.upper().replace("-", "_"), "").split(","):
                if name.strip() and name.strip() not in names:
                    names.append(name.strip())
        return names

    @property
    def lock_dir(self) -> Path:
        return self.data_dir / "locks"

    @property
    def label(self) -> str:
        if not self.profile:
            return "NO ENVIRONMENT SELECTED"
        return f"{self.profile.display}{' / ' + self.domain if self.domain else ''} ({self.profile.base_url})"


def load_settings() -> Settings:
    _load_dotenv(PROJECT_ROOT / ".env")
    _load_dotenv(default_data_dir() / ".env")  # v2.16: settings file of a one-click install (project .env wins)

    if os.environ.get("SUREPREP_ENV") or os.environ.get("SUREPREP_BASE_URL"):
        logger.warning("SUREPREP_ENV / SUREPREP_BASE_URL are ignored: the environment is chosen in chat each session.")

    profiles = load_profiles()
    allowed_raw = os.environ.get("SUREPREP_ALLOWED_ENVS", "stage,prod")
    allowed = [e.strip().lower() for e in allowed_raw.split(",") if e.strip().lower() in profiles]
    if not allowed:
        raise ValueError(f"SUREPREP_ALLOWED_ENVS='{allowed_raw}' names no known environment ({sorted(profiles)})")

    data_dir = Path(os.environ.get("SUREPREP_DATA_DIR", "") or default_data_dir())

    upload_defaults = {
        "isK1Document": _env_int("SUREPREP_UPLOAD_IS_K1", 0),
        "isBookmarkOnly": _env_int("SUREPREP_UPLOAD_IS_BOOKMARK_ONLY", 0),
        "isOCR": _env_int("SUREPREP_UPLOAD_IS_OCR", 1),  # most domains need at least one OCR document to submit
        "documentType": _env_int("SUREPREP_UPLOAD_DOCUMENT_TYPE", None),
        "submissionSource": _env_int("SUREPREP_UPLOAD_SUBMISSION_SOURCE", None),
        "isTaxSoftwareFile": _env_int("SUREPREP_UPLOAD_IS_TAX_SOFTWARE_FILE", None),
    }

    return Settings(
        profiles=profiles,
        allowed_environments=allowed,
        environment_idle_minutes=int(os.environ.get("SUREPREP_ENV_IDLE_MINUTES", "30")),
        auth_scheme=os.environ.get("SUREPREP_AUTH_SCHEME", "Bearer").strip(),
        timeout_seconds=float(os.environ.get("SUREPREP_TIMEOUT_SECONDS", "60")),
        upload_timeout_seconds=float(os.environ.get("SUREPREP_UPLOAD_TIMEOUT_SECONDS", "180")),
        max_retries=int(os.environ.get("SUREPREP_MAX_RETRIES", "3")),
        token_refresh_buffer_minutes=int(os.environ.get("SUREPREP_TOKEN_BUFFER_MINUTES", "5")),
        source_header=os.environ.get("SUREPREP_SOURCE") or None,
        domain_id_header=os.environ.get("SUREPREP_DOMAIN_ID") or None,
        additive_default=1 if _env_bool("SUREPREP_ADDITIVE_DEFAULT", False) else 0,
        consent_7216_default=_consent_setting(),
        required_fields_raw={("" if k == "SUREPREP_REQUIRED_FIELDS" else k[len("SUREPREP_REQUIRED_FIELDS_"):]): v
                             for k, v in os.environ.items() if k.startswith("SUREPREP_REQUIRED_FIELDS")},
        in_house_default=1 if _env_bool("SUREPREP_IN_HOUSE_DEFAULT", False) else 0,
        upload_defaults=upload_defaults,
        excel_file_name=os.environ.get("SUREPREP_EXCEL_NAME", DEFAULT_EXCEL_NAME),
        file_stable_seconds=int(os.environ.get("SUREPREP_FILE_STABLE_SECONDS", "30")),
        data_dir=data_dir,
        log_dir=Path(os.environ.get("SUREPREP_LOG_DIR", str(data_dir / "logs"))),
        log_level=os.environ.get("SUREPREP_LOG_LEVEL", "INFO").upper(),
        max_concurrency=max(1, min(10, int(os.environ.get("SUREPREP_MAX_CONCURRENCY", "1")))),
        manual_archive=_env_bool("SUREPREP_MANUAL_ARCHIVE", True),
        chat_upload_dir=Path(os.environ.get("SUREPREP_CHAT_UPLOAD_DIR") or PROJECT_ROOT / "ChatUploads").expanduser(),
        worker_dir=Path(os.environ.get("SUREPREP_WORKER_DIR", str(data_dir / "worker"))),
        worker_check_seconds=max(15, int(os.environ.get("SUREPREP_WORKER_CHECK_SECONDS", "60"))),
        notify_on=os.environ.get("SUREPREP_NOTIFY_ON", "all").strip().lower(),
        notify_include_locators=_env_bool("SUREPREP_NOTIFY_INCLUDE_LOCATORS", False),
        notify_email_to=[a.strip() for a in os.environ.get("SUREPREP_NOTIFY_EMAIL_TO", "").replace(";", ",").split(",") if a.strip()],
        notify_outlook=_env_bool("SUREPREP_NOTIFY_OUTLOOK", False),
        smtp_host=os.environ.get("SUREPREP_SMTP_HOST") or None,
        smtp_port=int(os.environ.get("SUREPREP_SMTP_PORT", "587")),
        smtp_from=os.environ.get("SUREPREP_SMTP_FROM") or None,
        smtp_user=os.environ.get("SUREPREP_SMTP_USER") or None,
        smtp_starttls=_env_bool("SUREPREP_SMTP_STARTTLS", True),
        smtp_ssl=_env_bool("SUREPREP_SMTP_SSL", os.environ.get("SUREPREP_SMTP_PORT", "").strip() == "465"),
        domain_rules_enabled=os.environ.get("SUREPREP_DOMAIN_RULES", "on").strip().lower() not in ("off", "0", "false", "no"),
        manual_minutes_per_binder=_env_minutes("SUREPREP_MANUAL_MINUTES_PER_BINDER"),
        briefing_pause_seconds=max(0.0, min(5.0, float(os.environ.get("SUREPREP_CALL_PAUSE_SECONDS", "0.25") or 0.25))),
    )


def _env_minutes(name: str) -> Optional[float]:
    raw = os.environ.get(name, "").strip()
    if not raw:
        return None
    try:
        value = float(raw)
    except ValueError:
        logger.warning("%s=%r is not a number - ignored", name, raw)
        return None
    return value if 0 < value <= 600 else None


def resolve_environment_name(text: str) -> Optional[str]:
    """Map what a user typed ('Prod env', 'Production', 'stage') to a profile key."""
    cleaned = " ".join(str(text or "").lower().replace("environment", "env").replace(".", " ").split())
    return ENV_ALIASES.get(cleaned) or ENV_ALIASES.get(cleaned.replace(" env", ""))

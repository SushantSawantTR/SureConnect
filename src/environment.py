"""
Per-session environment selection.

Rules
  * No environment is selected when the server starts, and the choice is never
    saved to disk - the user is asked again after every Claude Desktop restart.
  * Every tool that talks to SurePrep is blocked until the user picks one.
  * The choice expires after SUREPREP_ENV_IDLE_MINUTES of inactivity (default 30),
    because one server process is shared by all Claude conversations.
  * Switching is refused while a run or folder automation is active.
  * Selecting an environment points the client at that environment's URL and
    credentials, discards any token from another environment, then logs in.
"""

from __future__ import annotations

import logging
from datetime import datetime, timedelta
from typing import Callable, Optional, Tuple

from config import EnvironmentProfile, Settings, resolve_environment_name
from credentials import normalize_domain

logger = logging.getLogger(__name__)


class EnvironmentSession:
    def __init__(self, settings: Settings, busy: Callable[[], Optional[str]], on_switch: Callable[[], None]) -> None:
        """
        busy()      -> reason string when switching is not allowed (run/automation active), else None
        on_switch() -> reset the API client (drop token and connection)
        """
        self.settings = settings
        self._busy = busy
        self._on_switch = on_switch
        self.selected_at: Optional[datetime] = None
        self.last_activity: Optional[datetime] = None
        self.expired_reason: Optional[str] = None

    # -------------------------------------------------------------- queries
    @property
    def profile(self) -> Optional[EnvironmentProfile]:
        return self.settings.profile

    @property
    def idle_limit(self) -> timedelta:
        return timedelta(minutes=self.settings.environment_idle_minutes)

    def options_text(self) -> str:
        return " or ".join(self.settings.profiles[e].display for e in self.settings.allowed_environments)

    def check_active(self, now: Optional[datetime] = None) -> bool:
        """True if an environment is selected and not expired. Expires it if idle too long."""
        if self.profile is None:
            return False
        now = now or datetime.now()
        if self._busy() is None and self.last_activity and now - self.last_activity > self.idle_limit:
            self.expired_reason = (f"The {self.profile.display} selection expired after "
                                   f"{self.settings.environment_idle_minutes} minutes without activity.")
            logger.info(self.expired_reason)
            self.settings.apply_environment(None)
            self._on_switch()
            return False
        return True

    def touch(self) -> None:
        self.last_activity = datetime.now()

    def expires_at(self) -> Optional[datetime]:
        return self.last_activity + self.idle_limit if self.last_activity and self.profile else None

    def gate_message(self) -> str:
        prefix = f"{self.expired_reason}\n" if self.expired_reason else ""
        return (
            f"{prefix}⛔ No SurePrep environment is selected for this session.\n"
            f"ASK THE USER which environment to use: {self.options_text()}. "
            "Do not choose or assume one on their behalf. Then call select_environment with their answer."
        )

    # -------------------------------------------------------------- actions
    def end(self, reason: str) -> Tuple[bool, str]:
        """Log off: forget the selection and the token. Refused while a run or automation is active."""
        if self.profile is None:
            return False, "No environment is selected - you are already logged off."
        busy = self._busy()
        if busy:
            return False, f"⛔ Cannot log off from {self.settings.label} while {busy}."
        logger.info("Logged off: %s", self.settings.banner)
        self._on_switch()
        self.settings.apply_environment(None)
        self.selected_at = self.last_activity = None
        self.expired_reason = reason
        return True, reason

    def select(self, requested: str, domain: str = "") -> Tuple[bool, str]:
        domain = normalize_domain(domain)
        name = resolve_environment_name(requested)
        if name is None or name not in self.settings.profiles:
            return False, f"❌ Unknown environment '{requested}'. Available: {self.options_text()}."
        if name not in self.settings.allowed_environments:
            return False, f"❌ {name.upper()} is not enabled on this computer. Available: {self.options_text()}."

        current, current_domain = self.profile, self.settings.domain
        changing = current is None or current.name != name or current_domain != domain
        if current is not None and changing:
            reason = self._busy()
            if reason:
                target = name.upper() + (f" / {domain}" if domain else "")
                return False, f"⛔ Cannot switch to {target} while {reason}. Stop it first."

        profile = self.settings.profiles[name]
        if changing:
            self._on_switch()
            self.settings.apply_environment(profile, domain)
            logger.info("Environment selected: %s", self.settings.banner)
        self.selected_at = datetime.now()
        self.expired_reason = None
        self.touch()
        return True, self.settings.banner

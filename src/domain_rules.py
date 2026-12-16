"""
Automatic domain checks (v2.11).

Before a dry run or a run, ask SurePrep what the logged-in environment + domain requires, so rows that
SurePrep would reject are flagged in the preview instead of failing at CreateBinder. Read-only Lookup V7 calls:

  Lookup/CustomFieldEnabled  -> {"IsCustomFieldEnabled": bool, "CustomFieldName": str}
  Lookup/7216ConsentEnabled  -> {"Is7216ConsentEnabled": bool}
  Lookup/AdminSettings       -> {"IsAdditiveEnabled": bool}

(Shapes taken from the SurePrep API source: LookupController + CustomFieldResponse / ConsentResponse /
AdminSettingsResponse. Keys are read case-insensitively.)

Rules applied to NEW binder rows (rows that add documents to an existing binder are never touched):
  * custom field on   -> Custom_Field must be filled (SurePrep error 1094 otherwise)            [error]
  * 7216 consent off  -> service types 3 (SCANverify 1040) and 5 (Outsource Offshore) need it  [error, 1339]
  * Additive off      -> a row asking for IsProcessedByAdditive=1                              [warning only]

Anything SurePrep does not answer is reported as "not available" and simply not checked - a lookup failure
never blocks a run. SUREPREP_DOMAIN_RULES=off switches the whole feature off.
"""

from __future__ import annotations

import logging
import time
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional

logger = logging.getLogger("sureprep_mcp.domain_rules")

# Service types SurePrep only accepts when the domain has 7216 consent enabled (BinderService.Validate7216ConsentAsync).
SERVICE_TYPES_NEEDING_7216 = {3: "SCANverify 1040", 5: "Outsource Offshore"}

FRESH_SECONDS = 30 * 60  # answers are reused for 30 minutes per environment + domain
RETRY_SECONDS = 5 * 60  # if SurePrep did not answer, ask again after 5 minutes

TAG = "(domain check)"


def _ci(record: Dict[str, Any], name: str) -> Any:
    lowered = {str(k).lower(): v for k, v in record.items()}
    return lowered.get(name.lower())


def _as_bool(value: Any) -> Optional[bool]:
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return bool(value)
    if isinstance(value, str) and value.strip().lower() in ("true", "1", "yes"):
        return True
    if isinstance(value, str) and value.strip().lower() in ("false", "0", "no"):
        return False
    return None


def _record(data: Any) -> Optional[Dict[str, Any]]:
    if isinstance(data, list):
        data = data[0] if data and isinstance(data[0], dict) else None
    return data if isinstance(data, dict) else None


def _as_int(value: Any) -> Optional[int]:
    try:
        return int(str(value).strip())
    except (TypeError, ValueError):
        return None


@dataclass
class DomainRules:
    scope: str
    label: str = ""
    custom_field_enabled: Optional[bool] = None
    custom_field_name: str = ""
    consent_7216_enabled: Optional[bool] = None
    additive_enabled: Optional[bool] = None
    unavailable: List[str] = field(default_factory=list)
    fetched_at: float = field(default_factory=time.monotonic)

    @property
    def answered(self) -> bool:
        return any(v is not None for v in (self.custom_field_enabled, self.consent_7216_enabled, self.additive_enabled))

    def is_fresh(self, now: Optional[float] = None) -> bool:
        age = (now if now is not None else time.monotonic()) - self.fetched_at
        return age < (FRESH_SECONDS if self.answered else RETRY_SECONDS)

    @property
    def custom_field_label(self) -> str:
        return f"'{self.custom_field_name}'" if self.custom_field_name else "(no name given)"

    def summary(self) -> str:
        """One line for the dry run / status, e.g. 'custom field 'Project' required · 7216 consent on · Additive off'."""
        parts = []
        if self.custom_field_enabled is True:
            parts.append(f"custom field {self.custom_field_label} required")
        elif self.custom_field_enabled is False:
            parts.append("no custom field")
        if self.consent_7216_enabled is not None:
            parts.append(f"7216 consent {'on' if self.consent_7216_enabled else 'off'}")
        if self.additive_enabled is not None:
            parts.append(f"Additive {'on' if self.additive_enabled else 'off'}")
        if self.unavailable:
            parts.append(f"not available: {', '.join(self.unavailable)}")
        return "Domain checks (read from SurePrep): " + (" · ".join(parts) if parts else "nothing was returned")

    def check(self, engagement: Dict[str, Any], submit: Dict[str, Any], additive_default: int,
              errors: List[str], warnings: List[str]) -> None:
        """Add errors / warnings for ONE new-binder row. Existing messages for the same field are not repeated."""
        if self.custom_field_enabled and not str(engagement.get("Custom_Field") or "").strip():
            if not any(e.startswith("Custom_Field ") for e in errors):  # already reported via SUREPREP_REQUIRED_FIELDS
                errors.append(f"custom_Field is required in this domain - custom field {self.custom_field_label} is turned on, "
                              f"so SurePrep would reject the row (error 1094) {TAG}")
        service = _as_int(engagement.get("Service_Type_Id"))
        if self.consent_7216_enabled is False and service in SERVICE_TYPES_NEEDING_7216:
            errors.append(f"Service type {service} ({SERVICE_TYPES_NEEDING_7216[service]}) needs 7216 consent, which is turned "
                          "off for this domain, so SurePrep would reject the row (error 1339). Pick another service type, "
                          f"or ask your FileRoom admin to turn 7216 consent on {TAG}")
        wanted = submit.get("IsProcessedByAdditive")
        if self.additive_enabled is False and _as_int(additive_default if wanted is None else wanted) == 1:
            warnings.append("Additive is turned off for this domain, but this row asks for Additive (IsProcessedByAdditive=1) - "
                            f"SurePrep may reject or ignore it {TAG}")


_CACHE: Dict[str, DomainRules] = {}


def clear_cache(scope: Optional[str] = None) -> None:
    if scope is None:
        _CACHE.clear()
    else:
        _CACHE.pop(scope, None)


def cached(scope: str) -> Optional[DomainRules]:
    rules = _CACHE.get(scope)
    return rules if rules and rules.is_fresh() else None


async def get_rules(client, settings, force: bool = False) -> Optional[DomainRules]:
    """The domain's rules, read from SurePrep (cached). None when switched off or no environment is selected."""
    if not getattr(settings, "domain_rules_enabled", True) or not settings.profile:
        return None
    scope = settings.scope
    if not force:
        hit = cached(scope)
        if hit:
            return hit
    rules = DomainRules(scope, settings.label.split(" (")[0])

    result = await client.lookup("Lookup/CustomFieldEnabled")
    record = _record(result.data) if result.success else None
    flag = _as_bool(_ci(record, "IsCustomFieldEnabled")) if record else None
    if flag is None:
        rules.unavailable.append("custom field")
    else:
        rules.custom_field_enabled = flag
        rules.custom_field_name = str(_ci(record, "CustomFieldName") or "").strip() if flag else ""

    result = await client.lookup("Lookup/7216ConsentEnabled")
    record = _record(result.data) if result.success else None
    flag = _as_bool(_ci(record, "Is7216ConsentEnabled")) if record else None
    if flag is None:
        rules.unavailable.append("7216 consent")
    else:
        rules.consent_7216_enabled = flag

    result = await client.lookup("Lookup/AdminSettings")
    record = _record(result.data) if result.success else None
    flag = _as_bool(_ci(record, "IsAdditiveEnabled")) if record else None
    if flag is None:
        rules.unavailable.append("Additive setting")
    else:
        rules.additive_enabled = flag

    logger.info("Domain rules for %s: %s", scope, rules.summary())
    _CACHE[scope] = rules
    return rules

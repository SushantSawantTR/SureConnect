"""
SurePrep V7 API client.

Endpoints (from the V7 Swagger page, apistage.sureprep.com):
  POST /V7/Authenticate/GetToken         JSON {ClientID, ClientSecret} -> {token, tokenExpiry}
  POST /V7/Binder/CreateBinder           JSON engagement body          -> int32 binder ID
  POST /V7/Binder/UploadBinderDocuments  query flags + multipart "file" -> [{name, message, size}]
  POST /V7/Binder/SubmitBinder           JSON {Binder_Id, IsProcessedByAdditive, IsInHouseProcess}
Errors (400): {BinderID, ErrorCode, ErrorDesc} as JSON, or the same fields as XML.
Auth: "Authorization: Bearer <token>" on every call except GetToken.

Behaviour:
  * one pooled httpx client, token refreshed automatically before expiry
  * one automatic re-authentication on HTTP 401
  * retries with exponential backoff on network errors and 408/429/5xx
  * tokens, secrets and SSNs are never written to the log
"""

from __future__ import annotations

import asyncio
import json
import logging
import mimetypes
import re
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Callable, Dict, Optional, Tuple

import httpx

from config import Settings
from credentials import ClientCredentials
from error_codes import RETRIABLE_HTTP_STATUSES, describe
from tls import ssl_context

logger = logging.getLogger(__name__)

CONTENT_TYPES = {
    ".pdf": "application/pdf",
    ".xls": "application/vnd.ms-excel",
    ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ".xlsm": "application/vnd.ms-excel.sheet.macroEnabled.12",
    ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    ".xml": "application/xml",
}

DEFAULT_TOKEN_LIFETIME = timedelta(minutes=55)  # used only if tokenExpiry is missing

# Failures where the request provably never reached the server - the only ones
# retried, because CreateBinder / Upload / Submit are not idempotent.
NOT_SENT_ERRORS = (httpx.ConnectError, httpx.ConnectTimeout, httpx.PoolTimeout)

VERIFIED_NO_STATUS = "Completed by SurePrep - no firm status set yet"


def is_verified_no_status(status_id: Any) -> bool:
    """GetStatus Id 0: SurePrep finished verification and the firm has not set a status of its own yet."""
    return str(status_id).strip() == "0"


def status_label(name: Any, status_id: Any) -> str:
    """SurePrep's status name, or a readable label when it sends none.

    API.Proc_GetBinderStatus answers Id 0 with an empty name when verification is complete
    (Fax2Tax2Completed = 1) and no domain status is assigned (SurePrep's status list calls 0 "Completed");
    Ids above 100 are the domain's own statuses.
    """
    text_name = "" if name is None else str(name).strip()
    if text_name:
        return text_name
    if is_verified_no_status(status_id):
        return VERIFIED_NO_STATUS
    if status_id in (None, ""):
        return "unknown"
    return f"status {status_id} (SurePrep sent no name)"


@dataclass
class ApiResult:
    success: bool
    data: Any = None
    error_code: Optional[str] = None
    error_desc: Optional[str] = None
    http_status: Optional[int] = None
    details: Dict[str, Any] = field(default_factory=dict)
    # True when the request may have reached SurePrep but no answer came back
    # (e.g. read timeout). The call is NOT retried; check FileRoom.
    outcome_unknown: bool = False

    @property
    def message(self) -> str:
        if self.success:
            return "OK"
        return describe(self.error_code, self.error_desc, self.http_status)


class AuthenticationError(RuntimeError):
    pass


def _ci_get(data: Dict[str, Any], *names: str) -> Any:
    """Case-insensitive dict lookup."""
    lowered = {str(k).lower(): v for k, v in data.items()}
    for name in names:
        if name.lower() in lowered:
            return lowered[name.lower()]
    return None


def _parse_expiry(value: Any) -> Optional[datetime]:
    if not value:
        return None
    text = str(value).strip()
    try:
        if text.endswith("Z"):
            text = text[:-1] + "+00:00"
        parsed = datetime.fromisoformat(text)
    except ValueError:
        return None
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=timezone.utc)
    return parsed


def parse_error(response: httpx.Response) -> Tuple[Optional[str], Optional[str]]:
    """Extract (ErrorCode, ErrorDesc) from a JSON, XML or plain-text body."""
    text = response.text or ""
    try:
        data = response.json()
    except (json.JSONDecodeError, ValueError):
        data = None
    if isinstance(data, list) and data and isinstance(data[0], dict):
        data = data[0]
    if isinstance(data, dict):
        code = _ci_get(data, "ErrorCode", "errorCode", "code")
        desc = _ci_get(data, "ErrorDesc", "errorMessage", "Message", "message")
        return (str(code) if code not in (None, "") else None, str(desc) if desc else (text or None))
    code_m = re.search(r"<ErrorCode>(.*?)</ErrorCode>", text, re.S)
    desc_m = re.search(r"<ErrorDesc>(.*?)</ErrorDesc>", text, re.S)
    if code_m or desc_m:
        return (code_m.group(1).strip() if code_m else None, desc_m.group(1).strip() if desc_m else None)
    return None, text.strip() or response.reason_phrase


def _disposition_name(header: str) -> Optional[str]:
    """File name from a Content-Disposition header (filename* first), or None."""
    if not header:
        return None
    match = re.search(r"filename\*\s*=\s*(?:UTF-8|utf-8)''([^;]+)", header)
    if match:
        from urllib.parse import unquote
        return unquote(match.group(1).strip().strip('"')) or None
    match = re.search(r'filename\s*=\s*"?([^";]+)"?', header)
    return match.group(1).strip() if match else None


def _body_has_error(data: Any) -> bool:
    if isinstance(data, list) and data and isinstance(data[0], dict):
        data = data[0]
    if not isinstance(data, dict):
        return False
    code = _ci_get(data, "ErrorCode")
    return code not in (None, "", "0", 0)


class SurePrepV7Client:
    def __init__(
        self,
        settings: Settings,
        credentials_provider: Callable[[], Optional[ClientCredentials]],
        transport: Optional[httpx.AsyncBaseTransport] = None,
        sleep: Callable[[float], Any] = asyncio.sleep,
    ) -> None:
        self.settings = settings
        self._credentials_provider = credentials_provider
        self._transport = transport
        self._sleep = sleep
        self._http: Optional[httpx.AsyncClient] = None
        self._http_base: Optional[str] = None
        self._token: Optional[str] = None
        self._token_expiry: Optional[datetime] = None
        self._token_env: Optional[str] = None  # environment that issued the token
        self._auth_lock = asyncio.Lock()
        self._refresh_lock = asyncio.Lock()

    # ------------------------------------------------------------------ infra
    def _client(self) -> httpx.AsyncClient:
        base = self.settings.base_url  # raises if no environment is selected
        if self._http is None or self._http_base != base:
            self._discard_http()
            self._http = httpx.AsyncClient(
                base_url=base + "/",
                timeout=self.settings.timeout_seconds,
                transport=self._transport,
                verify=ssl_context(),  # Windows certificate store - works behind corporate HTTPS inspection
                headers={"Accept": "application/json"},
            )
            self._http_base = base
        return self._http

    def _discard_http(self) -> None:
        old, self._http, self._http_base = self._http, None, None
        if old is not None:
            try:
                asyncio.get_running_loop().create_task(old.aclose())
            except RuntimeError:  # no running loop (tests / shutdown)
                pass

    def reset(self) -> None:
        """Forget the token and connection - called when the environment changes or expires."""
        self._token = self._token_expiry = self._token_env = None
        self._discard_http()

    async def aclose(self) -> None:
        if self._http is not None:
            await self._http.aclose()
            self._http = None
            self._http_base = None

    def _auth_headers(self, extra: Optional[Dict[str, str]] = None) -> Dict[str, str]:
        scheme = self.settings.auth_scheme
        headers = {"Authorization": f"{scheme} {self._token}" if scheme else str(self._token)}
        if self.settings.source_header:
            headers["Source"] = self.settings.source_header
        if self.settings.domain_id_header:
            headers["x-sp-domain-id"] = self.settings.domain_id_header
        if extra:
            headers.update({k: v for k, v in extra.items() if v})
        return headers

    # ------------------------------------------------------------------- auth
    @property
    def is_authenticated(self) -> bool:
        if not self._token or not self._token_expiry:
            return False
        if self._token_env != self.settings.environment:  # never reuse a token across environments
            return False
        buffer = timedelta(minutes=self.settings.token_refresh_buffer_minutes)
        return datetime.now(timezone.utc) < self._token_expiry - buffer

    def token_status(self) -> Dict[str, Any]:
        profile = self.settings.profile
        return {
            "environment": profile.name if profile else None,
            "base_url": profile.base_url if profile else None,
            "authenticated": self.is_authenticated,
            "token_expires_utc": self._token_expiry.isoformat() if self._token_expiry and self.is_authenticated else None,
        }

    async def authenticate(self, force: bool = False) -> ApiResult:
        async with self._auth_lock:
            if self.settings.profile is None:
                return ApiResult(False, error_desc="No SurePrep environment selected - ask the user and call select_environment.")
            if self.is_authenticated and not force:
                return ApiResult(True, data=self.token_status())
            environment = self.settings.environment
            creds = self._credentials_provider()
            if creds is None:
                return ApiResult(
                    False,
                    error_desc=(
                        f"No Client ID / Client Secret stored for '{environment}'. "
                        f"Run: python scripts\\store_credentials.py --env {environment}"
                    ),
                )
            try:
                response = await self._client().post(
                    "Authenticate/GetToken",
                    json={"ClientID": creds.client_id, "ClientSecret": creds.client_secret},
                )
            except httpx.HTTPError as exc:
                logger.error("GetToken network error: %s", type(exc).__name__)
                return ApiResult(False, error_desc=f"Network error calling GetToken: {exc}")

            logger.info("GetToken -> HTTP %s", response.status_code)  # body never logged
            if response.status_code != 200:
                code, desc = parse_error(response)
                return ApiResult(False, error_code=code, error_desc=desc, http_status=response.status_code)
            try:
                data = response.json()
            except ValueError:
                return ApiResult(False, error_desc="GetToken returned a non-JSON body", http_status=200)
            token = _ci_get(data, "token", "Token", "access_token") if isinstance(data, dict) else None
            if not token:
                return ApiResult(False, error_desc="GetToken response did not contain a token", http_status=200)
            # Stage returns token/tokenExpiry, Prod returns Token/TokenExpiry - lookup is case-insensitive.
            self._token = str(token)
            self._token_env = environment
            self._token_expiry = _parse_expiry(_ci_get(data, "tokenExpiry", "expires")) or (
                datetime.now(timezone.utc) + DEFAULT_TOKEN_LIFETIME
            )
            logger.info("Authenticated to %s; token valid until %s", self.settings.label, self._token_expiry.isoformat())
            return ApiResult(True, data=self.token_status())

    async def _ensure_token(self) -> None:
        if not self.is_authenticated:
            result = await self.authenticate()
            if not result.success:
                raise AuthenticationError(result.message)

    # ---------------------------------------------------------------- request
    async def _request(
        self,
        path: str,
        *,
        json_body: Any = None,
        params: Optional[Dict[str, Any]] = None,
        files: Optional[Dict[str, Any]] = None,
        headers: Optional[Dict[str, str]] = None,
        timeout: Optional[float] = None,
    ) -> httpx.Response:
        await self._ensure_token()
        reauthed = False
        attempt = 0
        while True:
            sent_token = self._token
            try:
                response = await self._client().post(
                    path,
                    json=json_body,
                    params=params,
                    files=files,
                    headers=self._auth_headers(headers),
                    timeout=timeout or self.settings.timeout_seconds,
                )
            except NOT_SENT_ERRORS as exc:
                # The request never reached SurePrep, so retrying cannot create duplicates.
                if attempt >= self.settings.max_retries:
                    raise
                delay = 2 ** attempt
                logger.warning("%s network error (%s); retry %d in %ss", path, type(exc).__name__, attempt + 1, delay)
                attempt += 1
                await self._sleep(delay)
                continue

            if response.status_code == 401 and not reauthed:
                reauthed = True
                if self._token != sent_token and self.is_authenticated:
                    continue  # a parallel request already refreshed the token - just retry with it
                logger.warning("%s -> 401; re-authenticating once", path)
                async with self._refresh_lock:
                    if self._token == sent_token:  # nobody refreshed while we waited
                        result = await self.authenticate(force=True)
                        if not result.success:
                            return response
                continue
            if response.status_code in RETRIABLE_HTTP_STATUSES and attempt < self.settings.max_retries:
                delay = 2 ** attempt
                logger.warning("%s -> HTTP %s; retry %d in %ss", path, response.status_code, attempt + 1, delay)
                attempt += 1
                await self._sleep(delay)
                continue
            return response

    async def _safe(self, coro) -> ApiResult:
        try:
            return await coro
        except AuthenticationError as exc:
            return ApiResult(False, error_desc=str(exc))
        except NOT_SENT_ERRORS as exc:
            return ApiResult(False, error_desc=f"Network error (SurePrep unreachable): {type(exc).__name__}: {exc}")
        except httpx.HTTPError as exc:
            # Sent, but no reply (read timeout, dropped connection...). Never retried automatically.
            return ApiResult(
                False,
                error_desc=(f"Network error - no reply from SurePrep ({type(exc).__name__}). The request may have been "
                            "processed: check FileRoom before retrying."),
                outcome_unknown=True,
            )

    # -------------------------------------------------------------- endpoints
    async def create_binder(self, engagement: Dict[str, Any]) -> ApiResult:
        return await self._safe(self._create_binder(engagement))

    async def _create_binder(self, engagement: Dict[str, Any]) -> ApiResult:
        logger.info("CreateBinder locator=%s fields=%s", engagement.get("Locator_No"), sorted(engagement))
        response = await self._request("Binder/CreateBinder", json_body=engagement)
        logger.info("CreateBinder -> HTTP %s", response.status_code)
        if response.status_code != 200:
            code, desc = parse_error(response)
            logger.error("CreateBinder failed: %s", describe(code, desc, response.status_code))
            return ApiResult(False, error_code=code, error_desc=desc, http_status=response.status_code)

        text = response.text.strip().strip('"')
        try:
            data = response.json()
        except ValueError:
            data = text
        if _body_has_error(data):
            code, desc = parse_error(response)
            return ApiResult(False, error_code=code, error_desc=desc, http_status=200)
        binder_id: Any = None
        if isinstance(data, dict):
            binder_id = _ci_get(data, "BinderID", "Binder_Id", "binderId")
        elif isinstance(data, (int, str)):
            binder_id = data
        if binder_id is None or not str(binder_id).strip().isdigit() or int(str(binder_id)) <= 0:
            return ApiResult(False, error_desc=f"Unexpected CreateBinder response: {text[:200]}", http_status=200)
        return ApiResult(True, data=int(str(binder_id)))

    async def upload_document(
        self,
        binder_id: int,
        file_path: Path,
        upload_name: Optional[str] = None,
        options: Optional[Dict[str, Optional[int]]] = None,
        additive_job_id: Optional[str] = None,
    ) -> ApiResult:
        return await self._safe(self._upload_document(binder_id, file_path, upload_name, options, additive_job_id))

    async def _upload_document(self, binder_id, file_path, upload_name, options, additive_job_id) -> ApiResult:
        merged = dict(self.settings.upload_defaults)
        merged.update(options or {})
        # Spelled exactly as each environment's Swagger shows it: Stage binder_id, Prod binder_Id.
        params: Dict[str, Any] = {self.settings.upload_binder_param: int(binder_id)}
        params.update({k: int(v) for k, v in merged.items() if v is not None})
        name = upload_name or file_path.name
        content_type = CONTENT_TYPES.get(file_path.suffix.lower()) or mimetypes.guess_type(name)[0] or "application/octet-stream"
        content = file_path.read_bytes()
        logger.info("UploadBinderDocuments binder=%s file=%s (%d bytes)", binder_id, name, len(content))
        response = await self._request(
            "Binder/UploadBinderDocuments",
            params=params,
            files={"file": (name, content, content_type)},
            headers={"x-additive-jobid": additive_job_id} if additive_job_id else None,
            timeout=self.settings.upload_timeout_seconds,
        )
        logger.info("UploadBinderDocuments -> HTTP %s", response.status_code)
        if response.status_code != 200:
            code, desc = parse_error(response)
            return ApiResult(False, error_code=code, error_desc=desc, http_status=response.status_code)
        try:
            data = response.json()
        except ValueError:
            data = response.text
        if _body_has_error(data):
            code, desc = parse_error(response)
            return ApiResult(False, error_code=code, error_desc=desc, http_status=200)
        return ApiResult(True, data=data)

    async def submit_binder(
        self,
        binder_id: int,
        is_processed_by_additive: Optional[int] = None,
        is_in_house_process: Optional[int] = None,
        additive_job_id: Optional[str] = None,
    ) -> ApiResult:
        return await self._safe(self._submit_binder(binder_id, is_processed_by_additive, is_in_house_process, additive_job_id))

    async def _submit_binder(self, binder_id, is_additive, is_in_house, additive_job_id) -> ApiResult:
        body = {
            "Binder_Id": int(binder_id),
            "IsProcessedByAdditive": int(self.settings.additive_default if is_additive is None else is_additive),
            "IsInHouseProcess": int(self.settings.in_house_default if is_in_house is None else is_in_house),
        }
        logger.info("SubmitBinder %s", body)
        response = await self._request(
            "Binder/SubmitBinder",
            json_body=body,
            headers={"x-additive-jobid": additive_job_id} if additive_job_id else None,
        )
        logger.info("SubmitBinder -> HTTP %s", response.status_code)
        if response.status_code != 200:
            code, desc = parse_error(response)
            return ApiResult(False, error_code=code, error_desc=desc, http_status=response.status_code)
        try:
            data = response.json()
        except ValueError:
            data = response.text
        if _body_has_error(data):
            code, desc = parse_error(response)
            return ApiResult(False, error_code=code, error_desc=desc, http_status=200)
        return ApiResult(True, data=body)

    async def lookup(self, endpoint: str) -> ApiResult:
        """Read-only Lookup call, e.g. 'Lookup/ServiceTypes'. data = the parsed JSON (a list of records)."""
        return await self._safe(self._lookup(endpoint))

    async def _lookup(self, endpoint: str) -> ApiResult:
        logger.info("%s", endpoint)
        response = await self._request(endpoint)
        logger.info("%s -> HTTP %s", endpoint, response.status_code)
        if response.status_code != 200:
            code, desc = parse_error(response)
            return ApiResult(False, error_code=code, error_desc=desc, http_status=response.status_code)
        try:
            data = response.json()
        except ValueError:
            return ApiResult(False, error_desc=f"Unexpected {endpoint} response: {response.text[:200]}", http_status=200)
        if isinstance(data, dict) and _body_has_error(data):
            code, desc = parse_error(response)
            return ApiResult(False, error_code=code, error_desc=desc, http_status=200)
        return ApiResult(True, data=data)

    async def get_status(self, binder_id: int) -> ApiResult:
        """Read-only: current status of a binder. data = {"status": label, "status_id": Id, "date": Date}.

        "status" is SurePrep's Name, or a readable label when SurePrep sends none (see status_label).
        "date" is the time SurePrep answered (API.Proc_GetBinderStatus returns GETDATE()), not when the
        status changed, so it is not shown as "since"."""
        return await self._safe(self._get_status(binder_id))

    async def _get_status(self, binder_id: int) -> ApiResult:
        response = await self._request("Binder/GetStatus", json_body={"Binder_Id": int(binder_id)})
        logger.info("GetStatus %s -> HTTP %s", binder_id, response.status_code)
        if response.status_code != 200:
            code, desc = parse_error(response)
            return ApiResult(False, error_code=code, error_desc=desc, http_status=response.status_code)
        try:
            data = response.json()
        except ValueError:
            return ApiResult(False, error_desc=f"Unexpected GetStatus response: {response.text[:200]}", http_status=200)
        if isinstance(data, list):
            data = data[0] if data and isinstance(data[0], dict) else {}
        if not isinstance(data, dict):
            return ApiResult(False, error_desc=f"Unexpected GetStatus response: {str(data)[:200]}", http_status=200)
        code = _ci_get(data, "error_code", "ErrorCode")
        message = _ci_get(data, "error_message", "ErrorDesc", "Message")
        if code not in (None, "", "0", 0) or (message and _ci_get(data, "Name") in (None, "")):
            return ApiResult(False, error_code=str(code) if code not in (None, "") else None,
                             error_desc=str(message or "GetStatus returned an error"), http_status=200)
        status_id = _ci_get(data, "Id")
        return ApiResult(True, data={"status": status_label(_ci_get(data, "Name"), status_id), "status_id": status_id,
                                     "date": _ci_get(data, "Date")})

    async def launch_review_wizard(self, binder_id: int, email: str) -> ApiResult:
        """POST /V7/RWAPI2.0/LaunchReviewWizard -> data = the Review Wizard URL. The URL is never logged."""
        return await self._safe(self._launch_review_wizard(binder_id, email))

    async def _launch_review_wizard(self, binder_id: int, email: str) -> ApiResult:
        response = await self._request("RWAPI2.0/LaunchReviewWizard", json_body={"Email": email, "BinderID": int(binder_id)})
        logger.info("LaunchReviewWizard binder=%s -> HTTP %s", binder_id, response.status_code)
        if response.status_code != 200:
            code, desc = parse_error(response)
            return ApiResult(False, error_code=code, error_desc=desc, http_status=response.status_code)
        try:
            data = response.json()
        except ValueError:
            return ApiResult(False, error_desc="Unexpected LaunchReviewWizard response (not JSON)", http_status=200)
        if isinstance(data, str):
            data = {"URL": data}
        if not isinstance(data, dict):
            return ApiResult(False, error_desc="Unexpected LaunchReviewWizard response", http_status=200)
        code = _ci_get(data, "ErrorCode", "error_code")
        url = _ci_get(data, "URL", "Url")
        if code not in (None, "", "0", 0) or not url:
            desc = _ci_get(data, "ErrorDesc", "error_message") or "No Review Wizard URL was returned"
            return ApiResult(False, error_code=str(code) if code not in (None, "") else None, error_desc=str(desc), http_status=200)
        return ApiResult(True, data=str(url).strip())

    # ------------------------------------------------- v2.11 read-only binder information
    # Shapes taken from the SurePrep API source (BinderInfoController / BinderController, V7). Bodies are never
    # logged: they can hold client names, staff emails and IP addresses.
    async def _read_json(self, path: str, body: Any, what: str) -> ApiResult:
        response = await self._request(path, json_body=body)
        logger.info("%s -> HTTP %s", what, response.status_code)
        if response.status_code != 200:
            code, desc = parse_error(response)
            return ApiResult(False, error_code=code, error_desc=desc, http_status=response.status_code)
        try:
            data = response.json()
        except ValueError:
            return ApiResult(False, error_desc=f"Unexpected {what} response (not JSON)", http_status=200)
        if _body_has_error(data):
            code, desc = parse_error(response)
            return ApiResult(False, error_code=code, error_desc=desc, http_status=200)
        return ApiResult(True, data=data)

    async def get_binder_details(self, binder_id: int) -> ApiResult:
        """POST /V7/BinderInfo/GetBinderDetails/{binderId} -> BinderDetailsResponseV7 (client, owner, service, template...)."""
        return await self._safe(self._read_json(f"BinderInfo/GetBinderDetails/{int(binder_id)}", None, "GetBinderDetails"))

    async def list_binders(self, tax_year: int, page: int = 1, page_size: int = 500) -> ApiResult:
        """Read-only, v2.16. POST /V7/BinderInfo/GetBinderDetails {TaxYear, ClientID: ["0"]} -> every binder of the domain
        for that tax year (BinderDetailsResponseV7 list, PageSize at most 500)."""
        body = {"TaxYear": int(tax_year), "ClientID": ["0"], "PageNumber": int(page), "PageSize": int(page_size), "BinderType": ""}
        return await self._safe(self._read_json("BinderInfo/GetBinderDetails", body, "GetBinderDetails(list)"))

    async def get_status_with_states(self, binder_id: int) -> ApiResult:
        """POST /V7/Binder/GetBindersStatusWithStates -> {RecordCount, Binderdetail: [{status, Date, States: [...]}]}."""
        body = {"Binder_Id": int(binder_id), "TaxYear": 0, "PageNumber": 1, "PageSize": 10}
        return await self._safe(self._read_json("Binder/GetBindersStatusWithStates", body, "GetBindersStatusWithStates"))

    async def get_audit_log(self, binder_id: int) -> ApiResult:
        """POST /V7/Binder/GetBinderAuditLog -> [{Event, EventDescription, EventTime, LoginUserName, ...}]."""
        return await self._safe(self._read_json("Binder/GetBinderAuditLog", {"Binder_Id": int(binder_id)}, "GetBinderAuditLog"))

    async def get_pending_items(self, tax_year: int, client_id: str) -> ApiResult:
        """POST /V7/BinderInfo/GetBinderPendingItems -> BinderInfoModel (uncleared notes, unreviewed items, open requests).
        SurePrep answers per client + tax year, not per binder."""
        body = {"TaxYear": int(tax_year), "ClientID": str(client_id), "PageNumber": 1, "PageSize": 500}
        return await self._safe(self._read_json("BinderInfo/GetBinderPendingItems", body, "GetBinderPendingItems"))

    # --------------------------------------------------------- v2.12 read-only: Missing Items Report
    async def get_mi_report(self, binder_id: int) -> ApiResult:
        """POST /V7/MIReport/GetReport -> [{Category, Subcategory, Message, TaxSoftwarePath}].
        SurePrep answers error 1138 until the report has been generated (during verification)."""
        return await self._safe(self._read_json("MIReport/GetReport", {"Binder_Id": int(binder_id)}, "GetReport"))

    # --------------------------------------------------------- v2.13: final documents
    async def get_documents(self, binder_id: int) -> ApiResult:
        """Read-only. POST /V7/Binder/GetDocuments {Binder_ID} -> [{DocumentID, DocumentName, DocumentType, Version,
        Size, CreatedDate, ...}]: the finished files SurePrep made (SPbinder PDF, tax return draft, MI report...)."""
        return await self._safe(self._read_json("Binder/GetDocuments", {"Binder_ID": int(binder_id)}, "GetDocuments"))

    async def download_document(self, document_id: str) -> ApiResult:
        """Read-only. POST /V7/Binder/DownloadDocument?documentID=... -> the file.
        data = {"content": bytes, "file_name": str|None, "content_type": str}. Content is never logged.
        Downloading does not take the document out of SurePrep's delivery queue."""
        return await self._safe(self._download_document(document_id))

    async def _download_document(self, document_id: str) -> ApiResult:
        response = await self._request("Binder/DownloadDocument", params={"documentID": str(document_id)},
                                       timeout=max(120.0, float(self.settings.timeout_seconds)))
        logger.info("DownloadDocument -> HTTP %s", response.status_code)
        content_type = response.headers.get("content-type", "")
        if response.status_code != 200 or "json" in content_type.lower():
            code, desc = parse_error(response)
            code = code or response.headers.get("error_code") or None
            desc = response.headers.get("error_message") or desc
            if response.status_code == 200 and not code:
                desc = desc or "SurePrep sent no file"
            return ApiResult(False, error_code=code, error_desc=desc, http_status=response.status_code)
        if not response.content:
            return ApiResult(False, error_desc="SurePrep sent an empty file", http_status=200)
        return ApiResult(True, data={"content": response.content, "content_type": content_type,
                                     "file_name": _disposition_name(response.headers.get("content-disposition", ""))})

    async def download_binder_pbfx(self, binder_id: int, email: str) -> ApiResult:
        """POST /V7/Binder/DownloadBinderPBFX {Binder_Id, Mapped_Id} -> a .pbfx file that opens the binder in the SurePrep
        desktop app. Mapped_Id = the user's own SurePrep login email (active, non-API user of the domain; 1111 otherwise).
        The file works as a one-time sign-in ticket: its content is never logged. data = {"content", "file_name"}."""
        return await self._safe(self._download_binder_pbfx(binder_id, email))

    async def _download_binder_pbfx(self, binder_id: int, email: str) -> ApiResult:
        response = await self._request("Binder/DownloadBinderPBFX", json_body={"Binder_Id": int(binder_id), "Mapped_Id": email})
        logger.info("DownloadBinderPBFX %s -> HTTP %s", binder_id, response.status_code)
        content_type = response.headers.get("content-type", "")
        if response.status_code != 200 or "json" in content_type.lower() or not response.content:
            code, desc = parse_error(response)
            if response.status_code == 401 and not code:
                code, desc = "401", "Not permitted for this binder (it may belong to another domain)"
            if response.status_code == 200 and not code:
                desc = "SurePrep sent no file"
            return ApiResult(False, error_code=code, error_desc=desc, http_status=response.status_code)
        return ApiResult(True, data={"content": response.content,
                                     "file_name": _disposition_name(response.headers.get("content-disposition", ""))})

    # --------------------------------------------------------- v2.15: bulk updates (CHANGE DATA, never retried once sent)
    async def change_binder_status(self, binder_id: int, status_id: int) -> ApiResult:
        """CHANGES DATA: POST /V7/Binder/ChangeBinderStatus {Binder_Id, Status_Id}. Only after SurePrep's verification and
        only to one of the domain's own statuses (1119 otherwise). SurePrep then starts the domain's print workflow."""
        return await self._safe(self._write("Binder/ChangeBinderStatus", {"Binder_Id": int(binder_id), "Status_Id": int(status_id)},
                                            "ChangeBinderStatus", binder_id))

    async def update_owner_member(self, binder_id: int, login_email: str, owner_email: Optional[str] = None,
                                  assign_members: Optional[list] = None, location_id: int = 0) -> ApiResult:
        """CHANGES DATA: POST /V7/Binder/UpdateOwnerMember. AssignMember REPLACES the binder's member list, so callers pass
        the full list they want kept. data = [{ErrorCode, ErrorDesc, FieldName, Message}]; success = no ErrorCode."""
        body: Dict[str, Any] = {"Binder_Id": int(binder_id), "LoginUserEmail": login_email, "LocationID": int(location_id or 0)}
        if owner_email:
            body["OwnerEmail"] = owner_email
        if assign_members is not None:
            body["AssignMember"] = list(assign_members)
        return await self._safe(self._write("Binder/UpdateOwnerMember", body, "UpdateOwnerMember", binder_id, per_field=True))

    async def update_project_id(self, binder_id: int, project_id: str, client_id: str, binder_type: str, tax_year: int) -> ApiResult:
        """CHANGES DATA: POST /V7/Binder/UpdateProjectID (overwrites the binder's project ID / PS project)."""
        body = {"BinderID": int(binder_id), "ProjectID": project_id, "ClientId": client_id, "BinderType": binder_type,
                "TaxYear": int(tax_year)}
        return await self._safe(self._write("Binder/UpdateProjectID", body, "UpdateProjectID", binder_id))

    async def _write(self, path: str, body: Dict[str, Any], what: str, binder_id: int, per_field: bool = False) -> ApiResult:
        response = await self._request(path, json_body=body)
        logger.info("%s %s -> HTTP %s", what, binder_id, response.status_code)
        if response.status_code != 200:
            code, desc = parse_error(response)
            if response.status_code == 401 and not code:
                code, desc = "401", "Not permitted for this binder (it may belong to another domain)"
            return ApiResult(False, error_code=code, error_desc=desc, http_status=response.status_code)
        if not per_field:
            return ApiResult(True, data=None)
        try:
            data = response.json() if response.content else []
        except ValueError:
            data = []
        rows = data if isinstance(data, list) else [data]
        problems = [r for r in rows if isinstance(r, dict) and str(_ci_get(r, "ErrorCode") or "").strip() not in ("", "0")]
        if problems:
            first = problems[0]
            return ApiResult(False, data=rows, error_code=str(_ci_get(first, "ErrorCode")),
                             error_desc="; ".join(f"{_ci_get(p, 'ErrorDesc') or 'error'} ({_ci_get(p, 'FieldName') or '-'})"
                                                  for p in problems), http_status=200)
        return ApiResult(True, data=rows)

    async def print_binder(self, binder_id: int) -> ApiResult:
        """CHANGES DATA: POST /V7/Binder/PrintBinder {BinderID} - SurePrep makes the binder's final files (a print job).
        Allowed only when SurePrep's work is finished (1149 otherwise); counts against the domain's shared daily/hourly
        print limits (1151/1152). Never retried after it was sent."""
        return await self._safe(self._print_binder(binder_id))

    async def _print_binder(self, binder_id: int) -> ApiResult:
        response = await self._request("Binder/PrintBinder", json_body={"BinderID": int(binder_id)})
        logger.info("PrintBinder %s -> HTTP %s", binder_id, response.status_code)
        if response.status_code != 200:
            code, desc = parse_error(response)
            if response.status_code == 401 and not code:
                code, desc = "401", "Not permitted for this binder (it may belong to another domain)"
            return ApiResult(False, error_code=code, error_desc=desc, http_status=response.status_code)
        return ApiResult(True, data=(response.text or "Success").strip().strip('"'))

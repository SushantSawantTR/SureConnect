import json
import os
import sys
from pathlib import Path
from typing import Callable, Dict, List, Optional

import httpx
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

os.environ.pop("SUREPREP_ENV", None)

from config import load_settings  # noqa: E402
from credentials import ClientCredentials  # noqa: E402
from sureprep_client import SurePrepV7Client  # noqa: E402


class FakeSurePrep:
    """In-memory stand-in for the V7 API. Override `routes` per test."""

    def __init__(self) -> None:
        self.requests: List[httpx.Request] = []
        self.next_binder_id = 41900000
        self.routes: Dict[str, Callable[[httpx.Request], httpx.Response]] = {
            "/V7/Authenticate/GetToken": lambda r: httpx.Response(200, json={"token": "tok-123", "tokenExpiry": "2099-01-01T00:00:00.000Z"}),
            "/V7/Binder/CreateBinder": self._create,
            "/V7/Binder/UploadBinderDocuments": lambda r: httpx.Response(200, json=[{"name": "x.pdf", "message": "Uploaded", "size": 10}]),
            "/V7/Binder/SubmitBinder": lambda r: httpx.Response(200, text="200"),
        }

    def _create(self, request: httpx.Request) -> httpx.Response:
        self.next_binder_id += 1
        return httpx.Response(200, json=self.next_binder_id)

    def handler(self, request: httpx.Request) -> httpx.Response:
        self.requests.append(request)
        route = self.routes.get(request.url.path)
        if route is None:
            return httpx.Response(404, json={"Message": "No HTTP resource"})
        return route(request)

    def calls(self, path_suffix: str) -> List[httpx.Request]:
        return [r for r in self.requests if r.url.path.endswith(path_suffix)]

    @staticmethod
    def body(request: httpx.Request):
        return json.loads(request.content)


async def _no_sleep(_seconds: float) -> None:
    return None


@pytest.fixture(autouse=True)
def isolated_data_dir(tmp_path, monkeypatch):
    """Every test gets its own data folder (locks, worker files, history) - never the real one.
    The user's own .env (and any SUREPREP_* variable it already loaded) is ignored, so the tests always run
    against the built-in defaults whatever is configured on this PC."""
    import config
    monkeypatch.setattr(config, "_load_dotenv", lambda path: None)
    for key in [k for k in os.environ if k.startswith("SUREPREP_")]:
        monkeypatch.delenv(key, raising=False)
    monkeypatch.setenv("SUREPREP_DATA_DIR", str(tmp_path / "data"))
    monkeypatch.delenv("SUREPREP_WORKER_DIR", raising=False)
    import credentials
    credentials._SESSION.clear()  # session-only logins never leak between tests
    import domain_rules
    domain_rules.clear_cache()  # cached domain answers never leak between tests


@pytest.fixture
def settings(tmp_path, monkeypatch):
    monkeypatch.setenv("SUREPREP_LOG_DIR", str(tmp_path / "logs"))
    monkeypatch.setenv("SUREPREP_FILE_STABLE_SECONDS", "0")
    s = load_settings()
    s.apply_environment(s.profiles["stage"])  # most tests run against Stage; environment tests switch explicitly
    return s


@pytest.fixture
def fake_api():
    return FakeSurePrep()


@pytest.fixture
def make_client(settings, fake_api):
    def _make(creds: Optional[ClientCredentials] = ClientCredentials("id-1", "secret-1", "test")):
        return SurePrepV7Client(settings, lambda: creds, transport=httpx.MockTransport(fake_api.handler), sleep=_no_sleep)

    return _make

"""v2.16 One-click install pilot: .mcpb build (manifest + files, nothing private), bundled lib path, worker command."""
import importlib.util
import json
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def load_builder():
    spec = importlib.util.spec_from_file_location("build_mcpb", ROOT / "scripts" / "build_mcpb.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def test_build_contains_server_and_manifest_only(tmp_path):
    builder = load_builder()
    assert builder.main(["--build-dir", str(tmp_path / "b"), "--out-dir", str(tmp_path / "d"), "--skip-pip"]) == 0
    [bundle] = list((tmp_path / "d").glob("SurePrep-Binder-Assistant-*.mcpb"))
    names = set(zipfile.ZipFile(bundle).namelist())
    assert "manifest.json" in names and "server/src/mcp_server.py" in names and "server/src/worker.py" in names
    assert "server/scripts/install_worker.ps1" in names and "server/templates/Bulk Binder Creation - V7 template.xlsx" in names
    assert not any(n.endswith(".env") or "/venv/" in n or n.startswith("server/tests") or "__pycache__" in n for n in names)
    manifest = json.loads(zipfile.ZipFile(bundle).read("manifest.json"))
    ver = builder.version()
    assert manifest["manifest_version"] == "0.3" and manifest["version"] == ver and bundle.name.endswith(f"{ver}.mcpb")
    assert manifest["server"]["type"] == "python"
    assert manifest["server"]["mcp_config"]["args"] == ["${__dirname}/server/src/mcp_server.py"]
    assert manifest["server"]["mcp_config"]["env"]["PYTHONPATH"] == "${__dirname}/server/lib"
    py = f"{sys.version_info[0]}.{sys.version_info[1]}"
    assert manifest["compatibility"]["runtimes"]["python"].startswith(f">={py},<")
    assert manifest["compatibility"]["platforms"] == ["win32"]
    # no secrets in the settings form: logins stay in the pop-up + Credential Manager
    assert not any("secret" in k.lower() or "password" in k.lower() for k in manifest["user_config"])
    for key, conf in manifest["user_config"].items():
        assert f"${{user_config.{key}}}" in json.dumps(manifest["server"]["mcp_config"]["env"])


def test_settings_file_location(tmp_path, monkeypatch):
    import config

    root = tmp_path / "ext"
    (root / "lib").mkdir(parents=True)
    monkeypatch.setattr(config, "PROJECT_ROOT", root)
    monkeypatch.setattr(config, "default_data_dir", lambda: tmp_path / "data")
    assert config.is_bundle_install() and config.settings_env_file() == tmp_path / "data" / ".env"
    (root / "venv").mkdir()
    assert not config.is_bundle_install() and config.settings_env_file() == root / ".env"


async def test_worker_command_tool(tmp_path, monkeypatch, fake_api):
    from test_manual_archive import load

    srv = load(tmp_path, monkeypatch, fake_api)
    try:
        reply = (await srv.call_tool("get_worker_install_command", {}))[0].text  # works without an environment
        assert "install_worker.ps1" in reply and "uninstall_worker.ps1" in reply and "-StopOnly" in reply
        assert "folder install" in reply
    finally:
        sys.modules.pop("mcp_server", None)

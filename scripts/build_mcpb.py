#!/usr/bin/env python3
"""
Build the one-click install file (SurePrep-Binder-Assistant-<version>.mcpb) for Claude Desktop - pilot, v2.16.

Run it on a Windows PC with the project venv (so pip uses the same package feed that installed the venv):

    venv\\Scripts\\python scripts\\build_mcpb.py

What it does:
  1. copies the server code, the worker/notification scripts and the Excel templates into build\\mcpb\\server\\
     (never .env, venv, logs, tests or anything with data);
  2. installs requirements.txt into build\\mcpb\\server\\lib with THIS Python - the bundle then needs the same Python
     version (major.minor) on the PC that installs it, which the manifest states;
  3. writes manifest.json from packaging\\manifest.template.json and zips everything into dist\\.

The person installing it double-clicks the .mcpb file (or drags it into Claude Desktop) and fills in the settings form.
Logins still go into the Windows pop-up and Credential Manager. The background worker is installed separately - ask
Claude for the command (get_worker_install_command).
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS = ["install_worker.ps1", "uninstall_worker.ps1", "start_worker.bat", "configure_notifications.py", "store_credentials.py"]
DOCS = ["README.md", "QUICKSTART.md", "CHANGELOG.md", ".env.example", "requirements.txt"]


def version() -> str:
    text = (ROOT / "src" / "mcp_server.py").read_text(encoding="utf-8")
    match = re.search(r'__version__\s*=\s*"([^"]+)"', text)
    if not match:
        raise SystemExit("Could not read __version__ from src/mcp_server.py")
    return match.group(1).split("-")[0]


def manifest(ver: str, py: tuple) -> dict:
    text = (ROOT / "packaging" / "manifest.template.json").read_text(encoding="utf-8")
    text = (text.replace("{{VERSION}}", ver).replace("{{PY}}", f"{py[0]}.{py[1]}")
                .replace("{{PY_NEXT}}", f"{py[0]}.{py[1] + 1}"))
    return json.loads(text)


def stage(build: Path, skip_pip: bool) -> None:
    if build.exists():
        shutil.rmtree(build)
    server = build / "server"
    (server / "src").mkdir(parents=True)
    for src in sorted((ROOT / "src").glob("*.py")):
        shutil.copy2(src, server / "src" / src.name)
    (server / "scripts").mkdir()
    for name in SCRIPTS:
        if (ROOT / "scripts" / name).exists():
            shutil.copy2(ROOT / "scripts" / name, server / "scripts" / name)
    if (ROOT / "templates").is_dir():
        shutil.copytree(ROOT / "templates", server / "templates")
    for name in DOCS:
        if (ROOT / name).exists():
            shutil.copy2(ROOT / name, server / name)
    (server / "lib").mkdir()
    if not skip_pip:
        subprocess.run([sys.executable, "-m", "pip", "install", "--disable-pip-version-check", "--no-compile",
                        "--target", str(server / "lib"), "-r", str(ROOT / "requirements.txt")], check=True)


def pack(build: Path, out: Path) -> Path:
    out.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zf:
        for path in sorted(build.rglob("*")):
            if path.is_file() and "__pycache__" not in path.parts and path.suffix != ".pyc":
                zf.write(path, path.relative_to(build).as_posix())
    return out


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--build-dir", default=str(ROOT / "build" / "mcpb"))
    parser.add_argument("--out-dir", default=str(ROOT / "dist"))
    parser.add_argument("--skip-pip", action="store_true", help="do not install packages (tests only - the bundle will not run)")
    args = parser.parse_args(argv)
    ver = version()
    build = Path(args.build_dir)
    stage(build, args.skip_pip)
    data = manifest(ver, sys.version_info[:2])
    (build / "manifest.json").write_text(json.dumps(data, indent=2), encoding="utf-8")
    out = pack(build, Path(args.out_dir) / f"SurePrep-Binder-Assistant-{ver}.mcpb")
    digest = hashlib.sha256(out.read_bytes()).hexdigest()
    print(f"Built {out} ({out.stat().st_size // 1024} KB) for Python {sys.version_info[0]}.{sys.version_info[1]} on Windows")
    print(f"SHA-256: {digest}")
    print("Install: double-click it, or drag it onto the Claude Desktop window. The PC needs the same Python version.")
    return 0


if __name__ == "__main__":
    sys.exit(main())

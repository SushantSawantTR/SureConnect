"""
Logging shared by the MCP server and the background worker.

Every handler masks bearer tokens, client secrets and SSN-like numbers, so a
log file can be shared for troubleshooting.
"""

from __future__ import annotations

import logging
import re
import sys
from logging.handlers import RotatingFileHandler
from pathlib import Path


class RedactingFilter(logging.Filter):
    PATTERNS = [
        (re.compile(r"(Bearer\s+)[A-Za-z0-9._\-+/=]+", re.I), r"\1***"),
        (re.compile(r'("?(?:token|ClientSecret|client_secret|webhook|password)"?\s*[:=]\s*"?)[^",\s}]+', re.I), r"\1***"),
        (re.compile(r"https://[^\s\"']*(?:webhook|logic\.azure|powerautomate|workflows)[^\s\"']*", re.I), "https://***webhook***"),
        (re.compile(r"\b\d{3}-\d{2}-\d{4}\b"), "***-**-****"),
    ]

    def filter(self, record: logging.LogRecord) -> bool:
        message = record.getMessage()
        for pattern, replacement in self.PATTERNS:
            message = pattern.sub(replacement, message)
        record.msg, record.args = message, None
        return True


def setup_logging(log_dir: Path, file_name: str, level: str = "INFO", stderr: bool = True) -> None:
    """Rotating file log (10 MB x 5) plus optional stderr. stdout is never used (reserved for MCP)."""
    log_dir.mkdir(parents=True, exist_ok=True)
    formatter = logging.Formatter("%(asctime)s - %(name)s - %(levelname)s - %(message)s")
    handlers = [RotatingFileHandler(log_dir / file_name, maxBytes=10 * 1024 * 1024, backupCount=5, encoding="utf-8")]
    if stderr and sys.stderr is not None:  # pythonw.exe has no stderr
        handlers.append(logging.StreamHandler(sys.stderr))
    root = logging.getLogger()
    root.setLevel(level)
    for handler in handlers:
        handler.setFormatter(formatter)
        handler.addFilter(RedactingFilter())
        root.addHandler(handler)
    logging.getLogger("httpx").setLevel(logging.WARNING)

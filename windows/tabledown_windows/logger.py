"""Small file logger for Windows Tabledown diagnostics."""
from __future__ import annotations

import os
from pathlib import Path

from tablemark.logger import MAX_LOG_BYTES, append_log


LOG_PATH = Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData" / "Local")) / "Tabledown" / "Tabledown.log"
BACKUP_LOG_PATH = LOG_PATH.with_name(f"{LOG_PATH.name}.1")


def log(message: str) -> None:
    append_log(LOG_PATH, BACKUP_LOG_PATH, MAX_LOG_BYTES, message)

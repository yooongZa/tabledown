"""Small file logger for Tabledown diagnostics."""
from datetime import datetime
from pathlib import Path


LOG_PATH = Path.home() / "Library" / "Logs" / "Tabledown.log"
MAX_LOG_BYTES = 1_000_000
BACKUP_LOG_PATH = LOG_PATH.with_name(f"{LOG_PATH.name}.1")


def log(message: str) -> None:
    append_log(LOG_PATH, BACKUP_LOG_PATH, MAX_LOG_BYTES, message)


def append_log(path: Path, backup: Path, max_bytes: int, message: str) -> None:
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        if path.exists() and path.stat().st_size >= max_bytes:
            if backup.exists():
                backup.unlink()
            path.replace(backup)
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with path.open("a", encoding="utf-8") as f:
            f.write(f"{timestamp} {message}\n")
    except OSError:
        pass

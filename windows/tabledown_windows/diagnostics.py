"""Local diagnostic reports for Windows."""
from __future__ import annotations

import os
from pathlib import Path

from tablemark.local_diagnostics import LocalDiagnostics, _format_record, scrub
from . import __version__
from .logger import BACKUP_LOG_PATH, LOG_PATH, log


_diagnostics = LocalDiagnostics(LOG_PATH, BACKUP_LOG_PATH, log)
CRASH_PATH = _diagnostics.crash_path
DIAGNOSTICS_PATH = _diagnostics.export_path
install_crash_hooks = _diagnostics.install_crash_hooks
_install_python_hooks = _diagnostics._install_python_hooks


def export_diagnostics() -> Path | None:
    return _diagnostics.export(f"Tabledown {__version__} (Windows)", _os_string)


def reveal(path: Path) -> bool:
    """Open the file's folder in Explorer (no subprocess; Windows-only API)."""
    try:
        os.startfile(str(Path(path).parent))  # type: ignore[attr-defined]  # noqa: S606
        return True
    except Exception as exc:  # noqa: BLE001 - non-Windows host or shell failure
        log(f"reveal failed: {type(exc).__name__}")
        return False


def _os_string() -> str:
    try:
        import platform
        return f"{platform.system()} {platform.version()} ({platform.machine()})"
    except Exception:  # noqa: BLE001
        return "Windows"

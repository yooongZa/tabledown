"""Local diagnostic reports for macOS."""
from __future__ import annotations

from pathlib import Path

from .local_diagnostics import LocalDiagnostics, _format_record, scrub
from . import __version__
from .logger import BACKUP_LOG_PATH, LOG_PATH, log


_diagnostics = LocalDiagnostics(LOG_PATH, BACKUP_LOG_PATH, log)
CRASH_PATH = _diagnostics.crash_path
DIAGNOSTICS_PATH = _diagnostics.export_path
install_crash_hooks = _diagnostics.install_crash_hooks
_install_python_hooks = _diagnostics._install_python_hooks


def export_diagnostics() -> Path | None:
    return _diagnostics.export(f"Tabledown {__version__}", _os_string)


def reveal(path: Path) -> bool:
    """Reveal ``path`` in Finder (sandbox-safe via NSWorkspace, no subprocess)."""
    try:
        from AppKit import NSWorkspace
        from Foundation import NSURL
        NSWorkspace.sharedWorkspace().activateFileViewerSelectingURLs_(
            [NSURL.fileURLWithPath_(str(path))]
        )
        return True
    except Exception as exc:  # noqa: BLE001
        log(f"reveal failed: {type(exc).__name__}")
        return False


def _os_string() -> str:
    try:
        import platform
        return f"macOS {platform.mac_ver()[0]} ({platform.machine()})"
    except Exception:  # noqa: BLE001
        return "macOS"

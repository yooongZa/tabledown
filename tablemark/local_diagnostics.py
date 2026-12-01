"""Crash capture and redacted diagnostic reports for both desktop apps."""
from __future__ import annotations

import faulthandler
import re
import sys
import threading
import traceback
from collections.abc import Callable
from pathlib import Path


def scrub(text: str) -> str:
    """Redact paths and common credential formats before sharing local logs."""
    s = text
    home = str(Path.home())
    if home and home not in ("", ".", "/", "\\"):
        s = s.replace(home, "~")
    # User home directories (POSIX + Windows, any drive letter).
    s = re.sub(r"/Users/[^/\n]+/", "~/", s)
    s = re.sub(r"/Users/[^/\n]+", "~", s)
    s = re.sub(r"/home/[^/\n]+/", "~/", s)
    s = re.sub(r"/home/[^/\n]+", "~", s)
    s = re.sub(r"(?i)[A-Z]:\\Users\\[^\\\n]+", "~", s)
    # Mounted volume / external-drive labels (macOS) and per-user temp dirs.
    s = re.sub(r"/Volumes/[^\"'\n]*", "/Volumes/…", s)
    s = re.sub(r"/private/var/folders/[^\s\"']*", "~tmp", s)
    s = re.sub(r"/var/folders/[^\s\"']*", "~tmp", s)
    # Standalone username token (reverse-DNS ids, dispatch-queue labels, …).
    user = _username()
    if user:
        s = re.sub(r"(?i)\b" + re.escape(user) + r"\b", "<user>", s)
    # Inline URL credentials:  scheme://user:pass@host -> scheme://***@host
    s = re.sub(r"([A-Za-z][A-Za-z0-9+.\-]*://)[^/\s:@]+:[^/\s@]+@", r"\1***@", s)
    # Secrets: bearer tokens (space form — the canonical "Authorization: Bearer
    # <tok>"), keyword=value (incl. underscored keys like aws_secret_access_key),
    # and well-known credential shapes that don't carry a keyword.
    s = re.sub(r"(?i)\bbearer\s+[A-Za-z0-9._\-]{6,}", "Bearer ***", s)
    s = re.sub(r"(?i)[\w.\-]*(?:api[_-]?key|secret|token|password|passwd|pwd|credential)[\w.\-]*\s*[:=]\s*\S+",
               "***", s)
    s = re.sub(r"\b(?:AKIA|ASIA)[0-9A-Z]{12,}", "***", s)                                     # AWS access key id
    s = re.sub(r"\bAIza[0-9A-Za-z_\-]{20,}", "***", s)                                        # Google API key
    s = re.sub(r"\beyJ[A-Za-z0-9_\-]{6,}\.[A-Za-z0-9_\-]{6,}\.[A-Za-z0-9_\-]{4,}", "***", s)  # JWT
    s = re.sub(r"\b(?:sk|pk|ghp|gho|ghs|xox[baprs])[-_][A-Za-z0-9\-]{6,}", "***", s)          # prefixed tokens
    return s


def _username() -> str:
    try:
        import getpass
        return getpass.getuser()
    except Exception:  # noqa: BLE001
        return ""


def _format_record(where: str, exc_type, exc_tb) -> str:
    """Build a payload-free crash record: exception TYPE + stack frames only.

    Deliberately omits the exception message/args (``str(exc_value)``): those can
    carry clipboard/table text or other payload — the same reason the catch sites
    log ``type(exc).__name__`` only. Frame source lines are the app's own CODE,
    not user data; ``scrub`` still anonymizes the file paths."""
    name = getattr(exc_type, "__name__", "error")
    lines = [f"UNCAUGHT [{where}] {name}"]
    for frame in traceback.extract_tb(exc_tb):
        lines.append(f"  {frame.filename}:{frame.lineno} in {frame.name}: {(frame.line or '').strip()}")
    return scrub("\n".join(lines))


def _read_text(path: Path) -> str:
    try:
        return path.read_text(encoding="utf-8", errors="replace")
    except OSError:
        return ""


class LocalDiagnostics:
    def __init__(self, log_path: Path, backup_path: Path, log: Callable[[str], None]):
        self.log_path = log_path
        self.backup_path = backup_path
        self.log = log
        self.crash_path = log_path.with_name("Tabledown.crash")
        self.export_path = log_path.with_name("Tabledown-diagnostics.txt")
        # faulthandler needs an open descriptor for the lifetime of the app.
        self._crash_file = None

    def install_crash_hooks(self) -> None:
        self._install_python_hooks()
        try:
            self.crash_path.parent.mkdir(parents=True, exist_ok=True)
            self._crash_file = self.crash_path.open("a", buffering=1, encoding="utf-8")
            faulthandler.enable(file=self._crash_file, all_threads=True)
        except (OSError, ValueError, RuntimeError) as exc:
            self.log(f"faulthandler setup skipped: {type(exc).__name__}")

    def _install_python_hooks(self) -> None:
        previous = sys.excepthook

        def _hook(exc_type, exc_value, exc_tb):
            self._record("main", exc_type, exc_tb)
            try:
                previous(exc_type, exc_value, exc_tb)  # keep default stderr behavior
            except Exception:  # noqa: BLE001 - a crash hook must never crash
                pass

        sys.excepthook = _hook

        # The clipboard watcher is a daemon thread; sys.excepthook is blind to it.
        if hasattr(threading, "excepthook"):
            def _thread_hook(args):
                self._record(
                    getattr(args.thread, "name", "thread"), args.exc_type, args.exc_traceback
                )
            threading.excepthook = _thread_hook

    def _record(self, where: str, exc_type, exc_tb) -> None:
        try:
            self.log(_format_record(where, exc_type, exc_tb))
        except Exception:  # A failing crash hook must not hide the original failure.
            try:
                self.log(f"UNCAUGHT [{where}] {getattr(exc_type, '__name__', 'error')}")
            except Exception:
                pass

    def export(self, title: str, os_string: Callable[[], str]) -> Path | None:
        """Write a SCRUBBED diagnostics bundle for a bug report; return its path or
        None. Reads only Tabledown's own log + crash file — no clipboard access."""
        try:
            parts = [
                title,
                os_string(),
                "",
                "Best-effort scrubbed: home paths, usernames, volume/drive names, and",
                "obvious secrets are redacted. Crash records hold only error types and",
                "code locations — never the exception message, clipboard, or table data.",
                "",
                "=== recent log ===",
                scrub((_read_text(self.backup_path) + _read_text(self.log_path))[-60000:]),
            ]
            crash = _read_text(self.crash_path)
            if crash.strip():
                parts += ["", "=== native crash dump ===", scrub(crash)[-20000:]]
            self.export_path.write_text("\n".join(parts) + "\n", encoding="utf-8")
            return self.export_path
        except Exception as exc:  # noqa: BLE001
            self.log(f"diagnostics export failed: {type(exc).__name__}")
            return None

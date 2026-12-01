"""MSIX launch-at-login settings. WinRT proxies stay on a private thread."""
import asyncio
from concurrent.futures import Future
import threading

from .logger import log

TASK_ID = "TabledownStartup"  # Must match AppxManifest.xml.
ENABLED_STATES = ("enabled", "enabled_by_policy")

try:
    from winsdk.windows.applicationmodel import StartupTask, StartupTaskState
except Exception:
    StartupTask = StartupTaskState = None

_STATE_NAMES = ("disabled", "disabled_by_user", "disabled_by_policy", *ENABLED_STATES)
_STATES = {getattr(StartupTaskState, name.upper()): name for name in _STATE_NAMES} if StartupTaskState else {}


async def _task_state(enabled):
    task = await StartupTask.get_async(TASK_ID)
    if enabled is not None:
        try:
            if enabled:
                await task.request_enable_async()
            else:
                task.disable()
        except Exception as exc:
            log(f"StartupTask toggle failed: {exc}")
        # The user or an administrator can block a toggle. Report the live state.
        task = await StartupTask.get_async(TASK_ID)
    return _STATES.get(task.state, "disabled")


def _run(enabled=None) -> str | None:
    if StartupTask is None:
        return None
    result = Future()

    def worker():
        try:
            result.set_result(asyncio.run(_task_state(enabled)))
        except BaseException as exc:
            result.set_exception(exc)

    try:
        thread = threading.Thread(target=worker, name="TabledownWinRT", daemon=True)
        thread.start()
        thread.join()
        return result.result()
    except Exception as exc:
        log(f"StartupTask unavailable: {exc}")
        return None


def current_state() -> str | None:
    return _run()


def is_supported() -> bool:
    return current_state() is not None


def is_enabled() -> bool:
    return current_state() in ENABLED_STATES


def set_enabled(enabled: bool) -> str:
    return _run(enabled) or "unavailable"

"""Keep one tray/clipboard watcher per interactive Windows session."""
import ctypes
from ctypes import wintypes

from .logger import log

MUTEX_NAME = r"Local\TabledownSingleInstance"
_ERROR_ALREADY_EXISTS = 183
_held_handle = None  # Keep the named mutex alive until this process exits.


def _create_mutex(name: str):
    try:
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    except (AttributeError, OSError):
        return None, False
    kernel32.CreateMutexW.restype = wintypes.HANDLE
    kernel32.CreateMutexW.argtypes = (wintypes.LPVOID, wintypes.BOOL, wintypes.LPCWSTR)
    handle = kernel32.CreateMutexW(None, False, name)
    return handle, ctypes.get_last_error() == _ERROR_ALREADY_EXISTS


def acquire_single_instance(name: str = MUTEX_NAME) -> bool:
    global _held_handle
    handle, already_existed = _create_mutex(name)
    if already_existed:
        log("another Tabledown instance is already running; exiting")
        return False
    _held_handle = handle
    return True

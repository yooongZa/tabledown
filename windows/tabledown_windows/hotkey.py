"""Register and dispatch a Win32 hotkey on its own message-queue thread."""
import ctypes
import threading
from ctypes import wintypes as win

from .logger import log

MOD_ALT, MOD_CONTROL, MOD_SHIFT, MOD_WIN = 1, 2, 4, 8
MOD_NOREPEAT = 0x4000
VK_E, VK_T, VK_X = ord("E"), ord("T"), ord("X")
_WM_QUIT, _WM_HOTKEY = 0x0012, 0x0312
_HOTKEY_ID = 1  # IDs are local to the registering thread.


def _load_user32():
    try:
        user32 = ctypes.WinDLL("user32", use_last_error=True)
    except (AttributeError, OSError):
        return None
    user32.RegisterHotKey.argtypes = (win.HWND, ctypes.c_int, win.UINT, win.UINT)
    user32.UnregisterHotKey.argtypes = (win.HWND, ctypes.c_int)
    user32.GetMessageW.argtypes = (ctypes.POINTER(win.MSG), win.HWND, win.UINT, win.UINT)
    user32.PostThreadMessageW.argtypes = (win.DWORD, win.UINT, win.WPARAM, win.LPARAM)
    # WinDLL defaults to signed int, the ABI for BOOL (including GetMessageW's -1).
    return user32


class GlobalHotkey:
    def __init__(self, modifiers: int, vk: int, callback):
        self._modifiers = modifiers
        self._vk = vk
        self._callback = callback
        self._user32 = None
        self._thread = None
        self._ready = threading.Event()
        self.registered = False

    def start(self) -> bool:
        if self._thread is not None:
            return self.registered
        self._user32 = _load_user32()
        if self._user32 is None:
            log("global hotkey unavailable (no user32)")
            return False
        self._ready.clear()
        self._thread = threading.Thread(target=self._run, name="TabledownWindowsHotkey", daemon=True)
        self._thread.start()
        self._ready.wait(timeout=2.0)
        return self.registered

    def _register(self, user32) -> bool:
        ok = bool(user32.RegisterHotKey(None, _HOTKEY_ID, self._modifiers, self._vk))
        if not ok:
            log("RegisterHotKey failed (combo busy or unsupported)")
        return ok

    def _run(self) -> None:
        user32 = self._user32
        self.registered = self._register(user32)
        self._ready.set()
        if not self.registered:
            return
        try:
            msg = win.MSG()
            while user32.GetMessageW(ctypes.byref(msg), None, 0, 0) > 0:
                self._handle_message(msg)
        finally:
            try:
                user32.UnregisterHotKey(None, _HOTKEY_ID)
            except Exception as exc:
                log(f"UnregisterHotKey raised: {type(exc).__name__}")
            self.registered = False

    def _handle_message(self, msg) -> None:
        if msg.message == _WM_HOTKEY and int(msg.wParam) == _HOTKEY_ID:
            try:
                self._callback()
            except Exception as exc:
                log(f"hotkey callback raised: {type(exc).__name__}")

    def stop(self) -> None:
        thread = self._thread
        if thread is None:
            return
        if thread.is_alive():
            try:
                self._user32.PostThreadMessageW(thread.native_id, _WM_QUIT, 0, 0)
            except Exception as exc:
                log(f"PostThreadMessageW raised: {type(exc).__name__}")
        thread.join(timeout=2.0)
        if not thread.is_alive():
            self._thread = None

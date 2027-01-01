"""Wait for Win32 clipboard changes on the watcher thread, independent of the tray."""

import ctypes
from ctypes import wintypes
import math

from .logger import log


class ClipboardListener:
    def __init__(self):
        import win32event

        # Auto-reset. A toggle, export completion or quit can arrive before wait().
        self._event = win32event.CreateEvent(None, False, False, None)
        self._hwnd = None
        self._fallback = False

    def wake(self):
        import win32event

        win32event.SetEvent(self._event)

    def _register(self):
        import win32gui

        user32 = ctypes.WinDLL("user32", use_last_error=True)
        user32.AddClipboardFormatListener.argtypes = (wintypes.HWND,)
        user32.RemoveClipboardFormatListener.argtypes = (wintypes.HWND,)
        # The system STATIC class needs no custom Python window procedure.
        hwnd_message = -3
        hwnd = win32gui.CreateWindow("STATIC", "", 0, 0, 0, 0, 0, hwnd_message, 0, 0, None)
        if not user32.AddClipboardFormatListener(hwnd):
            error = ctypes.WinError(ctypes.get_last_error())
            win32gui.DestroyWindow(hwnd)
            raise error
        self._hwnd = hwnd
        self._user32 = user32

    def close(self):
        """Always unregister and destroy the window on the thread that created it."""
        if self._hwnd is not None:
            import win32gui

            self._user32.RemoveClipboardFormatListener(self._hwnd)
            win32gui.DestroyWindow(self._hwnd)
            self._hwnd = None
        self._fallback = False

    def wait(self, enabled, timeout=None):
        import win32con
        import win32event
        import win32gui

        if not enabled:
            self.close()
            win32event.WaitForSingleObject(self._event, win32event.INFINITE)
            return
        if self._hwnd is None and not self._fallback:
            try:
                self._register()
            except (OSError, AttributeError, win32gui.error) as exc:
                log(f"clipboard listener unavailable, polling: {type(exc).__name__}")
                self._fallback = True
            # Recheck the generation after registering, including copies during startup.
            return

        if self._fallback:
            delay = 0.1 if timeout is None else min(timeout, 0.1)
            win32event.WaitForSingleObject(self._event, math.ceil(delay * 1000))
            return

        # WM_CLIPBOARDUPDATE wakes the queue. Only an incomplete clipboard read
        # sets a deadline. The caller checks the generation for every wake-up.
        ms = win32event.INFINITE if timeout is None else math.ceil(timeout * 1000)
        result = win32event.MsgWaitForMultipleObjects((self._event,), False, ms, win32con.QS_ALLINPUT)
        if result == win32event.WAIT_OBJECT_0 + 1:
            win32gui.PumpWaitingMessages()

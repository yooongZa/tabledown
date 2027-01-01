"""A click-through status panel for explicit Excel copies only."""
import ctypes
from ctypes import wintypes
import threading
import time

from .logger import log


class CopyFeedback:
    """One owner per window. Never block a copy on drawing or dismissal."""

    def __init__(self, icon):
        self._icon = icon
        self._lock = threading.Lock()
        self._stop = None
        self._balloon = False

    def remove_notification(self):
        with self._lock:
            if self._stop is not None:
                self._stop.set()
                self._stop = None
            if self._balloon:
                self._balloon = False
                self._icon.remove_notification()

    def notify(self, message, title, *, generation, pending=False):
        from .win_clipboard import clipboard_change_count

        stop = threading.Event()
        with self._lock:
            if self._stop is not None:
                self._stop.set()
            self._stop = stop

        def display():
            def current():
                return not stop.is_set() and clipboard_change_count() == generation

            try:
                if current():
                    _panel(message, title, pending, current)
            except Exception as exc:
                log(f"copy panel unavailable: {type(exc).__name__}")
                # Never open a modal dialog if the platform cannot show feedback.
                with self._lock:
                    if current():
                        try:
                            self._icon.notify(message, title)
                            self._balloon = True
                        except Exception as error:
                            log(f"copy notification unavailable: {type(error).__name__}")

        threading.Thread(target=display, name="CopyFeedback", daemon=True).start()


def _panel(message, title, pending, current):
    """Use system controls for native text, accessibility, and high-contrast colors."""
    import win32api
    import win32con as c
    import win32gui as gui
    import win32event

    monitor = win32api.MonitorFromPoint(win32api.GetCursorPos(), c.MONITOR_DEFAULTTONEAREST)
    left, top, right, _ = win32api.GetMonitorInfo(monitor)["Work"]
    # A layered transparent tool window passes clicks through to the app below.
    style = c.WS_EX_TOOLWINDOW | c.WS_EX_NOACTIVATE | c.WS_EX_LAYERED | c.WS_EX_TRANSPARENT
    window = gui.CreateWindowEx(style, "STATIC", "", c.WS_POPUP | c.WS_BORDER, left, top, 0, 0, 0, 0, 0, None)
    fonts = []
    try:
        user = ctypes.WinDLL("user32")
        dpi = getattr(user, "GetDpiForWindow", None)
        scale = (dpi(wintypes.HWND(window)) or 96) / 96 if dpi else 1

        def px(value):
            return round(value * scale)

        def font(size, weight, family="Segoe UI"):
            spec = gui.LOGFONT()
            spec.lfFaceName, spec.lfHeight, spec.lfWeight = family, -px(size), weight
            handle = gui.CreateFontIndirect(spec)
            fonts.append(handle)
            return handle

        def label(text, face, x, y, w, h, align=c.SS_LEFT):
            flags = c.WS_CHILD | c.WS_VISIBLE | c.SS_NOPREFIX | align
            child = gui.CreateWindowEx(0, "STATIC", text, flags, x, y, w, h, window, 0, 0, None)
            gui.SendMessage(child, c.WM_SETFONT, face, 1)

        family = "Malgun Gothic" if any("가" <= char <= "힣" for char in message) else "Segoe UI"
        normal = font(14, 400, family)
        width = min(px(430), right - left - px(24))
        text_width = width - px(78)
        dc = gui.GetDC(window)
        previous = gui.SelectObject(dc, normal)
        try:
            flags = c.DT_CALCRECT | c.DT_NOPREFIX | c.DT_WORDBREAK
            height, _ = gui.DrawText(dc, message, -1, (0, 0, text_width, 0), flags)
        finally:
            gui.SelectObject(dc, previous)
            gui.ReleaseDC(window, dc)
        height = max(height, px(20)) + px(4)
        total = px(54) + height
        label("", normal, 0, 0, width, total)
        label("…" if pending else "✓", font(28, 600, "Segoe UI Symbol"), px(8), 0, px(43), total,
              c.SS_CENTER | c.SS_CENTERIMAGE)
        label(title, font(16, 600, family), px(57), px(12), text_width, px(23))
        label(message, normal, px(57), px(37), text_width, height)
        gui.SetLayeredWindowAttributes(window, 0, 255, c.LWA_ALPHA)
        if not current():
            return
        frame = wintypes.RECT(0, 0, width, total)
        if not user.AdjustWindowRectEx(ctypes.byref(frame), wintypes.DWORD(c.WS_POPUP | c.WS_BORDER), False, style):
            raise ctypes.WinError()
        gui.SetWindowPos(window, c.HWND_TOPMOST, (left + right - width) // 2, top + px(18),
                         frame.right - frame.left, frame.bottom - frame.top, c.SWP_NOACTIVATE | c.SWP_SHOWWINDOW)
        end = time.monotonic() + 2.6
        while current() and (pending or time.monotonic() < end):
            if gui.PumpWaitingMessages():
                break
            win32event.MsgWaitForMultipleObjects((), False, 50, c.QS_ALLINPUT)
    finally:
        gui.DestroyWindow(window)
        for font_handle in fonts:
            gui.DeleteObject(font_handle)

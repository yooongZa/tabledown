"""Read and update Windows clipboard formats under the OpenClipboard lock."""
from contextlib import contextmanager, nullcontext, suppress
import ctypes
import time
from typing import Iterable

import pywintypes
import win32clipboard
import win32con

from tablemark.web_clipboard import WINDOWS_WEB_CUSTOM_TYPE, with_markdown

from .html_clipboard import CF_HTML_FORMAT_NAME, build_cf_html, extract_cf_html

TABLEDOWN_GENERATED_TYPE = "com.tabledown.generated"
GENERATED_MARKER_VALUE = "Tabledown"
_MARKER_BYTES = GENERATED_MARKER_VALUE.encode("utf-8")
HTML_FORMAT_ID = win32clipboard.RegisterClipboardFormat(CF_HTML_FORMAT_NAME)
GENERATED_FORMAT_ID = win32clipboard.RegisterClipboardFormat(TABLEDOWN_GENERATED_TYPE)
WEB_CUSTOM_FORMAT_ID = win32clipboard.RegisterClipboardFormat(WINDOWS_WEB_CUSTOM_TYPE)
TEXT_FORMATS = {win32con.CF_TEXT, win32con.CF_OEMTEXT, win32con.CF_UNICODETEXT}
DROP_FORMAT_NAME_TO_ID = {
    CF_HTML_FORMAT_NAME: HTML_FORMAT_ID,
    "Bitmap": win32con.CF_BITMAP,
    "DeviceIndependentBitmap": win32con.CF_DIB,
    "DeviceIndependentBitmapV5": win32con.CF_DIBV5,
    "EnhancedMetafile": win32con.CF_ENHMETAFILE,
    "MetafilePict": win32con.CF_METAFILEPICT,
}
BUILTIN_FORMAT_NAMES = {fmt: name for name, fmt in DROP_FORMAT_NAME_TO_ID.items() if fmt != HTML_FORMAT_ID}
BUILTIN_FORMAT_NAMES[win32con.CF_UNICODETEXT] = "Unicode Text"


class ClipboardChangedError(RuntimeError):
    """A newer clipboard generation owns the clipboard."""


class ClipboardReadError(OSError):
    """A native read failed for a clipboard advertising HTML."""


class ClipboardWriteError(OSError):
    """An explicit export could not be verified."""


def clipboard_change_count() -> int:
    return int(ctypes.windll.user32.GetClipboardSequenceNumber())


@contextmanager
def _open_clipboard(expected=None):
    for attempt in range(20):
        try:
            win32clipboard.OpenClipboard(None)
            break
        except pywintypes.error:
            if attempt == 19:
                raise
            time.sleep(0.03)
    try:
        if expected is not None and clipboard_change_count() != expected:
            raise ClipboardChangedError("clipboard_changed")
        yield
    except BaseException:
        # A failed delayed read can also invalidate the thread's clipboard lock.
        with suppress(pywintypes.error):
            win32clipboard.CloseClipboard()
        raise
    else:
        win32clipboard.CloseClipboard()


def read_clipboard() -> dict:
    has_html = False
    try:
        with _open_clipboard():
            result = {"generated": True} if has_generated_marker(opened=True) else {}
            has_html = win32clipboard.IsClipboardFormatAvailable(HTML_FORMAT_ID)
            if has_html:
                if html := extract_cf_html(win32clipboard.GetClipboardData(HTML_FORMAT_ID)):
                    result["html"] = html
            if win32clipboard.IsClipboardFormatAvailable(win32con.CF_UNICODETEXT):
                if text := win32clipboard.GetClipboardData(win32con.CF_UNICODETEXT):
                    result["text"] = str(text)
            return result
    except pywintypes.error as exc:
        if not has_html:
            raise
        raise ClipboardReadError(f"{exc.funcname} (winerror={exc.winerror})") from exc


def _marker_matches(value) -> bool:
    if isinstance(value, bytes):
        encoding = "utf-16" if value.startswith((b"\xff\xfe", b"\xfe\xff")) else "utf-8"
        value = value.decode(encoding, errors="replace")
    return str(value).rstrip("\0") == GENERATED_MARKER_VALUE


def has_generated_marker(opened: bool = False) -> bool:
    with nullcontext() if opened else _open_clipboard():
        if win32clipboard.IsClipboardFormatAvailable(GENERATED_FORMAT_ID):
            with suppress(pywintypes.error, TypeError):
                return _marker_matches(win32clipboard.GetClipboardData(GENERATED_FORMAT_ID))
        return False


def _format_name(fmt: int) -> str:
    if fmt in BUILTIN_FORMAT_NAMES:
        return BUILTIN_FORMAT_NAMES[fmt]
    try:
        return win32clipboard.GetClipboardFormatName(fmt)
    except pywintypes.error:
        return str(fmt)


def write_clipboard(
    text: str | None = None, html: str | None = None, mark_generated: bool = False,
    drop_formats: Iterable[str] | None = None, *, expected_change_count: int | None = None,
    markdown: str | None = None,
) -> None:
    drop = set(drop_formats or ())
    with _open_clipboard(expected_change_count):
        updates = {}
        if text is not None:
            updates[win32con.CF_UNICODETEXT] = text
        if html is not None:
            updates[HTML_FORMAT_ID] = build_cf_html(html)
        if mark_generated:
            updates[GENERATED_FORMAT_ID] = _MARKER_BYTES
        skip = set(updates)
        skip.update(DROP_FORMAT_NAME_TO_ID[name] for name in drop & DROP_FORMAT_NAME_TO_ID.keys())
        if text is not None:
            skip.update(TEXT_FORMATS)

        preserved = {}
        fmt = 0
        while fmt := win32clipboard.EnumClipboardFormats(fmt):
            if fmt in skip or (drop and _format_name(fmt) in drop):
                continue
            with suppress(pywintypes.error, TypeError):
                data = win32clipboard.GetClipboardData(fmt)
                if isinstance(data, (str, bytes)):  # Native handles cannot survive EmptyClipboard.
                    preserved[fmt] = data

        if markdown is not None:
            previous = preserved.get(WEB_CUSTOM_FORMAT_ID)
            if previous is None or isinstance(previous, bytes):
                custom = with_markdown(markdown, previous)
                if custom is not None:
                    preserved.pop(WEB_CUSTOM_FORMAT_ID, None)
                    preserved[WEB_CUSTOM_FORMAT_ID] = custom

        win32clipboard.EmptyClipboard()
        for fmt, data in preserved.items():
            with suppress(pywintypes.error, TypeError):
                win32clipboard.SetClipboardData(fmt, data)
        for fmt, data in updates.items():
            win32clipboard.SetClipboardData(fmt, data)


def write_text_only_clipboard(text: str, *, expected_change_count: int | None = None) -> None:
    """Verify text and marker under the same lock. Never retry after EmptyClipboard."""
    with _open_clipboard(expected_change_count):
        try:
            win32clipboard.EmptyClipboard()
            win32clipboard.SetClipboardData(win32con.CF_UNICODETEXT, text)
            win32clipboard.SetClipboardData(GENERATED_FORMAT_ID, _MARKER_BYTES)
            if win32clipboard.GetClipboardData(win32con.CF_UNICODETEXT) != text:
                raise ClipboardWriteError("clipboard_write_failed")
            if not _marker_matches(win32clipboard.GetClipboardData(GENERATED_FORMAT_ID)):
                raise ClipboardWriteError("clipboard_write_failed")
        except Exception:
            raise ClipboardWriteError("clipboard_write_failed") from None

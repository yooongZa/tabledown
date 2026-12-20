"""Read and update Windows clipboard formats under the OpenClipboard lock."""
from contextlib import contextmanager, nullcontext, suppress
import ctypes
import time
from typing import Iterable

import pywintypes
import win32clipboard
import win32con

from tablemark.converter.clipboard import is_excel_html
from tablemark.web_clipboard import WINDOWS_WEB_CUSTOM_TYPE, with_markdown

from .html_clipboard import CF_HTML_FORMAT_NAME, build_cf_html, extract_cf_html

TABLEDOWN_GENERATED_TYPE = "com.tabledown.generated"
GENERATED_MARKER_VALUE = "Tabledown"
_MARKER_BYTES = GENERATED_MARKER_VALUE.encode("utf-8")
HTML_FORMAT_ID = win32clipboard.RegisterClipboardFormat(CF_HTML_FORMAT_NAME)
GENERATED_FORMAT_ID = win32clipboard.RegisterClipboardFormat(TABLEDOWN_GENERATED_TYPE)
WEB_CUSTOM_FORMAT_ID = win32clipboard.RegisterClipboardFormat(WINDOWS_WEB_CUSTOM_TYPE)
EXCEL_FORMAT_IDS = tuple(win32clipboard.RegisterClipboardFormat(name)
                         for name in ("Biff12", "Biff8", "Biff5", "Biff4", "Biff3", "Biff"))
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
            # Do not materialize delayed Excel data or replace the OLE owner.
            if any(win32clipboard.IsClipboardFormatAvailable(fmt) for fmt in EXCEL_FORMAT_IDS):
                return {"native_excel": True}
            result = {"generated": True} if has_generated_marker(opened=True) else {}
            has_html = win32clipboard.IsClipboardFormatAvailable(HTML_FORMAT_ID)
            if has_html:
                raw = win32clipboard.GetClipboardData(HTML_FORMAT_ID)
                if is_excel_html(raw):
                    return {"native_excel": True}
                if html := extract_cf_html(raw):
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


def _write_export(text: str, extra: dict[int, bytes], expected_change_count: int | None) -> None:
    """Verify all requested formats under the same lock. Never retry after EmptyClipboard."""
    with _open_clipboard(expected_change_count):
        try:
            win32clipboard.EmptyClipboard()
            win32clipboard.SetClipboardData(win32con.CF_UNICODETEXT, text)
            for fmt, payload in extra.items():
                win32clipboard.SetClipboardData(fmt, payload)
            win32clipboard.SetClipboardData(GENERATED_FORMAT_ID, _MARKER_BYTES)
            if win32clipboard.GetClipboardData(win32con.CF_UNICODETEXT) != text:
                raise ClipboardWriteError("clipboard_write_failed")
            for fmt, payload in extra.items():
                # Windows may pad the underlying memory block with zeros.
                actual = win32clipboard.GetClipboardData(fmt)
                if not actual.startswith(payload) or actual[len(payload):].strip(b"\0"):
                    raise ClipboardWriteError("clipboard_write_failed")
            if not _marker_matches(win32clipboard.GetClipboardData(GENERATED_FORMAT_ID)):
                raise ClipboardWriteError("clipboard_write_failed")
        except Exception:
            raise ClipboardWriteError("clipboard_write_failed") from None


def write_text_only_clipboard(text: str, *, expected_change_count: int | None = None) -> None:
    _write_export(text, {}, expected_change_count)


def write_table_clipboard(text: str, html: str, *, expected_change_count: int | None = None) -> None:
    extra = {HTML_FORMAT_ID: build_cf_html(html)}
    if custom := with_markdown(text):
        extra[WEB_CUSTOM_FORMAT_ID] = custom
    _write_export(text, extra, expected_change_count)

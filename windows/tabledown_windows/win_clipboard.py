"""Read and update Windows clipboard formats under the OpenClipboard lock."""
from contextlib import contextmanager, nullcontext, suppress
import ctypes
import time
from typing import Callable, Iterable

import pywintypes
import win32clipboard
import win32con
import win32gui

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
    """Could not open or read the clipboard before making any changes."""


class ClipboardWriteError(OSError):
    """A write failed or required formats could not be verified."""


def clipboard_change_count() -> int:
    return int(ctypes.windll.user32.GetClipboardSequenceNumber())


def _check_cancelled(is_cancelled):
    if is_cancelled is not None and is_cancelled():
        raise ClipboardChangedError("cancelled")


@contextmanager
def _open_clipboard(expected=None, *, writing=False, is_cancelled=None):
    with _clipboard_window(writing, is_cancelled) as owner:
        with _locked_clipboard(owner, expected, writing, is_cancelled):
            yield


@contextmanager
def _clipboard_window(writing, is_cancelled):
    # Two processes using OpenClipboard(NULL) can both succeed. One close
    # then invalidates the other's read (1418). Give every transaction its
    # own HWND on this thread, separate from the clipboard listener.
    _check_cancelled(is_cancelled)
    hwnd_message = -3
    error = ClipboardWriteError if writing else ClipboardReadError
    try:
        owner = win32gui.CreateWindow("STATIC", "", 0, 0, 0, 0, 0, hwnd_message, 0, 0, None)
    except pywintypes.error:
        raise error("clipboard_owner_unavailable") from None
    if not owner:
        raise error("clipboard_owner_unavailable")
    try:
        yield owner
    finally:
        with suppress(pywintypes.error):
            win32gui.DestroyWindow(owner)


@contextmanager
def _locked_clipboard(owner, expected, writing, is_cancelled):
    for attempt in range(20):
        _check_cancelled(is_cancelled)
        try:
            win32clipboard.OpenClipboard(owner)
            break
        except pywintypes.error:
            if attempt == 19:
                if writing:
                    raise ClipboardWriteError("clipboard_open_failed") from None
                raise
            time.sleep(0.03)
    try:
        if expected is not None and clipboard_change_count() != expected:
            raise ClipboardChangedError("clipboard_changed")
        _check_cancelled(is_cancelled)
        yield
    except BaseException:
        # A failed delayed read can also invalidate the thread's clipboard lock.
        with suppress(pywintypes.error):
            win32clipboard.CloseClipboard()
        raise
    else:
        win32clipboard.CloseClipboard()


def read_clipboard() -> dict:
    try:
        with _open_clipboard():
            # Do not materialize delayed Excel data or replace the OLE owner.
            if any(win32clipboard.IsClipboardFormatAvailable(fmt) for fmt in EXCEL_FORMAT_IDS):
                return {"native_excel": True}
            result = {"generated": True} if has_generated_marker(opened=True) else {}
            if win32clipboard.IsClipboardFormatAvailable(HTML_FORMAT_ID):
                raw = _read_html(allow_empty=True)
                if raw and is_excel_html(raw):
                    return {"native_excel": True}
                if raw and (html := extract_cf_html(raw)):
                    result["html"] = html
            if win32clipboard.IsClipboardFormatAvailable(win32con.CF_UNICODETEXT):
                if text := win32clipboard.GetClipboardData(win32con.CF_UNICODETEXT):
                    result["text"] = str(text)
            return result
    except ClipboardReadError:
        raise
    except pywintypes.error as exc:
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


def _read_html(*, allow_empty=False):
    try:
        data = win32clipboard.GetClipboardData(HTML_FORMAT_ID)
    except pywintypes.error as exc:
        raise ClipboardReadError(f"GetClipboardData (winerror={exc.winerror})") from exc
    except TypeError:
        raise ClipboardReadError("clipboard_html_unavailable") from None
    if not isinstance(data, bytes) or (not data and not allow_empty):
        raise ClipboardReadError("clipboard_html_unavailable")
    return data


def _read_text():
    try:
        data = win32clipboard.GetClipboardData(win32con.CF_UNICODETEXT)
    except (pywintypes.error, TypeError):
        raise ClipboardReadError("clipboard_text_unavailable") from None
    if not isinstance(data, str):
        raise ClipboardReadError("clipboard_text_unavailable")
    return data


def _verify(fmt, payload):
    actual = win32clipboard.GetClipboardData(fmt)
    if isinstance(payload, bytes):
        # Windows may pad the underlying memory block with zeros.
        if isinstance(actual, bytes) and actual.startswith(payload) and not actual[len(payload):].strip(b"\0"):
            return
    elif actual == payload:
        return
    raise ClipboardWriteError("clipboard_write_failed")


def write_clipboard(
    text: str | None = None, html: str | None = None, mark_generated: bool = False,
    drop_formats: Iterable[str] | None = None, *, expected_change_count: int | None = None,
    markdown: str | None = None, is_cancelled: Callable[[], bool] | None = None,
) -> None:
    drop = set(drop_formats or ())
    with _open_clipboard(expected_change_count, writing=True, is_cancelled=is_cancelled):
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
        if HTML_FORMAT_ID not in skip and win32clipboard.IsClipboardFormatAvailable(HTML_FORMAT_ID):
            # Fetch delayed HTML before clearing, even if enumeration misses it.
            preserved[HTML_FORMAT_ID] = _read_html()
        if text is None and win32clipboard.IsClipboardFormatAvailable(win32con.CF_UNICODETEXT):
            preserved[win32con.CF_UNICODETEXT] = _read_text()
        fmt = 0
        while fmt := win32clipboard.EnumClipboardFormats(fmt):
            if fmt in skip or fmt in preserved or (drop and _format_name(fmt) in drop):
                continue
            if fmt == HTML_FORMAT_ID:
                preserved[fmt] = _read_html()
                continue
            if fmt == win32con.CF_UNICODETEXT:
                preserved[fmt] = _read_text()
                continue
            with suppress(pywintypes.error, TypeError):
                data = win32clipboard.GetClipboardData(fmt)
                if isinstance(data, (str, bytes)):  # Native handles cannot survive EmptyClipboard.
                    preserved[fmt] = data

        required = set(updates) | {HTML_FORMAT_ID, win32con.CF_UNICODETEXT}
        if markdown is not None:
            previous = preserved.get(WEB_CUSTOM_FORMAT_ID)
            if previous is None or isinstance(previous, bytes):
                custom = with_markdown(markdown, previous)
                if custom is not None:
                    preserved.pop(WEB_CUSTOM_FORMAT_ID, None)
                    preserved[WEB_CUSTOM_FORMAT_ID] = custom
                    required.add(WEB_CUSTOM_FORMAT_ID)

        # No read retries or rollback after EmptyClipboard. If an individual
        # format fails, still offer the others once, including the marker.
        formats = preserved | updates
        _check_cancelled(is_cancelled)
        try:
            win32clipboard.EmptyClipboard()
            failed = False
            for fmt, data in formats.items():
                try:
                    win32clipboard.SetClipboardData(fmt, data)
                except (pywintypes.error, TypeError):
                    failed |= fmt in required
            if failed:
                raise ClipboardWriteError("clipboard_write_failed")
            for fmt in required.intersection(formats):
                _verify(fmt, formats[fmt])
        except Exception:
            raise ClipboardWriteError("clipboard_write_failed") from None


def _write_export(text: str, extra: dict[int, bytes], expected_change_count, is_cancelled) -> int | None:
    """Verify once under the lock. Only confirm a result we still own after close."""
    with _clipboard_window(True, is_cancelled) as owner:
        with _locked_clipboard(owner, expected_change_count, True, is_cancelled):
            try:
                win32clipboard.EmptyClipboard()
                win32clipboard.SetClipboardData(win32con.CF_UNICODETEXT, text)
                for fmt, payload in extra.items():
                    win32clipboard.SetClipboardData(fmt, payload)
                win32clipboard.SetClipboardData(GENERATED_FORMAT_ID, _MARKER_BYTES)
                _verify(win32con.CF_UNICODETEXT, text)
                for fmt, payload in extra.items():
                    _verify(fmt, payload)
                if not _marker_matches(win32clipboard.GetClipboardData(GENERATED_FORMAT_ID)):
                    raise ClipboardWriteError("clipboard_write_failed")
            except Exception:
                raise ClipboardWriteError("clipboard_write_failed") from None
        # Windows can add synthesized text formats (and advance the sequence)
        # on CloseClipboard. Sample *before* checking our unique owner HWND.
        # A later copy is then caught by the panel's own generation check.
        generation = clipboard_change_count()
        with suppress(pywintypes.error):
            if win32clipboard.GetClipboardOwner() == owner:
                return generation
        return None


def write_text_only_clipboard(
    text: str, *, expected_change_count: int | None = None, is_cancelled: Callable[[], bool] | None = None,
) -> int | None:
    return _write_export(text, {}, expected_change_count, is_cancelled)


def write_table_clipboard(
    text: str, html: str, *, expected_change_count: int | None = None, is_cancelled: Callable[[], bool] | None = None,
) -> int | None:
    extra = {HTML_FORMAT_ID: build_cf_html(html)}
    if custom := with_markdown(text):
        extra[WEB_CUSTOM_FORMAT_ID] = custom
    return _write_export(text, extra, expected_change_count, is_cancelled)

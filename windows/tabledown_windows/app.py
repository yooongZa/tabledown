"""Windows tray, clipboard watcher and explicit Excel exports."""
from __future__ import annotations

import ctypes
from contextlib import suppress
from functools import partial
from pathlib import Path
import sys
import threading
import time

from PIL import Image, ImageDraw
import pystray

from tablemark.converter.formula_export import (
    FormulaXmlTooLargeError, formula_copy_notice_key, formula_selection_to_ai_xml, formula_selection_to_xml,
)
from tablemark.converter.table_xml import TableXmlTooLargeError
from tablemark.excel_formula import ExcelFormulaError
from tablemark.excel_table import excel_table_selection_to_markdown

from . import diagnostics, single_instance, startup_task
from .conversion import converted_clipboard
from .excel_formula import excel_window_is_foreground, read_stable_selected_excel_formulas
from .excel_table import read_stable_selected_excel_table, selection_to_xml
from .hotkey import MOD_ALT, MOD_CONTROL, MOD_NOREPEAT, VK_E, VK_T, VK_X, GlobalHotkey
from .i18n import SUPPORTED_LANGUAGES, resolve_language, save_preferred_language, t
from .logger import log
from .settings import load_settings, save_setting
from .win_clipboard import (
    ClipboardChangedError, ClipboardReadError, ClipboardWriteError, clipboard_change_count,
    read_clipboard, write_clipboard, write_table_clipboard, write_text_only_clipboard,
)

WELCOME_SHOWN_KEY = "welcome_shown"
FILL_BLANKS_KEY = "fill_blanks"
_READ_RETRY_DELAYS = (0.1, 0.2, 0.4, 0.8)


def _start_worker(name, target, *, release=None):
    def run():
        try:
            target()
        finally:
            release()

    threading.Thread(target=run if release else target, name="TabledownWindows" + name, daemon=True).start()


class TabledownWindowsApp:
    def __init__(self):
        log("windows app starting")
        self.enabled = True
        self.lang = resolve_language()
        self.fill_blanks = bool(load_settings().get(FILL_BLANKS_KEY, False))
        self._stop_watcher = threading.Event()
        self._last_change_count = clipboard_change_count()
        self._base_icon = None
        self._dialog_lock = threading.Lock()
        self._clipboard_operation_lock = threading.Lock()
        self._formula_export_lock = threading.Lock()
        login_state = startup_task.current_state()
        self.login_supported = login_state is not None
        self.login_enabled = login_state in startup_task.ENABLED_STATES
        self.icon = pystray.Icon("Tabledown", icon=self._icon_image(), title="Tabledown", menu=self._build_menu())
        modifiers = MOD_CONTROL | MOD_ALT | MOD_NOREPEAT
        self._hotkey = GlobalHotkey(modifiers, VK_T, self._toggle_from_hotkey)
        self._formula_hotkey = GlobalHotkey(modifiers, VK_E, self._copy_selected_excel_formulas_from_hotkey)
        self._xml_hotkey = GlobalHotkey(modifiers, VK_X, self._copy_as_xml_from_hotkey)

    def run(self):
        _start_worker("ClipboardWatcher", self._watch_clipboard)
        log("windows clipboard watcher started")
        for name, hotkey in (("global", self._hotkey), ("Excel formula", self._formula_hotkey),
                             ("Excel table", self._xml_hotkey)):
            state = "registered" if hotkey.start() else "not registered"
            log(f"windows {name} hotkey {state}")
        self.icon.run(setup=self._on_ready)

    def quit_app(self, _icon, _item):
        self._stop_watcher.set()
        for hotkey in (self._hotkey, self._formula_hotkey, self._xml_hotkey):
            hotkey.stop()
        self.icon.stop()

    def _build_menu(self):
        def item(name, action, **options):
            return pystray.MenuItem(t("menu." + name, self.lang), action, **options)

        def language(code):
            label = t(f"menu.language.{code}", self.lang) + (" ✓" if code == self.lang else "")
            # pystray accepts exactly two callback arguments.
            return pystray.MenuItem(label, lambda _icon, _item: self._set_language(code))

        items = [
            item("toggle", self.toggle, checked=lambda _: self.enabled),
            item("copy_markdown", self.copy_as_markdown),
            item("copy_xml", self.copy_as_xml),
            item("copy_excel_formulas", self.copy_selected_excel_formulas),
            item("copy_excel_formulas_ai", self.copy_selected_excel_formulas_for_ai),
            pystray.Menu.SEPARATOR,
            item("fill_blanks", self.toggle_fill_blanks, checked=lambda _: self.fill_blanks),
            item("language", pystray.Menu(*map(language, SUPPORTED_LANGUAGES))),
        ]
        if self.login_supported:
            items.append(item("login_item", self.toggle_login_item, checked=lambda _: self.login_enabled))
        return pystray.Menu(*items, item("diagnostics", self.share_diagnostics),
                            item("help", self.show_help), item("quit", self.quit_app))

    def _refresh_menu(self):
        self.icon.menu = self._build_menu()
        with suppress(NotImplementedError):
            self.icon.update_menu()

    def _set_language(self, code):
        if code != self.lang:
            self.lang = code
            save_preferred_language(code)
            log(f"language set to {code}")
            self._refresh_menu()

    def toggle(self, _icon, _item):
        self._set_enabled(not self.enabled, refresh_menu=True)

    def _toggle_from_hotkey(self):
        # Only pystray's message-pump thread may rebuild the menu.
        self._set_enabled(not self.enabled, refresh_menu=False)

    def _set_enabled(self, value, *, refresh_menu):
        if value and not self.enabled:
            self._last_change_count = clipboard_change_count()
        self.enabled = value
        if refresh_menu:
            self._refresh_menu()
        try:
            self.icon.icon = self._icon_image()
        except Exception as exc:
            log(f"tray icon update failed: {exc}")
        log(f"conversion {'enabled' if self.enabled else 'disabled'}")

    def toggle_fill_blanks(self, _icon, _item):
        self.fill_blanks = not self.fill_blanks
        save_setting(FILL_BLANKS_KEY, self.fill_blanks)
        log(f"fill blanks {'enabled' if self.fill_blanks else 'disabled'}")
        self._refresh_menu()

    def toggle_login_item(self, _icon, _item):
        want = not self.login_enabled
        status = startup_task.set_enabled(want)
        self.login_enabled = status in startup_task.ENABLED_STATES
        log(f"login item toggle requested -> {want}, status={status}")
        self._refresh_menu()
        if want and status in ("disabled_by_user", "disabled_by_policy"):
            self._show("login_item.blocked_by_" + status.removeprefix("disabled_by_"))

    def _show(self, key):
        self._show_message_box_async(t(key, self.lang), t("help.title", self.lang))

    def show_help(self, _icon, _item):
        self._show("help.message")

    def _on_ready(self, icon):
        icon.visible = True
        try:
            if not load_settings().get(WELCOME_SHOWN_KEY):
                save_setting(WELCOME_SHOWN_KEY, True)
                message = t("welcome.intro", self.lang) + "\n\n" + t("help.message", self.lang)
                self._show_message_box_async(message, t("welcome.title", self.lang))
        except Exception as exc:
            log(f"welcome failed: {exc}")

    def _show_message_box_async(self, message, title):
        if not self._dialog_lock.acquire(blocking=False):
            return
        try:
            _start_worker("Dialog", partial(self._message_box, message, title), release=self._dialog_lock.release)
        except RuntimeError as exc:
            self._dialog_lock.release()
            log(f"dialog thread failed to start: {exc}")

    @staticmethod
    def _message_box(message, title):
        flags = 0x40 | 0x10000 | 0x40000  # MB_ICONINFORMATION | MB_SETFOREGROUND | MB_TOPMOST
        ctypes.windll.user32.MessageBoxW(None, message, title, flags)

    def share_diagnostics(self, _icon, _item):
        def worker():
            try:
                path = diagnostics.export_diagnostics()
                if path is None:
                    self._show("diagnostics.export_failed")
                else:
                    diagnostics.reveal(path)
            except Exception as exc:
                log(f"share diagnostics failed: {type(exc).__name__}")

        try:
            _start_worker("Diagnostics", worker)
        except RuntimeError as exc:
            log(f"diagnostics thread failed to start: {type(exc).__name__}")

    def _excel_in_front_for_hotkey(self, prefix):
        if excel_window_is_foreground() is not False:
            return True
        log("explicit export shortcut ignored: Excel is not in front")
        self._show(f"{prefix}.error.excel_not_foreground")
        return False

    def _copy_as_xml_from_hotkey(self):
        if self._excel_in_front_for_hotkey("table_export"):
            self.copy_as_xml(None, None)

    def _copy_selected_excel_formulas_from_hotkey(self):
        if self._excel_in_front_for_hotkey("formula_export"):
            self.copy_selected_excel_formulas(None, None)

    def copy_as_markdown(self, _icon, _item):
        self._copy_excel_selection("markdown")

    def copy_as_xml(self, _icon, _item):
        self._copy_excel_selection("table")

    def copy_selected_excel_formulas(self, _icon, _item):
        self._copy_excel_selection("formula")

    def copy_selected_excel_formulas_for_ai(self, _icon, _item):
        self._copy_excel_selection("ai")

    def _copy_excel_selection(self, kind):
        table = kind in ("markdown", "table")
        compact_for_ai = kind == "ai"
        prefix = f"{kind}_export" if table else "formula_export"
        operation = f"excel {kind}" if table else "excel formula"
        fill_blanks = bool(getattr(self, "fill_blanks", False))
        if kind == "markdown":
            serialize = partial(excel_table_selection_to_markdown, fill_blanks=fill_blanks, html_fragment=True)
        elif table:
            serialize = partial(selection_to_xml, fill_blanks=fill_blanks)
        else:
            serialize = formula_selection_to_ai_xml if compact_for_ai else formula_selection_to_xml
        gate = self._formula_export_lock
        if not gate.acquire(blocking=False):
            self._show(f"{prefix}.error.in_progress")
            return

        def failed(code, stage="export failed", reason=None, *, skip_on_quit=False):
            key = f"{prefix}.error.{code}"
            if kind == "markdown" and t(key, self.lang) == key:
                # The two displayed-value exports use the same Excel reader.
                key = f"table_export.error.{code}"
            if t(key, self.lang) == key:
                key, reason = f"{prefix}.error.export_failed", "unknown"
            log(f"{operation} {stage}: {reason or code}")
            if not skip_on_quit or not self._stop_watcher.is_set():
                self._show(key)

        stopped = self._stop_watcher.is_set

        def worker():
            if stopped():
                return
            try:
                if table:
                    result = read_stable_selected_excel_table(
                        is_cancelled=lambda: stopped() or clipboard_change_count() != generation)
                else:
                    result = read_stable_selected_excel_formulas()
            except Exception as exc:
                failed("export_failed", "read failed", type(exc).__name__)
                return
            if not result.ok:
                return failed(result.code, skip_on_quit=True)

            try:
                output = serialize(result.selection)
                if stopped():
                    return
                with self._clipboard_operation_lock:
                    if stopped():
                        return
                    if kind == "markdown":
                        write_table_clipboard(*output, expected_change_count=generation)
                    else:
                        write_text_only_clipboard(output, expected_change_count=generation)
            except ClipboardChangedError:
                return failed("clipboard_changed", "export cancelled")
            except (FormulaXmlTooLargeError, TableXmlTooLargeError):
                return failed("output_too_large")
            except ClipboardWriteError:
                return failed("clipboard_write_failed", "clipboard write failed")
            except ExcelFormulaError as exc:
                return failed(exc.code)
            except Exception as exc:
                return failed("export_failed", "clipboard write failed", type(exc).__name__)

            if stopped():
                return
            log("excel table export succeeded" if table else "excel table-with-formulas export succeeded")
            notice = None if table else formula_copy_notice_key(result.selection)
            if notice is None and compact_for_ai and not table:
                notice = "ai"
            if not stopped():
                self._show(f"{prefix}.success" + (f".{notice}" if notice is not None else ""))

        try:
            # Capture the generation after any in-flight watcher transaction completes.
            stage = "export start failed"
            with self._clipboard_operation_lock:
                generation = clipboard_change_count()
            stage = "worker failed to start"
            _start_worker("ExcelFormulaExport", worker, release=gate.release)
        except Exception as exc:
            gate.release()
            failed("export_failed", stage, type(exc).__name__)

    def _watch_clipboard(self):
        pending = None
        retry_at = 0.0
        while not self._stop_watcher.wait(0.1):
            if not self.enabled or self._formula_export_lock.locked():
                continue
            current = clipboard_change_count()
            if current == self._last_change_count:
                continue
            if current != pending:
                pending = current
                retry_at = 0.0
                delays = iter(_READ_RETRY_DELAYS)
            elif time.monotonic() < retry_at:
                continue
            try:
                if not self._augment_clipboard(current):
                    continue
            except ClipboardReadError as exc:
                delay = next(delays, None)
                if delay is not None:
                    retry_at = time.monotonic() + delay
                    continue
                log(f"clipboard read retries exhausted: {exc}")
            self._last_change_count = current

    def _augment_clipboard(self, expected_generation=None):
        if self._formula_export_lock.locked():
            return False
        try:
            with self._clipboard_operation_lock:
                if self._formula_export_lock.locked():
                    return False
                generation = clipboard_change_count()
                if expected_generation is not None and generation != expected_generation:
                    return False
                updated = converted_clipboard(read_clipboard(), self.fill_blanks)
                if updated is None:
                    return True
                write_clipboard(text=updated.get("text"), html=updated.get("html"), markdown=updated.get("markdown"),
                                drop_formats=updated.get("drop_formats"), mark_generated=True,
                                expected_change_count=generation)
            log("clipboard formats updated")
        except ClipboardReadError:
            raise
        except ClipboardChangedError:
            return False  # Leave this generation pending for the next watcher tick.
        except Exception as exc:
            log(f"clipboard update failed: {type(exc).__name__}")
        return True

    def _icon_image(self):
        if self._base_icon is None:
            size = self._tray_icon_size()
            self._base_icon = self._load_asset_icon(size) or self._draw_fallback_icon(size)
        image = self._base_icon.copy()
        if not self.enabled:
            self._draw_off_slash(image)
        return image

    @staticmethod
    def _tray_icon_size():
        with suppress(Exception):
            size = int(ctypes.windll.user32.GetSystemMetrics(49))  # SM_CXSMICON, DPI-scaled
            if size >= 16:
                return size
        return 64

    @staticmethod
    def _load_asset_icon(size):
        roots = [Path(__file__).resolve().parents[2]]
        if getattr(sys, "frozen", False):
            roots.insert(0, Path(getattr(sys, "_MEIPASS", "")))
        for root in roots:
            with suppress(OSError), Image.open(root / "assets/generated/tablemark_app_1024.png") as icon:
                return icon.convert("RGBA").resize((size, size), Image.LANCZOS)
        return None

    @staticmethod
    def _draw_fallback_icon(size):
        image = Image.new("RGBA", (size, size))
        draw = ImageDraw.Draw(image)

        def scale(points):
            return tuple(round(p * size / 64) for p in points)

        draw.rounded_rectangle(scale((8, 8, 56, 56)), radius=max(2, round(10 * size / 64)), fill=(18, 24, 38, 255))
        for p in (24, 40):
            for line in ((p, 12, p, 52), (12, p, 52, p)):
                draw.line(scale(line), fill=(255, 255, 255, 230), width=max(1, round(3 * size / 64)))
        return image

    @staticmethod
    def _draw_off_slash(image):
        size = image.width
        near = max(1, round(size * 0.08))
        ends = (near, size - near, size - near, near)
        alpha = image.getchannel("A")
        ImageDraw.Draw(alpha).line(ends, fill=0, width=max(3, round(size * 0.22)))
        image.putalpha(alpha)
        ImageDraw.Draw(image).line(ends, fill=(214, 60, 60, 255), width=max(2, round(size * 0.11)))


def main():
    if single_instance.acquire_single_instance():
        diagnostics.install_crash_hooks()
        TabledownWindowsApp().run()


if __name__ == "__main__":
    main()

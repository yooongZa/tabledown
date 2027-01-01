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
    FormulaXmlTooLargeError, formula_copy_notice_key, formula_selection_to_ai_xml,
)
from tablemark.converter.table_xml import TableXmlTooLargeError
from tablemark.excel_formula import ExcelFormulaError
from tablemark.excel_table import excel_table_selection_to_markdown

from . import diagnostics, single_instance, startup_task
from .clipboard_listener import ClipboardListener
from .conversion import converted_clipboard
from .copy_feedback import CopyFeedback
from .excel_formula import excel_window_is_foreground, read_stable_selected_excel_formulas
from .excel_table import read_selected_excel_table, selection_to_xml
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
_COPY_PROGRESS_DELAY = 0.25


def _start_worker(name, target, *, release=None):
    def run():
        try:
            target()
        finally:
            release()

    threading.Thread(target=run if release else target, name="TabledownWindows" + name, daemon=True).start()


class TabledownWindowsApp:
    _copy_notice_visible = False

    def __init__(self):
        log("windows app starting")
        self.enabled = True
        self.lang = resolve_language()
        settings = load_settings()
        self.fill_blanks = bool(settings.get(FILL_BLANKS_KEY, False))
        self._stop_watcher = threading.Event()
        self._listener = ClipboardListener()
        self._watch_lock = threading.Lock()
        self._watch_epoch = 0
        self._last_change_count = clipboard_change_count()
        self._base_icon = None
        self._dialog_lock = threading.Lock()
        self._clipboard_operation_lock = threading.Lock()
        self._formula_export_lock = threading.Lock()
        login_state = startup_task.current_state()
        self.login_supported = login_state is not None
        self.login_enabled = login_state in startup_task.ENABLED_STATES
        self.icon = pystray.Icon("Tabledown", icon=self._icon_image(), title="Tabledown", menu=self._build_menu())
        self._feedback = CopyFeedback(self.icon)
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
        with self._watch_lock:
            self._stop_watcher.set()
            self._watch_epoch += 1
        self._copy_notice()
        self._listener.wake()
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
            item("copy_excel_flow", self.copy_selected_excel_flow),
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
        with self._watch_lock:
            if value != self.enabled:
                if value:
                    self._last_change_count = clipboard_change_count()
                self._watch_epoch += 1
                self.enabled = value
                self._listener.wake()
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

    def _copy_notice(self, key=None, *, generation=None):
        """Serialize panel updates with shutdown. Never activate a window."""
        with self._watch_lock:
            try:
                if key and generation is not None and not self._stop_watcher.is_set():
                    pending = key == "copy.pending"
                    title = "copy.pending_title" if pending else "copy.ready_title"
                    self._feedback.notify(
                        t(key, self.lang), t(title, self.lang), generation=generation, pending=pending,
                    )
                    self._copy_notice_visible = True
                elif self._copy_notice_visible:
                    self._feedback.remove_notification()
                    self._copy_notice_visible = False
            except Exception as exc:
                log(f"copy notification unavailable: {type(exc).__name__}")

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
        if self._stop_watcher.is_set() or not self._dialog_lock.acquire(blocking=False):
            return

        def show_unless_stopping():
            if not self._stop_watcher.is_set():
                self._message_box(message, title)

        try:
            _start_worker("Dialog", show_unless_stopping, release=self._dialog_lock.release)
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
        self._copy_notice()
        self._show(f"{prefix}.error.excel_not_foreground")
        return False

    def _copy_as_xml_from_hotkey(self):
        if self._excel_in_front_for_hotkey("table_export"):
            self.copy_as_xml(None, None)

    def _copy_selected_excel_formulas_from_hotkey(self):
        if self._excel_in_front_for_hotkey("formula_export"):
            self.copy_selected_excel_flow(None, None)

    def copy_as_markdown(self, _icon, _item):
        self._copy_excel_selection("markdown")

    def copy_as_xml(self, _icon, _item):
        self._copy_excel_selection("table")

    def copy_selected_excel_flow(self, _icon, _item):
        self._copy_excel_selection("flow")

    def _copy_excel_selection(self, kind):
        table = kind in ("markdown", "table")
        prefix = f"{kind}_export" if table else "formula_export"
        operation = f"excel {kind}" if table else "excel formula"
        fill_blanks = bool(getattr(self, "fill_blanks", False))
        if kind == "markdown":
            serialize = partial(excel_table_selection_to_markdown, fill_blanks=fill_blanks, html_fragment=True)
        elif table:
            serialize = partial(selection_to_xml, fill_blanks=fill_blanks)
        elif kind == "flow":
            serialize = formula_selection_to_ai_xml
        else:
            raise ValueError("Unknown Excel export")
        gate = self._formula_export_lock
        if not gate.acquire(blocking=False):
            self._show(f"{prefix}.error.in_progress")
            return

        def release():
            gate.release()
            # A clipboard notification may have been consumed while the gate was locked.
            if self.enabled and not self._stop_watcher.is_set():
                self._listener.wake()

        def failed(code, stage="export failed", reason=None):
            self._copy_notice()
            key = f"{prefix}.error.{code}"
            if kind == "markdown" and t(key, self.lang) == key:
                # The two displayed-value exports use the same Excel reader.
                key = f"table_export.error.{code}"
            if t(key, self.lang) == key:
                key, reason = f"{prefix}.error.export_failed", "unknown"
            log(f"{operation} {stage}: {reason or code}")
            if not stopped():
                self._show(key)

        stopped = self._stop_watcher.is_set

        def worker():
            if stopped():
                return

            # Reuse Excel's periodic cancellation checks. No timer can fire
            # after a fast write or publish a stale alert for the next copy.
            pending_at = time.monotonic() + _COPY_PROGRESS_DELAY

            def cancelled():
                nonlocal pending_at
                if stopped() or clipboard_change_count() != generation:
                    return True
                if pending_at is not None and time.monotonic() >= pending_at:
                    pending_at = None
                    self._copy_notice("copy.pending", generation=generation)
                return False

            try:
                if table:
                    result = read_selected_excel_table(is_cancelled=cancelled)
                else:
                    result = read_stable_selected_excel_formulas(include_flow=True, is_cancelled=cancelled)
                if stopped() or clipboard_change_count() != generation:
                    return failed("clipboard_changed", "export cancelled")
            except Exception as exc:
                failed("export_failed", "read failed", type(exc).__name__)
                return
            if not result.ok:
                return failed(result.code)

            try:
                output = serialize(result.selection)
                if stopped():
                    return
                with self._clipboard_operation_lock:
                    if stopped():
                        return
                    if kind == "markdown":
                        written = write_table_clipboard(
                            *output, expected_change_count=generation, is_cancelled=stopped,
                        )
                    else:
                        written = write_text_only_clipboard(
                            output, expected_change_count=generation, is_cancelled=stopped,
                        )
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
            self._copy_notice()
            log("excel table export succeeded" if table else "excel table-with-formulas export succeeded")
            notice = None if table else formula_copy_notice_key(result.selection)
            if stopped():
                return
            if notice is not None:
                self._show(f"{prefix}.success.{notice}")
                return
            # A foreground MessageBox steals Ctrl+V from the destination.
            # Only an ordinary, verified copy uses the nonactivating confirmation.
            self._copy_notice(f"{prefix}.success", generation=written)

        try:
            # Capture the generation after any in-flight watcher transaction completes.
            stage = "export start failed"
            with self._clipboard_operation_lock:
                generation = clipboard_change_count()
            self._copy_notice()  # An earlier successful copy is no longer the pending result.
            stage = "worker failed to start"
            _start_worker("ExcelFormulaExport", worker, release=release)
        except Exception as exc:
            try:
                failed("export_failed", stage, type(exc).__name__)
            finally:
                release()

    def _wait_for_change(self, timeout):
        self._listener.wait(self.enabled, timeout)
        return self._stop_watcher.is_set()

    def _watch_clipboard(self):
        try:
            self._process_clipboard_changes()
        finally:
            self._listener.close()

    def _process_clipboard_changes(self):
        pending = None
        retry_at = 0.0
        timeout = None
        while not self._stop_watcher.is_set() and not self._wait_for_change(timeout):
            timeout = None
            with self._watch_lock:
                if not self.enabled or self._formula_export_lock.locked():
                    continue
                epoch = self._watch_epoch
                current = clipboard_change_count()
                if current == self._last_change_count:
                    continue
            if (epoch, current) != pending:
                pending = (epoch, current)
                delays = iter(_READ_RETRY_DELAYS)
                retry_at = 0.0
            else:
                remaining = retry_at - time.monotonic()
                if remaining > 0:
                    timeout = remaining
                    continue
            try:
                if not self._augment_clipboard(current, epoch):
                    continue
            except ClipboardReadError as exc:
                timeout = next(delays, None)
                if timeout is not None:
                    retry_at = time.monotonic() + timeout
                    continue
                log(f"clipboard read retries exhausted: {exc}")
            with self._watch_lock:
                if epoch == self._watch_epoch:
                    self._last_change_count = current

    def _augment_clipboard(self, expected_generation=None, epoch=None):
        if self._formula_export_lock.locked():
            return False
        try:
            with self._clipboard_operation_lock:
                if self._formula_export_lock.locked() or (epoch is not None and epoch != self._watch_epoch):
                    return False
                generation = clipboard_change_count()
                if expected_generation is not None and generation != expected_generation:
                    return False
                updated = converted_clipboard(read_clipboard(), self.fill_blanks)
                if epoch is not None and epoch != self._watch_epoch:
                    return False
                if updated is None:
                    return True
                write_clipboard(text=updated.get("text"), html=updated.get("html"), markdown=updated.get("markdown"),
                                drop_formats=updated.get("drop_formats"), mark_generated=True,
                                expected_change_count=generation,
                                is_cancelled=lambda: epoch is not None and epoch != self._watch_epoch)
            log("clipboard formats updated")
        except ClipboardReadError:
            raise
        except ClipboardChangedError:
            return False  # Leave this generation pending for the next notification.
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

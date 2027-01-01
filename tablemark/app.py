"""Tabledown - Excel ↔ Markdown table converter for macOS."""
from concurrent.futures import Future
from pathlib import Path
import threading

import rumps
from AppKit import (
    NSApplication, NSApplicationActivationPolicyRegular, NSCommandKeyMask, NSControlKeyMask,
    NSRunningApplication, NSWorkspace,
)
from Foundation import NSRunLoop, NSRunLoopCommonModes, NSTimer
from PyObjCTools import AppHelper

from . import __version__, diagnostics, login_item
from .analysis_progress import CopyProgress
from .clipboard import (
    ClipboardChangedError, ClipboardWriteError, RENDERED_TABLE_TYPES, clipboard_change_count,
    read_clipboard, write_clipboard, write_table_clipboard, write_text_only_clipboard,
)
from .converter.clipboard import convert_clipboard
from .converter.formula_export import (
    MAX_XML_BYTES, FormulaXmlTooLargeError, formula_copy_notice_key, formula_selection_to_ai_xml,
)
from .converter.html_to_md import (
    MultipleTablesError, forward_fill_key_columns, html_table_to_model,
)
from .converter.md_to_tsv import is_markdown_table, markdown_table_to_rows
from .converter.table_xml import TableXmlTooLargeError, is_table_xml, table_xml_to_model
from .excel_formula import EXCEL_UNREACHABLE, ExcelFormulaError, NSAppleScriptExecutor, _excel_executor, excel_is_frontmost
from .excel_table import (
    excel_table_selection_to_markdown, excel_table_selection_to_xml, read_selected_excel_table,
)
from .hotkey import CMD, CONTROL, KEY_COMMA, KEY_T, KEY_X, GlobalHotkeys
from .i18n import SUPPORTED_LANGUAGES, resolve_language, save_preferred_language, t
from .logger import log
from .settings import load_fill_blanks, load_welcome_shown, save_fill_blanks, save_welcome_shown


GITHUB_URL = "https://github.com/yooongZa/tabledown"
_EXPORT_TABLE = "table"
_EXPORT_FLOW = "flow"
_EXPORT_MARKDOWN = "markdown"
_PENDING_PHASE = {
    _EXPORT_FLOW: "copy_pending",
    _EXPORT_TABLE: "xml_pending",
    _EXPORT_MARKDOWN: "markdown_pending",
}
MAX_MARKDOWN_EXPORT_BYTES = MAX_XML_BYTES


def _active_app_before_alert():
    """Remember the user's foreground app, excluding agents and menu extras."""
    try:
        front = NSWorkspace.sharedWorkspace().frontmostApplication()
        if (front is not None and front.activationPolicy() == NSApplicationActivationPolicyRegular
                and front.isActive()):
            return front
    except Exception:  # Foreground detection must never prevent the alert.
        pass
    return None


def _restore_app_after_alert(previous):
    """A menu-bar app can remain active with no visible windows after runModal."""
    try:
        current = NSRunningApplication.currentApplication()
        front = NSWorkspace.sharedWorkspace().frontmostApplication()
        if (front is None or front.processIdentifier() != current.processIdentifier()
                or not current.isActive() or previous.isTerminated() or previous.isHidden()
                or previous.processIdentifier() == current.processIdentifier()):
            return
        app = NSApplication.sharedApplication()
        if app.modalWindow() is not None:
            return
        if (hasattr(app, "yieldActivationToApplication_")
                and hasattr(previous, "activateFromApplication_options_")):
            app.yieldActivationToApplication_(previous)
            previous.activateFromApplication_options_(current, 0)
        else:  # macOS 12 and 13
            previous.activateWithOptions_(0)
    except Exception as exc:
        log(f"alert focus restore failed: {type(exc).__name__}")


def _check_export(stop_event, expected_change_count):
    if stop_event is not None and stop_event.is_set():
        raise ExcelFormulaError("cancelled")
    if clipboard_change_count() != expected_change_count:
        raise ExcelFormulaError("clipboard_changed")


def _start_table_read(check, finish):
    """Read once under the export gate. Only the main queue publishes a result."""
    from Foundation import NSActivityUserInitiatedAllowingIdleSystemSleep, NSOperationQueue, NSProcessInfo
    import objc

    executor = _excel_executor()
    result = Future()

    def read():
        try:
            value = read_selected_excel_table(executor=executor, check_cancelled=check)
        except Exception as exc:
            result.set_exception(exc)
        else:
            result.set_result(value)

    if getattr(executor, "uses_data_requests", False):
        # The approved NSUserAppleScriptTask already services the run loop.
        read()
        finish(result)
        return

    # A private NSAppleScript for this read only. Never move the shared,
    # compiled formula reader off the main thread or run two scripts at once.
    process = NSProcessInfo.processInfo()
    activity = process.beginActivityWithOptions_reason_(
        NSActivityUserInitiatedAllowingIdleSystemSleep, "Copying Excel table",
    )

    def publish():
        try:
            process.endActivity_(activity)
        finally:
            finish(result)

    def worker():
        with objc.autorelease_pool():
            read()
            NSOperationQueue.mainQueue().addOperationWithBlock_(publish)

    try:
        threading.Thread(target=worker, name="TabledownExcelTable", daemon=True).start()
    except Exception:
        process.endActivity_(activity)
        raise


class _ExplicitExportError(RuntimeError):
    """A content-free explicit-export failure safe to map to localized UI."""

    def __init__(self, code: str):
        self.code = code
        super().__init__(code)


class TabledownApp(rumps.App):
    ICON_NAME = "tablemark_menu_40.png"
    ICON_NAME_OFF = "tablemark_menu_40_off.png"
    ICON_NAME_CHECK = "tablemark_menu_40_check.png"

    def __init__(self):
        log("app starting")
        self._clear_stale_status_item_visibility()
        self.enabled = True  # A pause lasts for this session.
        self.fill_blanks = load_fill_blanks()
        super().__init__("Tabledown", icon=self._current_icon_path(), template=True, quit_button=None)
        self.lang = resolve_language()
        log(f"language resolved to {self.lang}")
        self._flash_timer = None
        self._shortcut_timer = None
        self._clipboard_operation_lock = threading.Lock()
        self._explicit_export_lock = threading.Lock()
        self._explicit_export_active = None
        self._copy_progress = CopyProgress()
        self._create_menu()
        # Construct the hidden panel only after rumps starts NSApplication.
        AppHelper.callAfter(self._copy_progress.prepare, self.lang)

        # Carbon callbacks must stay alive until we unregister them.
        self.hotkeys = GlobalHotkeys()
        self.hotkeys.add(KEY_X, CMD | CONTROL, self._copy_as_xml_from_hotkey)
        self.hotkeys.add(KEY_T, CMD | CONTROL, self._toggle_from_hotkey)
        self.hotkeys.add(KEY_COMMA, CONTROL, self._copy_selected_excel_formulas_from_hotkey)
        self.hotkeys.register()
        self._stop_watcher = threading.Event()
        self._watch_condition = threading.Condition()
        self._watch_epoch = 0
        self._last_change_count = clipboard_change_count()
        self._watcher_thread = threading.Thread(
            target=self._watch_clipboard,
            name="TabledownClipboardWatcher",
            daemon=True,
        )
        self._watcher_thread.start()
        log("clipboard watcher started")
        # Prepare bundled code only. No Excel event, data or user script is
        # requested until an explicit command passes its foreground checks.
        try:
            NSAppleScriptExecutor.prepare_builtin()
        except Exception as exc:
            log(f"bundled reader unavailable: {type(exc).__name__}")

        # Show the first-run welcome after the run loop starts.
        self._welcome_timer = None
        if not load_welcome_shown():
            self._welcome_timer = rumps.Timer(self._show_welcome_once, 1.5)
            self._welcome_timer.start()

    def _create_menu(self):
        self._menu_labels = []

        def item(name, callback=None, key=None, modifiers=NSCommandKeyMask | NSControlKeyMask):
            label = f"menu.{name}"
            entry = rumps.MenuItem(t(label, self.lang), callback=callback, key=key)
            self._menu_labels.append((entry, label))
            if key:
                try:
                    entry._menuitem.setKeyEquivalentModifierMask_(modifiers)
                except Exception as exc:
                    log(f"failed to set shortcut modifier mask: {exc}")
            return entry

        self.toggle_item = item("toggle", self.toggle, "t")
        self.toggle_item.state = self.enabled
        self.copy_markdown_item = item("copy_markdown", self.copy_as_markdown)
        self.copy_xml_item = item("copy_xml", self.copy_as_xml, "x")
        self.copy_excel_flow_item = item(
            "copy_excel_flow", self.copy_selected_excel_flow, ",", modifiers=NSControlKeyMask,
        )
        self.fill_blanks_item = item("fill_blanks", self.toggle_fill_blanks)
        self.fill_blanks_item.state = self.fill_blanks
        self.fill_blanks_item._menuitem.setToolTip_(t("menu.fill_blanks_tooltip", self.lang))
        self.language_item = item("language")
        self.language_options = {}
        for code in SUPPORTED_LANGUAGES:
            option = item(f"language.{code}", self._make_language_setter(code))
            option.state = code == self.lang
            self.language_options[code] = option
        self.language_item.update(list(self.language_options.values()))

        self.settings_item = item("settings")
        self.excel_connection_item = item("excel_connection", self.configure_excel)
        settings = [self.fill_blanks_item, self.excel_connection_item, self.language_item]
        self.login_item_supported = login_item.is_supported()
        self.login_item_menu = None
        if self.login_item_supported:
            self.login_item_menu = item("login_item", self.toggle_login_item)
            self.login_item_menu.state = login_item.is_enabled()
            settings.append(self.login_item_menu)
        self.settings_item.update(settings)
        self.diagnostics_item = item("diagnostics", self.share_diagnostics)
        self.help_item = item("help", self.show_help)
        self.quit_item = item("quit", self.quit_app)
        self.menu = [
            self.toggle_item, self.copy_markdown_item, self.copy_xml_item,
            self.copy_excel_flow_item, None,
            self.settings_item, None, self.diagnostics_item, self.help_item, self.quit_item,
        ]
        # AppKit would re-enable every command with a callback when the menu
        # reopens during a trace. Our shared export lock owns all copy commands.
        self.menu._menu.setAutoenablesItems_(False)
        self._update_explicit_export_menu()

    @classmethod
    def _icon_path(cls, name: str):
        module_path = Path(__file__).resolve()
        candidates = [
            module_path.parent.parent / "assets" / "generated" / name,
            module_path.parent / name,
        ]
        candidates.extend(parent / "Resources" / name for parent in module_path.parents)
        return next((str(path) for path in candidates if path.exists()), None)

    def _current_icon_path(self):
        name = self.ICON_NAME if self.enabled else self.ICON_NAME_OFF
        path = self._icon_path(name)
        if path is None and not self.enabled:
            # Off variant missing — fall back to the regular icon so the menu
            # never becomes a bare text title.
            path = self._icon_path(self.ICON_NAME)
        if path is None:
            log("menu icon not found; falling back to title")
        return path

    @staticmethod
    def _clear_stale_status_item_visibility():
        """Remove obsolete autosave flags that hide the status item after an upgrade."""
        try:
            from Foundation import NSUserDefaults
            defaults = NSUserDefaults.standardUserDefaults()
            stale = [
                str(key)
                for key in defaults.dictionaryRepresentation().keys()
                if str(key).startswith("NSStatusItem Visible")
            ]
            for key in stale:
                defaults.removeObjectForKey_(key)
                log(f"removed stale visibility key: {key}")
            if stale:
                defaults.synchronize()
        except Exception as exc:
            log(f"failed to clear stale visibility defaults: {exc}")

    # --- Localization ---

    def _apply_language(self):
        for item, label in self._menu_labels:
            item.title = t(label, self.lang)
        self._update_explicit_export_menu()
        self.fill_blanks_item._menuitem.setToolTip_(t("menu.fill_blanks_tooltip", self.lang))

    def _make_language_setter(self, code: str):
        def _set_language(_sender):
            if self.lang == code:
                return
            self.lang = code
            save_preferred_language(code)
            log(f"language set to {code}")
            self._apply_language()
            self._copy_progress.localize(code)
            for c, item in self.language_options.items():
                item.state = c == code
        return _set_language

    # --- Menu actions ---

    def configure_excel(self, _sender):
        """Open the same approval flow from Settings or the direct connection alert."""
        self._copy_progress.hide_ready()
        if not self._explicit_export_lock.acquire(blocking=False):
            self._safe_alert("Tabledown", t("export.error.in_progress", self.lang))
            return
        previous = _active_app_before_alert()
        try:
            from .excel_connection import choose_reader
            message = choose_reader(self.lang)
            if message == "connection.connected":
                self._show_shortcut(t("connection.status", self.lang), duration=2.5)
                self._flash_icon_success(2.5)
            elif message:
                self._safe_alert(t("connection.title", self.lang), t(message, self.lang))
        except ExcelFormulaError as exc:
            if exc.code in ("automation_denied", "excel_not_running"):
                self._safe_alert(t("connection.title", self.lang), t("table.error." + exc.code, self.lang))
            else:
                self._safe_alert(t("connection.title", self.lang), t("connection.failed", self.lang))
        except Exception:
            self._safe_alert(t("connection.title", self.lang), t("connection.failed", self.lang))
        finally:
            self._explicit_export_lock.release()
            if previous is not None:
                _restore_app_after_alert(previous)

    def toggle(self, _sender):
        with self._watch_condition:
            if not self.enabled:
                # Ignore copies made while paused, even across a rapid off/on.
                self._last_change_count = clipboard_change_count()
            self.enabled = not self.enabled
            self._watch_epoch += 1
            self._watch_condition.notify()
        self.toggle_item.state = self.enabled
        self.icon = self._current_icon_path()
        log(f"conversion {'enabled' if self.enabled else 'disabled'}")

    def toggle_login_item(self, _sender):
        new_state = not login_item.is_enabled()
        login_item.set_enabled(new_state)
        actual = login_item.is_enabled()
        log(f"login item toggle requested -> {new_state}, actual={actual}")
        if self.login_item_menu is not None:
            self.login_item_menu.state = actual

    def toggle_fill_blanks(self, _sender):
        self.fill_blanks = not self.fill_blanks
        self.fill_blanks_item.state = self.fill_blanks
        save_fill_blanks(self.fill_blanks)
        log(f"fill blanks {'enabled' if self.fill_blanks else 'disabled'}")

    def copy_as_xml(self, _sender):
        """Export the current Excel selection with its displayed values and merges."""
        self._start_explicit_export(_EXPORT_TABLE)

    def copy_selected_excel_flow(self, _sender):
        """Copy the selected formulas, direct references and calculation inputs."""
        self._start_explicit_export(_EXPORT_FLOW)

    def _copy_as_xml_from_hotkey(self, _sender):
        self._show_shortcut("⌃⌘X")
        self._start_hotkey_export(_EXPORT_TABLE)

    def _copy_selected_excel_formulas_from_hotkey(self, _sender):
        self._show_shortcut("⌃,")
        self._start_hotkey_export(_EXPORT_FLOW)

    def _toggle_from_hotkey(self, sender):
        self._show_shortcut("⌃⌘T")
        self.toggle(sender)

    def _show_shortcut(self, keys: str, *, duration: float = 1.0) -> None:
        """Briefly show a shortcut or connection status without stealing focus."""
        if self._shortcut_timer is not None:
            self._shortcut_timer.invalidate()
        try:
            self._shortcut_timer = NSTimer.scheduledTimerWithTimeInterval_repeats_block_(
                duration, False, self._end_shortcut_feedback,
            )
            NSRunLoop.mainRunLoop().addTimer_forMode_(self._shortcut_timer, NSRunLoopCommonModes)
            self.title = keys
        except Exception as exc:  # The key still runs its action if the UI is unavailable.
            self._shortcut_timer = None
            log(f"shortcut feedback failed: {type(exc).__name__}")

    def _end_shortcut_feedback(self, timer):
        if timer is self._shortcut_timer:
            self._shortcut_timer = None
            self.title = "…" if self._explicit_export_active is not None else None

    def _start_hotkey_export(self, export_kind: str) -> None:
        """Hotkeys require foreground Excel. Menu commands work from any app."""
        if excel_is_frontmost() is False:
            log("explicit export shortcut ignored: Excel is not frontmost")
            self._alert_explicit_export_error(export_kind, "excel_not_frontmost")
            return
        self._start_explicit_export(export_kind)

    def copy_as_markdown(self, _sender):
        """Copy the selected Excel table with its displayed values and layout."""
        self._start_explicit_export(_EXPORT_MARKDOWN)

    def _start_explicit_export(self, export_kind: str) -> None:
        """Schedule one explicit copy action, or explain that one is already active."""
        if not self._explicit_export_lock.acquire(blocking=False):
            self._safe_alert(
                t("export.error_title", self.lang),
                t("export.error.in_progress", self.lang),
            )
            return

        try:
            # Pause the watcher under the same lock used to capture the generation.
            with self._clipboard_operation_lock:
                self._explicit_export_active = export_kind
                expected_change_count = clipboard_change_count()
            fill_blanks = self.fill_blanks
            self._set_explicit_export_busy(export_kind)
            self._written_generation = None
            if self._flash_timer is not None:
                try:
                    self._flash_timer.invalidate()
                    self._flash_timer = None
                    self.icon = self._current_icon_path()
                except Exception as exc:
                    log(f"clear previous success icon failed: {type(exc).__name__}")
            self._copy_progress.hide()
            self._copy_progress.show(_PENDING_PHASE[export_kind], self.lang)
            AppHelper.callAfter(self._run_explicit_export, export_kind, expected_change_count, fill_blanks)
        except Exception as exc:  # noqa: BLE001 - scheduling failures are UI-safe
            log(f"start explicit XML export failed: {type(exc).__name__}")
            self._finish_explicit_export(export_kind, "error", "execution_failed")

    def _run_explicit_export(self, export_kind: str, expected_change_count: int, fill_blanks: bool) -> None:
        """Keep the gate until the stable snapshot is published or cancelled."""
        def show_analysis(active):
            self._copy_progress.show("analysis" if active else "copy_pending", self.lang)

        def publish(selection=None, error=None, *, table_read=None):
            outcome = "cancelled" if error == "cancelled" else "error"
            error_code = "execution_failed"
            if error is not None:
                # The asynchronous reader can fail before the normal writer
                # runs. Keep the same closed set of content-free diagnostics.
                if isinstance(error, str):
                    error_code = ExcelFormulaError(error).code
                operation = "copy Excel table with formulas" if export_kind == _EXPORT_FLOW else "read Excel table"
                log(f"{operation} failed: {error_code}")
            else:
                try:
                    outcome, error_code = self._perform_explicit_export(
                        export_kind, expected_change_count, fill_blanks, prepared_flow=selection,
                        table_read=table_read,
                    )
                except Exception as exc:  # noqa: BLE001 - gate/UI must always recover
                    log(f"explicit XML export failed: {type(exc).__name__}")
            self._finish_explicit_export(export_kind, outcome, error_code)

        def check():
            _check_export(self._stop_watcher, expected_change_count)

        if export_kind == _EXPORT_FLOW:
            try:
                from .excel_flow import start_batched_read

                check()
                start_batched_read(check, publish, analysis_progress=show_analysis)
            except ExcelFormulaError as exc:
                publish(error=exc.code)
            except Exception as exc:
                log(f"formula flow start failed: {type(exc).__name__}")
                publish(error="execution_failed")
            return
        try:
            check()
            _start_table_read(check, lambda result: publish(table_read=result))
        except ExcelFormulaError as exc:
            publish(error=exc.code)
        except Exception as exc:
            log(f"table read start failed: {type(exc).__name__}")
            publish(error="execution_failed")

    def _perform_explicit_export(
        self,
        export_kind: str,
        expected_change_count: int,
        fill_blanks: bool,
        *,
        prepared_flow=None,
        table_read=None,
    ) -> tuple[str, str | None]:
        """Read Excel and write the requested table format, returning a content-free result."""
        notice_key = None
        output_html = None
        output_name = "Markdown" if export_kind == _EXPORT_MARKDOWN else "XML"
        stop_event = getattr(self, "_stop_watcher", None)
        try:
            if stop_event is not None and stop_event.is_set():
                raise _ExplicitExportError("cancelled")
            if export_kind in (_EXPORT_MARKDOWN, _EXPORT_TABLE):
                def check():
                    _check_export(stop_event, expected_change_count)

                selection = (table_read.result() if table_read is not None
                             else read_selected_excel_table(check_cancelled=check))
                check()
                if export_kind == _EXPORT_MARKDOWN:
                    text, output_html = excel_table_selection_to_markdown(
                        selection, fill_blanks=fill_blanks, max_bytes=MAX_MARKDOWN_EXPORT_BYTES,
                    )
                else:
                    text = excel_table_selection_to_xml(selection, fill_blanks=fill_blanks)
                    if text is None:
                        raise _ExplicitExportError("no_table")
            else:
                if export_kind != _EXPORT_FLOW or prepared_flow is None:
                    raise _ExplicitExportError("execution_failed")
                _check_export(stop_event, expected_change_count)
                text = formula_selection_to_ai_xml(prepared_flow)
                notice_key = formula_copy_notice_key(prepared_flow)

            if stop_event is not None and stop_event.is_set():
                raise _ExplicitExportError("cancelled")

            with self._clipboard_operation_lock:
                if stop_event is not None and stop_event.is_set():
                    raise _ExplicitExportError("cancelled")
                if output_html is None:
                    self._written_generation = write_text_only_clipboard(
                        text, mark_generated=True, expected_change_count=expected_change_count,
                    )
                else:
                    self._written_generation = write_table_clipboard(
                        text, output_html, mark_generated=True, expected_change_count=expected_change_count,
                    )

            if export_kind == _EXPORT_FLOW:
                log("copied selected Excel table with formulas as XML")
            else:
                log(f"copied selected Excel table as {output_name}")
            if notice_key is not None:
                return "notice", notice_key
            return "success", None
        except ClipboardChangedError:
            error_code = "clipboard_changed"
        except ClipboardWriteError:
            error_code = "clipboard_write_failed"
        except (TableXmlTooLargeError, FormulaXmlTooLargeError):
            error_code = "output_too_large"
        except _ExplicitExportError as exc:
            if exc.code == "cancelled":
                return "cancelled", exc.code
            error_code = exc.code
        except ExcelFormulaError as exc:
            error_code = exc.code
        except Exception as exc:  # Never log workbook contents.
            error_code = "execution_failed"
            if export_kind != _EXPORT_FLOW:
                log(f"copy selected Excel table as {output_name} failed: {type(exc).__name__}")
                return "error", error_code

        operation = (
            "copy Excel table with formulas" if export_kind == _EXPORT_FLOW
            else f"copy selected Excel table as {output_name}"
        )
        log(f"{operation} failed: {error_code}")
        return ("cancelled" if error_code == "cancelled" else "error"), error_code

    def _finish_explicit_export(
        self, export_kind: str, outcome: str, error_code: str | None
    ) -> None:
        """Restore menu state and report the verified export on the main thread."""
        try:
            stop_event = getattr(self, "_stop_watcher", None)
            if stop_event is not None and stop_event.is_set():
                self._copy_progress.hide()
                return
            self._set_explicit_export_busy(None)
            if outcome == "success":
                self._copy_progress.show("copy_ready", self.lang, generation=self._written_generation)
            else:
                # Partial results have their own modal notice.
                self._copy_progress.hide()
        finally:
            # A modal alert runs a nested event loop that can start a new export.
            self._explicit_export_lock.release()

        if outcome in {"success", "notice"}:
            # A notification would request a new permission.  Keep the
            # existing permission-free one-second menu icon confirmation.
            self._flash_icon_success()
            if outcome == "notice" and error_code is not None:
                self._safe_alert(
                    t("formula.copy_notice_title", self.lang),
                    t(f"formula.copy_notice.{error_code}", self.lang),
                )
        elif outcome == "error" and error_code is not None:
            self._alert_explicit_export_error(export_kind, error_code)

    def _alert_explicit_export_error(self, export_kind: str, code: str) -> None:
        if code == EXCEL_UNREACHABLE:
            previous = _active_app_before_alert()
            try:
                from .excel_connection import offer_setup
                choice = offer_setup(self.lang)
                if choice is not None:
                    if choice and not self._stop_watcher.is_set():
                        self.configure_excel(None)
                    return
            except Exception as exc:
                # Keep the ordinary error available if we cannot present the action.
                log(f"Excel connection prompt failed: {type(exc).__name__}")
            finally:
                if previous is not None:
                    _restore_app_after_alert(previous)

        prefix = "formula" if export_kind == _EXPORT_FLOW else "table"
        key = f"{prefix}.error.{code}"
        if export_kind == _EXPORT_MARKDOWN:
            markdown_key = f"markdown.error.{code}"
            if t(markdown_key, self.lang) != markdown_key:
                key = markdown_key
        message = t(key, self.lang)
        if message == key:
            message = t(f"{prefix}.error.execution_failed", self.lang)
        self._safe_alert(
            t(f"{prefix}.error_title", self.lang),
            message,
        )

    def _set_explicit_export_busy(self, export_kind: str | None) -> None:
        """Expose progress in both the closed status item and its open menu."""
        self._explicit_export_active = export_kind
        # While the received keys are visible, their timer owns the status title.
        try:
            if self._shortcut_timer is None:
                self.title = "…" if export_kind is not None else None
        except Exception as exc:  # noqa: BLE001 - progress text is best effort
            log(f"explicit XML status title update failed: {type(exc).__name__}")
        self._update_explicit_export_menu()

    def _update_explicit_export_menu(self) -> None:
        """Apply localized normal/busy copy labels without losing active state."""
        active = getattr(self, "_explicit_export_active", None)
        for item, kind, key in (
            (self.copy_markdown_item, _EXPORT_MARKDOWN, "menu.copy_markdown"),
            (self.copy_xml_item, _EXPORT_TABLE, "menu.copy_xml"),
            (self.copy_excel_flow_item, _EXPORT_FLOW, "menu.copy_excel_flow"),
        ):
            item.title = t(key + "_busy" if active == kind else key, self.lang)
            item._menuitem.setToolTip_(t(key + "_tooltip", self.lang))
            try:
                item._menuitem.setEnabled_(active is None)
            except Exception as exc:  # noqa: BLE001 - the export lock still guards every action
                log(f"explicit XML menu state update failed: {type(exc).__name__}")

    def _safe_alert(self, title: str, message: str):
        """rumps.alert that never lets a UI failure propagate into the run loop."""
        self._copy_progress.hide_ready()
        previous = _active_app_before_alert()
        try:
            rumps.alert(title=title, message=message)
        except Exception as exc:  # noqa: BLE001
            log(f"alert failed: {type(exc).__name__}")
        finally:
            if previous is not None:
                _restore_app_after_alert(previous)

    # --- Success flash ---

    def _flash_icon_success(self, duration: float = 1.0):
        """Show the success icon briefly. Call on the main run loop."""
        if self._explicit_export_active is not None:
            return  # Ignore a watcher flash queued before an explicit copy.
        path = self._icon_path(self.ICON_NAME_CHECK)
        if path is None:
            return
        if self._flash_timer is not None:
            self._flash_timer.invalidate()
        self.icon = path
        self._flash_timer = NSTimer.scheduledTimerWithTimeInterval_repeats_block_(
            duration, False, self._end_icon_flash,
        )
        NSRunLoop.mainRunLoop().addTimer_forMode_(self._flash_timer, NSRunLoopCommonModes)

    def _end_icon_flash(self, timer):
        if timer is self._flash_timer:
            self._flash_timer = None
            self.icon = self._current_icon_path()

    @staticmethod
    def _clipboard_table_model(content, fill_blanks=False):
        """Read the legacy HTML, XML or Markdown model, in that order."""
        html = content.get("html", "")
        text = content.get("text", "")
        model = None
        if html and "<table" in html.lower():
            try:
                # Merge-aware: forward-fills rowspan, skips a full-width title
                # row, and keeps multi-level headers — see html_table_to_model.
                model = html_table_to_model(html)
            except MultipleTablesError:
                raise
            except ValueError:
                model = None
        if model is None and text and is_table_xml(text):
            try:
                model = table_xml_to_model(text)
            except ValueError:
                model = None
        if model is None and text and is_markdown_table(text, strict=False):
            try:
                rows = markdown_table_to_rows(text)
                model = ([rows[0]], rows[1:])
            except (ValueError, IndexError):
                model = None
        if model is None:
            return None
        header_levels, data_rows = model
        if not data_rows:
            return None
        if fill_blanks:
            # forward_fill operates on flat rows (header at [0], never filled);
            # pass the deepest header level as the placeholder, take data back.
            data_rows = forward_fill_key_columns([header_levels[-1]] + data_rows)[1:]
        return header_levels, data_rows

    def show_help(self, _):
        """Show usage and version. NSAlert returns -1 for the GitHub button."""
        try:
            response = rumps.alert(
                title=f"Tabledown v{__version__}",
                message=t("help.message", self.lang),
                other=t("help.open_github", self.lang),
            )
        except Exception as exc:  # noqa: BLE001
            log(f"help alert failed: {exc}")
            return
        if response == -1:
            self._open_github()

    def share_diagnostics(self, _sender):
        """Reveal the scrubbed report in Finder when export succeeds."""
        path = diagnostics.export_diagnostics()
        if path is None:
            self._safe_alert(
                t("table.error_title", self.lang),
                t("diagnostics.export_failed", self.lang),
            )
            return
        diagnostics.reveal(path)

    @staticmethod
    def _open_url(url):
        """Open a URL in the default browser (sandbox-safe via NSWorkspace, no subprocess)."""
        if not url:
            return
        try:
            from AppKit import NSWorkspace
            from Foundation import NSURL
            NSWorkspace.sharedWorkspace().openURL_(NSURL.URLWithString_(url))
        except Exception as exc:  # noqa: BLE001
            log(f"opening URL failed: {exc}")

    @classmethod
    def _open_github(cls):
        """Open the project page (sandbox-safe via NSWorkspace, no subprocess)."""
        cls._open_url(GITHUB_URL)

    def _show_welcome_once(self, timer):
        """Mark the welcome as shown before opening the first-run alert."""
        timer.stop()
        save_welcome_shown(True)
        self._safe_alert(
            t("welcome.title", self.lang),
            t("welcome.intro", self.lang) + "\n\n" + t("help.message", self.lang),
        )

    def quit_app(self, _):
        with self._watch_condition:
            self._stop_watcher.set()
            self._watch_epoch += 1
            self._watch_condition.notify()
        self._copy_progress.hide()
        if getattr(self, "hotkeys", None) is not None:
            self.hotkeys.unregister()
        rumps.quit_application()

    # --- Clipboard watcher ---

    def _watch_clipboard(self):
        while True:
            with self._watch_condition:
                if self._stop_watcher.is_set():
                    return
                if not self.enabled:
                    self._watch_condition.wait()
                    continue
                if self._watch_condition.wait(0.1) or not self.enabled or self._stop_watcher.is_set():
                    continue  # A toggle or quit interrupted the timer.
                epoch = self._watch_epoch
            if self._explicit_export_active is not None:
                continue
            current = clipboard_change_count()
            if current != self._last_change_count and self._augment_clipboard(epoch):
                with self._watch_condition:
                    if epoch == self._watch_epoch:
                        self._last_change_count = current

    def _augment_clipboard(self, epoch=None):
        if getattr(self, "_explicit_export_active", None) is not None:
            return False
        try:
            with self._clipboard_operation_lock:
                # Recheck after acquiring the transaction lock to close the
                # race where an export starts after the outer watcher check.
                if getattr(self, "_explicit_export_active", None) is not None:
                    return False
                if epoch is not None and epoch != self._watch_epoch:
                    return False
                source_change_count = clipboard_change_count()
                updated = self._converted_clipboard(read_clipboard())
                if epoch is not None and epoch != self._watch_epoch:
                    return False
                if updated is None:
                    return True

                write_clipboard(
                    **updated, mark_generated=True, expected_change_count=source_change_count,
                    is_cancelled=lambda: epoch is not None and epoch != self._watch_epoch,
                )
            log("clipboard formats updated")
            # The watcher runs off the main thread. UI updates belong on the main run loop.
            AppHelper.callAfter(self._flash_icon_success, 0.5)
            return True
        except ClipboardChangedError:
            # A newer external copy arrived while this generation was being
            # converted. Leave it untouched and let the next tick process it.
            return False
        except Exception as e:
            # Type only — this processes clipboard content and exc messages can
            # carry table data we must never write to the shareable log.
            log(f"clipboard update failed: {type(e).__name__}")
            return True

    def _converted_clipboard(self, content):
        # macOS converts Excel tables even though rewriting the pasteboard can
        # end Excel's native copy/cut operation. Windows keeps the default guard.
        return convert_clipboard(
            content, bool(getattr(self, "fill_blanks", False)),
            drop_key="drop_types", rendered_formats=RENDERED_TABLE_TYPES, log=log, protect_excel=False,
        )


def main():
    # Capture failures that otherwise vanish (watcher-thread exceptions, native
    # faults) into the local log — purely local, nothing is transmitted.
    diagnostics.install_crash_hooks()
    TabledownApp().run()


if __name__ == "__main__":
    main()

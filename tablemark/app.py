"""Tabledown - Excel ↔ Markdown table converter for macOS."""
from pathlib import Path
import threading
import time

import rumps
from Foundation import NSTimer
from PyObjCTools import AppHelper

from . import __version__, diagnostics, login_item
from .clipboard import (
    ClipboardChangedError, ClipboardWriteError, RENDERED_TABLE_TYPES, clipboard_change_count,
    read_clipboard, write_clipboard, write_table_clipboard, write_text_only_clipboard,
)
from .converter.clipboard import convert_clipboard, markdown_paste_block as _markdown_paste_block
from .converter.formula_export import (
    MAX_XML_BYTES, FormulaXmlTooLargeError, formula_copy_notice_key, formula_selection_to_ai_xml,
)
from .converter.html_to_md import (
    MultipleTablesError, forward_fill_key_columns, html_table_to_markdown, html_table_to_model,
)
from .converter.md_to_tsv import is_markdown_table, markdown_table_to_rows
from .converter.table_xml import TableXmlTooLargeError, is_table_xml, table_xml_to_model
from .excel_formula import ExcelFormulaError, excel_is_frontmost, read_stable_selected_excel_formulas
from .excel_table import excel_table_selection_to_html, excel_table_selection_to_xml, read_stable_selected_excel_table
from .hotkey import CMD, CONTROL, KEY_E, KEY_T, KEY_X, GlobalHotkeys
from .i18n import SUPPORTED_LANGUAGES, resolve_language, save_preferred_language, t
from .logger import log
from .settings import load_fill_blanks, load_welcome_shown, save_fill_blanks, save_welcome_shown


GITHUB_URL = "https://github.com/yooongZa/tabledown"
_EXPORT_TABLE = "table"
_EXPORT_FORMULAS = "formulas"
_EXPORT_MARKDOWN = "markdown"
MAX_MARKDOWN_EXPORT_BYTES = MAX_XML_BYTES


class _ExplicitExportError(RuntimeError):
    """A content-free explicit-export failure safe to map to localized UI."""

    def __init__(self, code: str):
        self.code = code
        super().__init__(code)


def _selected_markdown(selection, fill_blanks):
    """Prepare text and Excel HTML within the combined clipboard budget."""
    table = excel_table_selection_to_html(selection)
    markdown = _markdown_paste_block(html_table_to_markdown(
        table, fill_merged_headers=fill_blanks, preserve_layout=True,
    ))
    prefix = '<html><head><meta charset="utf-8"><style>td{white-space:pre-wrap}</style></head><body>'
    suffix = '</body></html>'
    text_bytes = len(markdown.encode("utf-8"))
    budget = MAX_MARKDOWN_EXPORT_BYTES - text_bytes - len(prefix) - len(suffix)
    html = prefix + excel_table_selection_to_html(
        selection, for_excel_paste=True, max_output_bytes=budget,
    ) + suffix
    if text_bytes + len(html.encode("utf-8")) > MAX_MARKDOWN_EXPORT_BYTES:
        raise _ExplicitExportError("output_too_large")
    return markdown, html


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
        self._create_menu()

        # Carbon callbacks must stay alive until we unregister them.
        self.hotkeys = GlobalHotkeys()
        self.hotkeys.add(KEY_X, CMD | CONTROL, self._copy_as_xml_from_hotkey)
        self.hotkeys.add(KEY_T, CMD | CONTROL, self._toggle_from_hotkey)
        self.hotkeys.add(KEY_E, CMD | CONTROL, self._copy_selected_excel_formulas_from_hotkey)
        self.hotkeys.register()
        self._stop_watcher = threading.Event()
        self._last_change_count = clipboard_change_count()
        self._watcher_thread = threading.Thread(
            target=self._watch_clipboard,
            name="TabledownClipboardWatcher",
            daemon=True,
        )
        self._watcher_thread.start()
        log("clipboard watcher started")

        # Show the first-run welcome after the run loop starts.
        self._welcome_timer = None
        if not load_welcome_shown():
            self._welcome_timer = rumps.Timer(self._show_welcome_once, 1.5)
            self._welcome_timer.start()

    def _create_menu(self):
        self._menu_labels = []

        def item(name, callback=None, key=None):
            label = f"menu.{name}"
            entry = rumps.MenuItem(t(label, self.lang), callback=callback, key=key)
            self._menu_labels.append((entry, label))
            if key:
                self._show_cmd_ctrl_shortcut(entry)
            return entry

        self.toggle_item = item("toggle", self.toggle, "t")
        self.toggle_item.state = self.enabled
        self.copy_xml_item = item("copy_xml", self.copy_as_xml, "x")
        self.copy_excel_formulas_item = item("copy_excel_formulas", self.copy_selected_excel_formulas, "e")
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
        settings = [self.fill_blanks_item, self.language_item]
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
            self.toggle_item, self.copy_xml_item, self.copy_excel_formulas_item, None,
            self.settings_item, None, self.diagnostics_item, self.help_item, self.quit_item,
        ]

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

    @staticmethod
    def _show_cmd_ctrl_shortcut(item):
        """Match the displayed key equivalent to the global Carbon shortcut."""
        try:
            from AppKit import NSCommandKeyMask, NSControlKeyMask
            item._menuitem.setKeyEquivalentModifierMask_(
                NSCommandKeyMask | NSControlKeyMask
            )
        except Exception as exc:  # noqa: BLE001
            log(f"failed to set shortcut modifier mask: {exc}")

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
            for c, item in self.language_options.items():
                item.state = c == code
        return _set_language

    # --- Menu actions ---

    def toggle(self, _sender):
        if not self.enabled:
            # Copies made while paused are not converted on resume — only new
            # copies are, as after a fresh launch. Record the generation before
            # flipping so the watcher never sees enabled with a stale count.
            self._last_change_count = clipboard_change_count()
        self.enabled = not self.enabled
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

    def copy_selected_excel_formulas(self, _sender):
        """Schedule a values/formulas/references XML export."""
        self._start_explicit_export(_EXPORT_FORMULAS)

    def _copy_as_xml_from_hotkey(self, _sender):
        self._show_shortcut("⌃⌘X")
        self._start_hotkey_export(_EXPORT_TABLE)

    def _copy_selected_excel_formulas_from_hotkey(self, _sender):
        self._show_shortcut("⌃⌘E")
        self._start_hotkey_export(_EXPORT_FORMULAS)

    def _toggle_from_hotkey(self, sender):
        self._show_shortcut("⌃⌘T")
        self.toggle(sender)

    def _show_shortcut(self, keys: str) -> None:
        """Keep the received keys visible even if the action finishes immediately."""
        if self._shortcut_timer is not None:
            self._shortcut_timer.invalidate()
        try:
            self._shortcut_timer = NSTimer.scheduledTimerWithTimeInterval_repeats_block_(
                1.0, False, self._end_shortcut_feedback,
            )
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
            AppHelper.callAfter(self._run_explicit_export, export_kind, expected_change_count, fill_blanks)
        except Exception as exc:  # noqa: BLE001 - scheduling failures are UI-safe
            self._explicit_export_lock.release()
            self._set_explicit_export_busy(None)
            log(f"start explicit XML export failed: {type(exc).__name__}")
            self._alert_explicit_export_error(export_kind, "execution_failed")

    def _run_explicit_export(self, export_kind: str, expected_change_count: int, fill_blanks: bool) -> None:
        """Run the explicit export on the main thread where NSAppleScript is valid."""
        outcome = "error"
        error_code = "execution_failed"
        try:
            outcome, error_code = self._perform_explicit_export(
                export_kind, expected_change_count, fill_blanks
            )
        except Exception as exc:  # noqa: BLE001 - gate/UI must always recover
            log(f"explicit XML export failed: {type(exc).__name__}")
        self._finish_explicit_export(export_kind, outcome, error_code)

    def _perform_explicit_export(
        self,
        export_kind: str,
        expected_change_count: int,
        fill_blanks: bool,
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
                selection = read_stable_selected_excel_table()
                if export_kind == _EXPORT_MARKDOWN:
                    text, output_html = _selected_markdown(selection, fill_blanks)
                else:
                    text = excel_table_selection_to_xml(selection, fill_blanks=fill_blanks)
                    if text is None:
                        raise _ExplicitExportError("no_table")
            else:
                def check_formula_cancelled() -> None:
                    # Native reads finish cooperatively; never consume a newer
                    # clipboard generation or export a partially read snapshot.
                    if stop_event is not None and stop_event.is_set():
                        raise ExcelFormulaError("cancelled")
                    if clipboard_change_count() != expected_change_count:
                        raise ExcelFormulaError("clipboard_changed")

                check_formula_cancelled()
                selection = read_stable_selected_excel_formulas(
                    check_cancelled=check_formula_cancelled,
                )
                check_formula_cancelled()
                text = formula_selection_to_ai_xml(selection)
                notice_key = formula_copy_notice_key(selection)

            if stop_event is not None and stop_event.is_set():
                raise _ExplicitExportError("cancelled")

            with self._clipboard_operation_lock:
                if stop_event is not None and stop_event.is_set():
                    raise _ExplicitExportError("cancelled")
                if output_html is None:
                    write_text_only_clipboard(text, mark_generated=True, expected_change_count=expected_change_count)
                else:
                    write_table_clipboard(text, output_html, mark_generated=True, expected_change_count=expected_change_count)

            if export_kind == _EXPORT_FORMULAS:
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
            if export_kind != _EXPORT_FORMULAS:
                log(f"copy selected Excel table as {output_name} failed: {type(exc).__name__}")
                return "error", error_code

        operation = (
            "copy Excel table with formulas" if export_kind == _EXPORT_FORMULAS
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
                return
            self._set_explicit_export_busy(None)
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
        finally:
            self._explicit_export_lock.release()

    def _alert_explicit_export_error(self, export_kind: str, code: str) -> None:
        prefix = "formula" if export_kind == _EXPORT_FORMULAS else "table"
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
        enabled = export_kind is None
        for item in (self.copy_xml_item, self.copy_excel_formulas_item):
            try:
                item._menuitem.setEnabled_(enabled)
            except Exception as exc:  # noqa: BLE001 - state text is best effort
                log(f"explicit XML menu state update failed: {type(exc).__name__}")

    def _update_explicit_export_menu(self) -> None:
        """Apply localized normal/busy copy labels without losing active state."""
        active = getattr(self, "_explicit_export_active", None)
        for item, kind, key in (
            (self.copy_xml_item, _EXPORT_TABLE, "menu.copy_xml"),
            (self.copy_excel_formulas_item, _EXPORT_FORMULAS, "menu.copy_excel_formulas"),
        ):
            item.title = t(key + "_busy" if active == kind else key, self.lang)
            item._menuitem.setToolTip_(t(key + "_tooltip", self.lang))

    def _safe_alert(self, title: str, message: str):
        """rumps.alert that never lets a UI failure propagate into the run loop."""
        try:
            rumps.alert(title=title, message=message)
        except Exception as exc:  # noqa: BLE001
            log(f"alert failed: {exc}")

    # --- Success flash ---

    def _flash_icon_success(self, duration: float = 1.0):
        """Show the success icon briefly. Call on the main run loop."""
        path = self._icon_path(self.ICON_NAME_CHECK)
        if path is None:
            return
        if self._flash_timer is not None:
            self._flash_timer.invalidate()
        self.icon = path
        self._flash_timer = NSTimer.scheduledTimerWithTimeInterval_repeats_block_(
            duration, False, self._end_icon_flash,
        )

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
        self._stop_watcher.set()
        if getattr(self, "hotkeys", None) is not None:
            self.hotkeys.unregister()
        rumps.quit_application()

    # --- Clipboard watcher ---

    def _watch_clipboard(self):
        while not self._stop_watcher.is_set():
            time.sleep(0.1)
            if not self.enabled or getattr(self, "_explicit_export_active", None) is not None:
                continue

            current_change_count = clipboard_change_count()
            if current_change_count != self._last_change_count and self._augment_clipboard():
                self._last_change_count = current_change_count

    def _augment_clipboard(self):
        if getattr(self, "_explicit_export_active", None) is not None:
            return False
        try:
            with self._clipboard_operation_lock:
                # Recheck after acquiring the transaction lock to close the
                # race where an export starts after the outer watcher check.
                if getattr(self, "_explicit_export_active", None) is not None:
                    return False
                source_change_count = clipboard_change_count()
                updated = self._converted_clipboard(read_clipboard())
                if updated is None:
                    return True

                write_clipboard(
                    **updated, mark_generated=True, expected_change_count=source_change_count,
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
        return convert_clipboard(
            content, bool(getattr(self, "fill_blanks", False)),
            drop_key="drop_types", rendered_formats=RENDERED_TABLE_TYPES, log=log,
        )


def main():
    # Capture failures that otherwise vanish (watcher-thread exceptions, native
    # faults) into the local log — purely local, nothing is transmitted.
    diagnostics.install_crash_hooks()
    TabledownApp().run()


if __name__ == "__main__":
    main()

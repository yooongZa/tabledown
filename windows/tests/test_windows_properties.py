"""Exercise the real tray and COM code with generated copy events and fake OS handles."""

import sys
import threading
import unittest
from unittest import mock

from hypothesis import given, strategies as st

import test_windows_port as port
import test_windows_table as tables
from tabledown_windows import excel_formula as excel, single_instance


class WatcherProperties(unittest.TestCase):
    setUpClass = classmethod(port.FormulaExportActionPortableTests.setUpClass.__func__)
    _app = port.FormulaExportActionPortableTests._app
    watch = port.WindowsClipboardReadRetryTests.watch

    @given(st.lists(st.tuples(st.integers(1, 21), st.integers(0, 5), st.booleans()), min_size=1, max_size=6))
    def test_retry_budget_and_backoff_belong_to_each_copy(self, copies):
        """7b1edfb. One initial read plus four retries, no carry-over into the next generation."""
        ticks, readings, attempts, written = [], [], [], []
        exhausted = 0
        for generation, (duration, failures, is_table) in enumerate(copies, 10):
            start = len(ticks)
            ticks.extend([generation] * duration)
            for attempt, relative_tick in enumerate((1, 2, 4, 8, 16)):
                if relative_tick > duration:
                    break
                attempts.append(start + relative_tick)
                if attempt < failures:
                    readings.append(self.module.ClipboardReadError("GetClipboardData"))
                    exhausted += attempt == 4
                else:
                    readings.append({"html": port.HTML_BASIC} if is_table else {"text": "ordinary"})
                    if is_table:
                        written.append(generation)
                    break
        actual, writer, log = self.watch(ticks, readings)
        self.assertEqual(actual, attempts)
        self.assertEqual([c.kwargs["expected_change_count"] for c in writer.call_args_list], written)
        self.assertEqual(sum("exhausted" in c.args[0] for c in log.call_args_list), exhausted)

    @given(
        st.lists(
            st.tuples(
                st.booleans(),
                st.sampled_from(["pause", "resume", "tick", "busy", "busy_on_lock", "stale", "write_error"]),
            ),
            min_size=1,
            max_size=35,
        )
    )
    def test_pause_resume_export_gate_and_failed_writes(self, events):
        """2c378e3, 2b19bf5, 5e66108. Read only eligible copies; retry only an ownership mismatch."""
        app = self._app()
        app.enabled = True
        app.fill_blanks = False
        app._last_change_count = 100
        app.icon = mock.Mock()
        app._icon_image = mock.Mock()
        generation = consumed = 100
        enabled = True
        attempted = []
        event = None

        def on_enter():
            if event == "busy_on_lock":
                app._formula_export_lock.acquire()

        app._clipboard_operation_lock = mock.MagicMock()
        app._clipboard_operation_lock.__enter__.side_effect = on_enter
        steps = iter(events)

        def tick(_):
            nonlocal generation, consumed, enabled, event
            if app._formula_export_lock.locked():
                app._formula_export_lock.release()
            step = next(steps, None)
            if step is None:
                return True
            copied, event = step
            if copied:
                generation += 1
            if event in ("pause", "resume"):
                if event == "resume" and not enabled:
                    consumed = generation
                enabled = event == "resume"
                app._set_enabled(enabled, refresh_menu=False)
            if event == "busy":
                app._formula_export_lock.acquire()
            writer.side_effect = {
                "stale": self.module.ClipboardChangedError(),
                "write_error": OSError("write failed"),
            }.get(event)
            if enabled and event not in ("busy", "busy_on_lock") and generation != consumed:
                attempted.append(generation)
                if event != "stale":
                    consumed = generation
            return False

        with (
            mock.patch.object(app, "_wait_for_change", side_effect=tick),
            mock.patch.object(self.module, "clipboard_change_count", side_effect=lambda: generation),
            mock.patch.object(self.module, "read_clipboard", return_value={"html": port.HTML_BASIC}),
            mock.patch.object(self.module, "write_clipboard") as writer,
            mock.patch.object(self.module, "log"),
        ):
            app._watch_clipboard()
        self.assertEqual([c.kwargs["expected_change_count"] for c in writer.call_args_list], attempted)
        self.assertEqual(app._last_change_count, consumed)

    @given(st.lists(st.tuples(st.booleans(), st.sampled_from([True, False, None])), min_size=1, max_size=24))
    def test_only_eligible_shortcuts_read_excel(self, events):
        """c5bf899. Both shortcut handlers check the foreground for each new invocation."""
        app = self._app()
        app.copy_as_xml, app.copy_selected_excel_flow = mock.Mock(), mock.Mock()
        for table, foreground in events:
            with (
                mock.patch.object(self.module, "excel_window_is_foreground", return_value=foreground),
                mock.patch.object(self.module, "log"),
            ):
                if table:
                    app._copy_as_xml_from_hotkey()
                else:
                    app._copy_selected_excel_formulas_from_hotkey()
        self.assertEqual(app.copy_as_xml.call_count, sum(t and f is not False for t, f in events))
        self.assertEqual(
            app.copy_selected_excel_flow.call_count, sum(not t and f is not False for t, f in events)
        )

    @given(st.lists(st.sampled_from(["open", "dismiss"]), min_size=1, max_size=25))
    def test_help_dialogs_share_one_worker_and_can_reopen(self, events):
        """0a758e6. Clicking while a dialog is open must not block the tray or stack windows."""
        app = self._app()
        app._dialog_lock = threading.Lock()
        app._message_box = mock.Mock()
        del app._show_message_box_async  # Exercise the production implementation.
        pending = []
        launched = 0

        def start(thread):
            self.assertTrue(thread.daemon)
            pending.append(thread.run)

        with mock.patch.object(threading.Thread, "start", start):
            for event in events:
                if event == "open":
                    launched += not pending
                    app._show_message_box_async("message", "title")
                    self.assertEqual(len(pending), 1)
                elif pending:
                    pending.pop()()
            if pending:
                pending.pop()()
        self.assertEqual(app._message_box.call_count, launched)

    @given(st.integers(2, 15), st.integers(1, 2**32))
    def test_duplicate_launches_start_exactly_one_watcher(self, count, first_handle):
        """e8a2618. The original mutex handle stays alive across repeated launch attempts."""
        handles = [(first_handle + i, i > 0) for i in range(count)]
        with (
            mock.patch.object(single_instance, "_create_mutex", side_effect=handles),
            mock.patch.object(single_instance, "_held_handle", None),
            mock.patch.object(single_instance, "log"),
            mock.patch.object(self.module.diagnostics, "install_crash_hooks"),
            mock.patch.object(self.module, "TabledownWindowsApp") as tray,
        ):
            for _ in handles:
                self.module.main()
            self.assertEqual(single_instance._held_handle, first_handle)
            tray.return_value.run.assert_called_once()

    @given(
        st.lists(st.sampled_from(["table", "flow", "shortcut"]), min_size=2, max_size=9),
        st.sampled_from(["ok", "changed", "failed", "quit"]),
    )
    def test_overlapping_exports_only_write_the_first_selection(self, actions, outcome):
        """ad9742f, 2b19bf5, 5e66108, 258f413. Only the owner may write or report success."""
        from tablemark.excel_table import ExcelTableSelection

        app = self._app()
        app.fill_blanks = False
        workers = []
        entry = {
            "table": app.copy_as_xml,
            "flow": app.copy_selected_excel_flow,
            "shortcut": lambda *_: app._copy_selected_excel_formulas_from_hotkey(),
        }
        table = ExcelTableSelection("book", "sheet", "$A$1:$B$2", 2, 2, ("h", "v", "a", "1"), ())
        formulas = port.FormulaExportActionPortableTests._selection()
        with (
            mock.patch.object(threading.Thread, "start", lambda thread: workers.append(thread.run)),
            mock.patch.object(self.module, "clipboard_change_count", return_value=47),
            mock.patch.object(self.module, "excel_window_is_foreground", return_value=True),
            mock.patch.object(
                self.module,
                "read_selected_excel_table",
                return_value=tables.table.ExcelTableResult(excel.SUCCESS, table),
            ) as table_reader,
            mock.patch.object(
                self.module,
                "read_stable_selected_excel_formulas",
                return_value=excel.ExcelFormulaResult(excel.SUCCESS, formulas),
            ) as formula_reader,
            mock.patch.object(self.module, "write_text_only_clipboard", return_value=53) as writer,
            mock.patch.object(self.module, "read_clipboard") as old_clip,
            mock.patch.object(self.module, "log"),
        ):
            for action in actions:
                entry[action](None, None)
            self.assertEqual(len(workers), 1)
            self.assertFalse(app._augment_clipboard())
            self.assertEqual(app._show_message_box_async.call_count, len(actions) - 1)
            app._show_message_box_async.reset_mock()
            if outcome == "quit":
                app._stop_watcher.set()
            writer.side_effect = {
                "changed": self.module.ClipboardChangedError(),
                "failed": self.module.ClipboardWriteError(),
            }.get(outcome)
            workers.pop()()
            old_clip.assert_not_called()
            self.assertFalse(app._formula_export_lock.locked())
            if outcome == "quit":
                writer.assert_not_called()
                app._show_message_box_async.assert_not_called()
                app._feedback.notify.assert_not_called()
                return
            self.assertEqual(table_reader.call_count, int(actions[0] == "table"))
            self.assertEqual(formula_reader.call_count, int(actions[0] != "table"))
            writer.assert_called_once()
            self.assertEqual(writer.call_args.kwargs["expected_change_count"], 47)
            prefix = "table_export" if actions[0] == "table" else "formula_export"
            key = {
                "changed": "error.clipboard_changed",
                "failed": "error.clipboard_write_failed",
                "ok": "success",
            }[outcome]
            message = self.module.t(prefix + "." + key, "ko")
            if outcome == "ok":
                app._show_message_box_async.assert_not_called()
                app._feedback.notify.assert_called_once_with(message, self.module.t("copy.ready_title", "ko"), generation=53, pending=False)
            else:
                app._feedback.notify.assert_not_called()
                app._show_message_box_async.assert_called_once_with(message, self.module.t("help.title", "ko"))
            entry[actions[-1]](None, None)
            self.assertEqual(len(workers), 1)  # A new manual request acquires the released gate.
            workers.pop()()


class ExcelAdapterProperties(unittest.TestCase):
    @given(st.integers(1, 25), st.sampled_from([0, 1, 2, 3]), st.booleans())
    def test_hash_display_overflow_is_distinct_from_literal_hashes(self, n, index, literal):
        """2b19bf5, 258f413. Numeric overflows cannot silently replace original values with hashes."""
        hashes = "#" * n
        values = ["x"] * 4
        values[index] = hashes if literal else 42
        display = list(values)
        display[index] = hashes
        selection = tables.selected(raw=(values[:2], values[2:]), display=display)
        result = tables.TableReaderTests.read(self, selection)
        if literal:
            self.assertEqual(result.selection.values, tuple(display))
        else:
            self.assertEqual(result.code, "display_overflow")
            self.assertIsNone(result.selection)

    @given(st.integers(2, 1000), st.integers(-10000, 10000), st.booleans())
    def test_single_formula_selection_never_searches_other_cells(self, row, number, is_formula):
        """9fbd579, 258f413. A one-cell SpecialCells lookup can return the entire sheet."""
        address = f"$B${row}"
        cell = port._FormulaCell(address, formula2="=1", formula2_r1c1="=1")
        selection = port._ExcelSelection(
            AssertionError("unexpected SpecialCells"),
            start_row=row,
            has_formula=is_formula,
            single_cell=cell,
            values=number,
        )
        result, client = port.ExcelFormulaAdapterTests._read(self, selection)
        self.assertEqual(selection.special_cells_calls, [])
        client.GetActiveObject.return_value.Intersect.assert_not_called()
        if is_formula:
            self.assertEqual([(c.address, c.value) for c in result.selection.cells], [(address, str(number))])
        else:
            self.assertEqual(result.code, excel.NO_FORMULAS)
            self.assertEqual(selection.value2_reads, 0)


class NativeWindowsProperties(unittest.TestCase):
    @unittest.skipUnless(sys.platform == "win32", "Windows tray backend")
    @given(st.lists(st.sampled_from(["en", "ko"]), min_size=1, max_size=10), st.booleans(), st.booleans())
    def test_language_menu_callbacks_match_pystray_and_capture_the_target_language(
        self, choices, login, fill
    ):
        """7b51e8a, 9933e5b. Construct real MenuItems and invoke them without constructing a native Icon."""
        from tabledown_windows.app import TabledownWindowsApp

        app = object.__new__(TabledownWindowsApp)
        app.lang, app.enabled, app.fill_blanks = "ko", True, fill
        app.login_supported, app.login_enabled = login, login
        app._set_language = mock.Mock()
        for target in choices:
            menu = app._build_menu()
            submenu = next(item.submenu for item in menu.items if item.submenu)
            item = next(
                item
                for item in submenu.items
                if str(item.text).removesuffix(" ✓") == port.t(f"menu.language.{target}", app.lang)
            )
            item(mock.Mock())
            app._set_language.assert_called_with(target)
            app.lang = target

    @unittest.skipUnless(sys.platform == "win32", "pywin32 errors")
    @given(st.integers(0, 1600), st.integers(0, 1600))
    def test_failed_html_read_keeps_first_error_when_clipboard_close_also_fails(self, first, last):
        """7b1edfb. The retry diagnostic must describe the failing delayed read."""
        import pywintypes
        from tabledown_windows import win_clipboard as clip

        native = clip.win32clipboard
        with (
            mock.patch.object(native, "OpenClipboard"),
            mock.patch.object(
                native, "IsClipboardFormatAvailable", side_effect=lambda f: f == clip.HTML_FORMAT_ID
            ),
            mock.patch.object(
                native, "GetClipboardData", side_effect=pywintypes.error(first, "GetClipboardData", "private")
            ),
            mock.patch.object(
                native, "CloseClipboard", side_effect=pywintypes.error(last, "CloseClipboard", "private")
            ),
        ):
            with self.assertRaises(clip.ClipboardReadError) as exc:
                clip.read_clipboard()
        self.assertEqual(str(exc.exception), f"GetClipboardData (winerror={first})")

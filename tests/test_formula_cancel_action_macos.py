"""Cancellation contracts for macOS formula export, without native clipboard IO."""

from __future__ import annotations

import sys
import threading
import unittest
from unittest.mock import Mock, call, patch

if sys.platform == "darwin":
    from AppKit import NSAlertFirstButtonReturn

    from tablemark.app import TabledownApp
    from tablemark.clipboard import ClipboardChangedError
    from tablemark.excel_formula import EXCEL_UNREACHABLE, ExcelFormulaError
    from tablemark.i18n import t
    from tests import test_excel_formula_macos as legacy_tests


@unittest.skipUnless(sys.platform == "darwin", "requires macOS app dependencies")
class FormulaCancellationActionTests(unittest.TestCase):
    def setUp(self):
        # Guard even accidental unpatched routes from touching user clipboard.
        self.pasteboards = self._patch("tablemark.clipboard.NSPasteboard")
        self.pasteboards.generalPasteboard.side_effect = AssertionError(
            "system clipboard access is forbidden in these tests"
        )
        self.app = legacy_tests.AppFormulaActionTests._app("ko")
        self.selection = legacy_tests.AppFormulaActionTests._notice_selection(
            partial=True,
        )
        self.generation = 23
        self.count = self._patch(
            "tablemark.app.clipboard_change_count",
            side_effect=lambda: self.generation,
        )
        self.schedule = self._patch(
            "tablemark.app.AppHelper.callAfter",
            side_effect=lambda callback, *args: callback(*args),
        )
        self.reader = Mock(return_value=self.selection)
        self.serializer = self._patch(
            "tablemark.app.formula_selection_to_ai_xml",
            return_value="<표범위 />",
        )
        self.writer = self._patch("tablemark.app.write_text_only_clipboard")
        self.clipboard_reader = self._patch("tablemark.app.read_clipboard")
        self.automatic_writer = self._patch("tablemark.app.write_clipboard")
        self.table_writer = self._patch("tablemark.app.write_table_clipboard")
        self.logger = self._patch("tablemark.app.log")

    def tearDown(self):
        self.pasteboards.generalPasteboard.assert_not_called()
        self.automatic_writer.assert_not_called()
        self.table_writer.assert_not_called()
        # Neither failures nor success logging may include input values/names.
        diagnostics = repr(self.logger.call_args_list)
        self.assertNotIn("PrivateBook", diagnostics)
        self.assertNotIn("private pasted payload", diagnostics)

    def _patch(self, target, **kwargs):
        patcher = patch(target, **kwargs)
        result = patcher.start()
        self.addCleanup(patcher.stop)
        return result

    def _run(self):
        def begin(check, publish, *, analysis_progress):
            publish(self.reader(check_cancelled=check), None)

        with patch("tablemark.excel_flow.start_batched_read", side_effect=begin):
            self.app.copy_selected_excel_flow(None)

    def _assert_no_output(self):
        self.serializer.assert_not_called()
        self.writer.assert_not_called()
        self.app._flash_icon_success.assert_not_called()
        self.assertFalse(self.app._explicit_export_lock.locked())

    def _assert_changed_alert(self):
        self.app._safe_alert.assert_called_once_with(
            "Tabledown", t("formula.error.clipboard_changed", "ko"),
        )

    def _alert_apps(self):
        self.alert = self._patch("tablemark.app.rumps.alert")
        self.excel = Mock()
        self.excel.bundleIdentifier.return_value = "com.microsoft.Excel"
        self.excel.activationPolicy.return_value = 0
        self.excel.processIdentifier.return_value = 51
        self.excel.isActive.return_value = True
        self.excel.isTerminated.return_value = False
        self.excel.isHidden.return_value = False
        self.current = self._patch("tablemark.app.NSRunningApplication").currentApplication.return_value
        self.current.isActive.return_value = True
        self.current.processIdentifier.return_value = 42
        self.front = self._patch("tablemark.app.NSWorkspace").sharedWorkspace.return_value.frontmostApplication
        self.front.side_effect = [self.excel, self.current]
        self.native = self._patch("tablemark.app.NSApplication").sharedApplication.return_value
        self.native.modalWindow.return_value = None

    def _show_notice(self):
        TabledownApp._safe_alert(self.app, "Tabledown", "Notice")
        self.alert.assert_called_once_with(title="Tabledown", message="Notice")
        self.count.assert_not_called()
        self.reader.assert_not_called()
        self.writer.assert_not_called()

    def test_alert_returns_only_to_the_original_excel_instance(self):
        self._alert_apps()
        self._show_notice()
        self.native.yieldActivationToApplication_.assert_called_once_with(self.excel)
        self.excel.activateFromApplication_options_.assert_called_once_with(self.current, 0)
        self.excel.activateWithOptions_.assert_not_called()

    def test_alert_restores_excel_on_older_macos_without_forcing_activation(self):
        self._alert_apps()
        del self.native.yieldActivationToApplication_
        self._show_notice()
        self.excel.activateWithOptions_.assert_called_once_with(0)
        self.excel.activateFromApplication_options_.assert_not_called()

    def test_rejected_shortcut_gives_keyboard_back_to_the_original_editor(self):
        self._alert_apps()
        editor = self.excel
        editor.bundleIdentifier.return_value = "com.apple.TextEdit"
        self.app._safe_alert = TabledownApp._safe_alert.__get__(self.app)
        with patch("tablemark.app.excel_is_frontmost", return_value=False):
            TabledownApp._start_hotkey_export(self.app, "formulas")
        self.alert.assert_called_once_with(
            title="Tabledown", message=t("formula.error.excel_not_frontmost", "ko"),
        )
        self.count.assert_not_called()
        self.reader.assert_not_called()
        self.writer.assert_not_called()
        self.native.yieldActivationToApplication_.assert_called_once_with(editor)
        editor.activateFromApplication_options_.assert_called_once_with(self.current, 0)
        editor.activateWithOptions_.assert_not_called()

    def test_alert_respects_changed_or_unavailable_foreground(self):
        for case in ("accessory", "self", "inactive", "missing", "switched", "unknown", "inactive_td",
                     "terminated", "hidden", "another_modal", "lookup_failed"):
            with self.subTest(case=case):
                self._alert_apps()
                if case == "accessory":
                    self.excel.activationPolicy.return_value = 1
                elif case == "self":
                    self.excel.processIdentifier.return_value = 42
                elif case == "inactive":
                    self.excel.isActive.return_value = False
                elif case == "missing":
                    self.front.side_effect = [None]
                elif case == "switched":
                    self.front.side_effect = [self.excel, Mock(processIdentifier=lambda: 99)]
                elif case == "unknown":
                    self.front.side_effect = [self.excel, None]
                elif case == "inactive_td":
                    self.current.isActive.return_value = False
                elif case == "terminated":
                    self.excel.isTerminated.return_value = True
                elif case == "hidden":
                    self.excel.isHidden.return_value = True
                elif case == "another_modal":
                    self.native.modalWindow.return_value = Mock()
                else:
                    self.front.side_effect = RuntimeError("PrivateBook")
                self._show_notice()
                self.native.yieldActivationToApplication_.assert_not_called()
                self.excel.activateFromApplication_options_.assert_not_called()
                self.excel.activateWithOptions_.assert_not_called()

    def test_alert_and_focus_failures_are_content_free_and_do_not_retry(self):
        self._alert_apps()
        self.alert.side_effect = RuntimeError("private pasted payload")
        self.excel.activateFromApplication_options_.side_effect = RuntimeError("PrivateBook")
        self._show_notice()
        self.excel.activateFromApplication_options_.assert_called_once_with(self.current, 0)
        self.excel.activateWithOptions_.assert_not_called()
        self.assertEqual(self.logger.call_count, 2)

    def test_callback_captures_original_generation_and_checks_current_stop_event(self):
        self._run()
        self.reader.assert_called_once()
        self.assertEqual(self.reader.call_args.args, ())
        self.assertEqual(set(self.reader.call_args.kwargs), {"check_cancelled"})
        check_cancelled = self.reader.call_args.kwargs["check_cancelled"]
        self.assertTrue(callable(check_cancelled))
        check_cancelled()

        self.generation = 24
        with self.assertRaises(ExcelFormulaError) as changed:
            check_cancelled()
        self.assertEqual(changed.exception.code, "clipboard_changed")

        self.generation = 23
        self.app._stop_watcher.set()
        with self.assertRaises(ExcelFormulaError) as stopped:
            check_cancelled()
        self.assertEqual(stopped.exception.code, "cancelled")

    def test_new_copy_before_queued_action_skips_excel_reader(self):
        queued = []
        self.schedule.side_effect = lambda callback, *args: queued.append(
            (callback, args)
        )
        self._run()
        self.assertEqual(len(queued), 1)
        self.generation = 24
        callback, args = queued.pop()
        callback(*args)

        self.reader.assert_not_called()
        self._assert_no_output()
        self._assert_changed_alert()
        self.assertIsNone(self.app._explicit_export_active)

    def test_copy_feedback_waits_for_a_verified_result_and_hides_on_partial_or_failure(self):
        progress = self.app._copy_progress
        for outcome in ("success", "notice", "write_error", "cancelled", "failed"):
            with self.subTest(outcome=outcome):
                progress.reset_mock()
                self.app._flash_icon_success.reset_mock()
                self.app._safe_alert.reset_mock()
                self.writer.reset_mock()
                self.writer.side_effect = None
                if outcome == "write_error":
                    from tablemark.clipboard import ClipboardWriteError
                    self.writer.side_effect = ClipboardWriteError("failed")
                if outcome == "notice":
                    selection = self.selection
                else:
                    selection = legacy_tests.AppFormulaActionTests._notice_selection(partial=False)
                with patch("tablemark.excel_flow.start_batched_read") as begin:
                    self.app.copy_selected_excel_flow(None)
                    progress.show.assert_called_once_with("copy_pending", "ko")
                    _, publish = begin.call_args.args
                    analysis = begin.call_args.kwargs["analysis_progress"]
                    analysis(True)
                    analysis(False)
                    self.assertEqual(progress.show.call_args_list[-2:],
                                     [call("analysis", "ko"), call("copy_pending", "ko")])
                    self.writer.assert_not_called()
                    if outcome in ("cancelled", "failed"):
                        publish(None, "cancelled" if outcome == "cancelled" else "execution_failed")
                    else:
                        publish(selection)
                self.assertFalse(self.app._explicit_export_lock.locked())
                if outcome == "success":
                    progress.show.assert_called_with("copy_ready", "ko", generation=self.writer.return_value)
                    self.writer.assert_called_once()
                else:
                    self.assertFalse(any(c.args[0] == "copy_ready" for c in progress.show.call_args_list))
                    self.assertEqual(progress.mock_calls[-1], call.hide())
                    if outcome != "notice":
                        self.app._flash_icon_success.assert_not_called()

    def test_ready_feedback_expires_on_new_copy_or_timeout_without_reading_contents(self):
        from tablemark.analysis_progress import CopyProgress
        for now, count, dismissed in ((8, 23, False), (8, 24, True), (10, 23, True)):
            progress = CopyProgress()
            panel = progress.panel = Mock()
            progress.spinner = Mock()
            timer = progress.timer = Mock()
            progress.phase = "copy_ready"
            progress.deadline = 10
            progress.generation = 23
            with (patch("tablemark.analysis_progress.monotonic", return_value=now),
                  patch("tablemark.analysis_progress.clipboard_change_count", return_value=count)):
                progress._expire(timer)
            self.assertEqual(panel.orderOut_.called, dismissed)
            self.assertEqual(timer.invalidate.called, dismissed)

    def test_alert_only_hides_a_completed_copy(self):
        from tablemark.analysis_progress import CopyProgress
        progress = CopyProgress()
        panel = progress.panel = Mock()
        progress.spinner = Mock()
        progress.phase = "copy_pending"
        progress.hide_ready()
        panel.orderOut_.assert_not_called()
        progress.phase = "copy_ready"
        progress.hide_ready()
        panel.orderOut_.assert_called_once()

    def test_an_old_completion_timer_cannot_hide_the_next_copy(self):
        from tablemark.analysis_progress import CopyProgress

        progress = CopyProgress()
        old = progress.timer = Mock()
        progress.hide()
        old.invalidate.assert_called_once()
        progress.panel = Mock()
        progress.spinner = Mock()
        progress._expire(old)
        progress.panel.orderOut_.assert_not_called()

    def test_reused_hidden_panel_follows_display_without_reopening_between_phases(self):
        from tablemark.analysis_progress import CopyProgress
        from Foundation import NSMakeRect

        progress = CopyProgress()
        panel = progress.panel = Mock()
        panel.frame.return_value = NSMakeRect(0, 0, 320, 82)
        progress.headline, progress.detail, progress.spinner, progress.check = (Mock() for _ in range(4))
        screen = Mock()
        with patch("tablemark.analysis_progress.NSScreen") as screens, patch.object(progress, "_create") as create:
            screens.screens.return_value = []
            screens.mainScreen.return_value = screen
            screen.visibleFrame.return_value = NSMakeRect(0, 0, 1200, 800)
            progress.prepare("ko")
            panel.orderFrontRegardless.assert_not_called()
            progress.show("copy_pending", "ko")
            progress.show("analysis", "ko")
            panel.orderFrontRegardless.assert_called_once_with()
            panel.setFrameOrigin_.assert_called_once_with((440, 700))
            progress.hide()
            screen.visibleFrame.return_value = NSMakeRect(1200, 0, 1600, 900)
            progress.show("xml_pending", "en")
            panel.setFrameOrigin_.assert_called_with((1840, 800))
            self.assertEqual(panel.orderFrontRegardless.call_count, 2)
            create.assert_not_called()

    def test_flow_yields_between_reads_and_only_publishes_on_main_thread(self):
        main = threading.get_ident()
        script_threads = []
        worker_threads = []
        from queue import Queue

        queued = Queue()

        def simulate_read(executor, *, include_flow):
            worker_threads.append((threading.get_ident(), include_flow))
            executor.is_excel_running()
            executor.run("part1")
            executor.run("part2")
            return self.selection

        def script(*_, **kwargs):
            script_threads.append(threading.get_ident())
            return True

        with (
            patch("Foundation.NSOperationQueue") as queues,
            patch("tablemark.excel_formula.NSAppleScriptExecutor") as native,
            patch("tablemark.excel_formula.read_stable_selected_excel_formulas", side_effect=simulate_read),
        ):
            queues.mainQueue.return_value.addOperationWithBlock_.side_effect = queued.put
            native.return_value.run.side_effect = script
            native.return_value.is_excel_running.side_effect = script
            self.writer.side_effect = script
            self.app.copy_selected_excel_flow(None)
            self.assertTrue(self.app._explicit_export_lock.locked())
            self.writer.assert_not_called()
            for _ in range(4):  # running check, two Excel calls, publication
                queued.get(timeout=3)()
            self.assertTrue(queued.empty())
        self.assertEqual(script_threads, [main] * 4)
        self.assertNotEqual(worker_threads[0][0], main)
        self.assertTrue(worker_threads[0][1])
        self.assertFalse(self.app._explicit_export_lock.locked())
        self.reader.assert_not_called()
        self.serializer.assert_called_once_with(self.selection)
        self.writer.assert_called_once_with("<표범위 />", mark_generated=True, expected_change_count=23)

    def test_flow_command_owns_one_export_and_ignores_obsolete_preferences(self):
        self.app.formula_flow = False  # Simulate a previous candidate's preference.
        with patch("tablemark.excel_flow.start_batched_read") as begin:
            self.app.copy_selected_excel_flow(None)
            begin.assert_called_once()
            self.reader.assert_not_called()
            items = (self.app.copy_xml_item, self.app.copy_markdown_item,
                     self.app.copy_excel_flow_item)
            for lang in ("ko", "en"):
                self.app.lang = lang
                self.app._update_explicit_export_menu()
                self.assertEqual(self.app.copy_excel_flow_item.title, t("menu.copy_excel_flow_busy", lang))
                for item in items:
                    item._menuitem.setEnabled_.assert_called_with(False)
            self._run()
            self.reader.assert_not_called()
            self.app._safe_alert.assert_called_once_with("Tabledown", t("export.error.in_progress", "en"))
            self.app._safe_alert.reset_mock()
            begin.call_args.args[1](self.selection, None)
            for item in items:
                item._menuitem.setEnabled_.assert_called_with(True)
            self.assertEqual(self.app.copy_excel_flow_item.title, t("menu.copy_excel_flow", "en"))
            self.app.copy_selected_excel_flow(None)
            self.assertEqual(begin.call_count, 2)
            begin.call_args.args[1](self.selection, None)
            self.reader.assert_not_called()
            self.assertEqual(self.writer.call_count, 2)

    def test_unreachable_excel_releases_the_menu_and_preserves_the_clipboard(self):
        # Excel can quit between the failed Apple event and the alert.
        alert = self._connection_prompt(running=False)
        for language in ("ko", "en"):
            self.app.lang = language
            self.app._safe_alert.reset_mock()
            with patch("tablemark.excel_flow.start_batched_read") as begin:
                self.app.copy_selected_excel_flow(None)
                begin.call_args.args[1](None, EXCEL_UNREACHABLE)
            self.reader.assert_not_called()
            self._assert_no_output()
            message = t("formula.error.excel_unreachable", language)
            self.assertIn("Excel", message)
            self.assertNotEqual(message, t("formula.error.no_selection", language))
            self.assertEqual(message, t("table.error.excel_unreachable", language))
            self.app._safe_alert.assert_called_once_with("Tabledown", message)
        alert.runModal.assert_not_called()

    def _connection_prompt(self, *, running=True):
        self._patch("tablemark.excel_attachment.preference", return_value=None)
        executor = self._patch("tablemark.excel_connection.NSAppleScriptExecutor").return_value
        executor.is_excel_running.return_value = running
        self._patch("tablemark.excel_connection._activate")
        self._patch("tablemark.app._active_app_before_alert", return_value=None)
        self.app.configure_excel = TabledownApp.configure_excel.__get__(self.app)
        return self._patch("tablemark.excel_connection.NSAlert").alloc.return_value.init.return_value

    def test_direct_connection_prompt_opens_settings_once_without_retrying_copy(self):
        alert = self._connection_prompt()

        def accept():
            self.assertFalse(self.app._explicit_export_lock.locked())
            self.assertIsNone(self.app._explicit_export_active)
            return NSAlertFirstButtonReturn

        def cancel_setup(lang):
            self.assertTrue(self.app._explicit_export_lock.locked())
            self.assertEqual(lang, self.app.lang)

        alert.runModal.side_effect = accept
        choose = self._patch("tablemark.excel_connection.choose_reader", side_effect=cancel_setup)
        # Keep this synthetic reader synchronous so its simulated error and
        # the setup dialog both run inside the same set of UI patches.
        self._patch("tablemark.app._excel_executor").return_value.uses_data_requests = True
        table = self._patch(
            "tablemark.app.read_selected_excel_table", side_effect=ExcelFormulaError(EXCEL_UNREACHABLE),
        )
        flow = self._patch("tablemark.excel_flow.start_batched_read")
        for lang, label in (("ko", "Excel 연결 설정…"), ("en", "Set Up Excel Connection…")):
            self.app.lang = lang
            for action in (self.app.copy_as_markdown, self.app.copy_as_xml, self.app.copy_selected_excel_flow):
                with self.subTest(lang=lang, action=action.__name__):
                    for mock in (alert, table, flow, choose):
                        mock.reset_mock()
                    action(None)
                    if action == self.app.copy_selected_excel_flow:
                        flow.call_args.args[1](None, EXCEL_UNREACHABLE)
                        flow.assert_called_once()
                        table.assert_not_called()
                    else:
                        table.assert_called_once()
                        flow.assert_not_called()
                    alert.runModal.assert_called_once()
                    self.assertEqual(alert.addButtonWithTitle_.call_args_list, [
                        call(label), call(t("connection.cancel", lang)),
                    ])
                    alert.addButtonWithTitle_.return_value.setKeyEquivalent_.assert_called_once_with("\x1b")
                    choose.assert_called_once_with(lang)
                    self.app._safe_alert.assert_not_called()
                    self.clipboard_reader.assert_not_called()
                    self._assert_no_output()

    def test_connection_prompt_cancel_close_and_quit_never_open_settings(self):
        alert = self._connection_prompt()
        choose = self._patch("tablemark.excel_connection.choose_reader")
        for result in (NSAlertFirstButtonReturn + 1, -1, NSAlertFirstButtonReturn):
            with self.subTest(result=result):
                def dismiss():
                    if result == NSAlertFirstButtonReturn:
                        self.app._stop_watcher.set()
                    return result

                alert.runModal.side_effect = dismiss
                self.app._alert_explicit_export_error("table", EXCEL_UNREACHABLE)
                choose.assert_not_called()
                self.app._safe_alert.assert_not_called()
                self._assert_no_output()
        self.assertEqual(alert.runModal.call_count, 3)

    def test_setup_cannot_interrupt_a_new_copy_started_while_prompt_is_open(self):
        alert = self._connection_prompt()
        choose = self._patch("tablemark.excel_connection.choose_reader")

        def start_copy():
            self.assertTrue(self.app._explicit_export_lock.acquire(blocking=False))
            return NSAlertFirstButtonReturn

        alert.runModal.side_effect = start_copy
        self.app._alert_explicit_export_error("table", EXCEL_UNREACHABLE)
        choose.assert_not_called()
        self.app._safe_alert.assert_called_once_with("Tabledown", t("export.error.in_progress", "ko"))
        self.assertTrue(self.app._explicit_export_lock.locked())
        self.app._explicit_export_lock.release()
        self._assert_no_output()

    def test_excel_focus_returns_only_after_the_settings_panel_closes(self):
        self._alert_apps()
        self.current.activationPolicy.return_value = 1  # Menu bar app
        self.front.side_effect = [self.excel, self.current, self.current]
        self.app.configure_excel = TabledownApp.configure_excel.__get__(self.app)

        def cancel_panel(lang):
            self.native.yieldActivationToApplication_.assert_not_called()

        with (
            patch("tablemark.excel_connection.offer_setup", return_value=True),
            patch("tablemark.excel_connection.choose_reader", side_effect=cancel_panel) as choose,
        ):
            self.app._alert_explicit_export_error("flow", EXCEL_UNREACHABLE)

        choose.assert_called_once_with("ko")
        self.native.yieldActivationToApplication_.assert_called_once_with(self.excel)
        self.excel.activateFromApplication_options_.assert_called_once_with(self.current, 0)
        self.app._safe_alert.assert_not_called()
        self._assert_no_output()

    def test_personal_reader_and_unrelated_errors_keep_normal_alert(self):
        offer = self._patch("tablemark.excel_connection.NSAlert")
        self._patch("tablemark.app._active_app_before_alert", return_value=None)
        preference = self._patch("tablemark.excel_attachment.preference", return_value=("reader.scpt", "digest"))
        for code in ("automation_denied", "automation_timeout", "excel_not_running", "excel_not_frontmost",
                     "connection_failed", "clipboard_changed", "no_selection", EXCEL_UNREACHABLE):
            with self.subTest(code=code):
                self.app._safe_alert.reset_mock()
                self.app._alert_explicit_export_error("flow", code)
                self.app._safe_alert.assert_called_once_with("Tabledown", t("formula.error." + code, "ko"))
        preference.assert_called_once()
        offer.alloc.assert_not_called()

    def test_connection_prompt_failure_keeps_the_original_error_and_private_data_out_of_logs(self):
        alert = self._connection_prompt()
        alert.runModal.side_effect = RuntimeError("PrivateBook")
        self.app._alert_explicit_export_error("markdown", EXCEL_UNREACHABLE)
        self.app._safe_alert.assert_called_once_with("Tabledown", t("table.error.excel_unreachable", "ko"))
        self._assert_no_output()

    def test_empty_flow_completion_does_not_retry_with_direct_reader(self):
        with patch("tablemark.excel_flow.start_batched_read") as begin:
            self.app.copy_selected_excel_flow(None)
            begin.call_args.args[1](None, None)
        self.reader.assert_not_called()
        self._assert_no_output()
        self.app._safe_alert.assert_called_once_with("Tabledown", t("formula.error.execution_failed", "ko"))

    def test_flow_rejects_new_clipboard_after_last_read_and_recovers_start_failure(self):
        with patch("tablemark.excel_flow.start_batched_read") as begin:
            self.app.copy_selected_excel_flow(None)
            check, publish = begin.call_args.args
            self.assertTrue(self.app._explicit_export_lock.locked())
            check()
            self.generation = 24
            with self.assertRaises(ExcelFormulaError):
                check()
            publish(self.selection, None)
            self._assert_no_output()
            self._assert_changed_alert()
            self.app._safe_alert.reset_mock()
            begin.side_effect = RuntimeError("private pasted payload")
            self.app.copy_selected_excel_flow(None)
            self._assert_no_output()
            self.app._safe_alert.assert_called_once_with("Tabledown", t("formula.error.execution_failed", "ko"))

    def test_flow_failure_logs_only_known_codes_and_releases_the_gate(self):
        for actual, code in (
            ("no_formulas", "no_formulas"),
            ("clipboard_changed", "clipboard_changed"),
            ("PrivateBook private pasted payload", "execution_failed"),
        ):
            with self.subTest(code=code), patch("tablemark.excel_flow.start_batched_read") as begin:
                self.logger.reset_mock()
                self.app._safe_alert.reset_mock()
                self.app.copy_selected_excel_flow(None)
                begin.call_args.args[1](None, actual)
                self._assert_no_output()
                self.logger.assert_any_call(f"copy Excel table with formulas failed: {code}")
                self.app._safe_alert.assert_called_once_with("Tabledown", t("formula.error." + code, "ko"))

    def test_stop_before_queued_action_skips_reader_and_notices(self):
        queued = []
        self.schedule.side_effect = lambda callback, *args: queued.append(
            (callback, args)
        )
        self._run()
        self.app._stop_watcher.set()
        callback, args = queued.pop()
        callback(*args)

        self.reader.assert_not_called()
        self._assert_no_output()
        self.app._safe_alert.assert_not_called()

    def test_new_copy_between_reader_batches_aborts_without_partial_success(self):
        events = []

        def read(*, check_cancelled):
            check_cancelled()
            events.append("first_batch")
            self.generation = 24
            check_cancelled()
            events.append("next_batch")
            return self.selection

        self.reader.side_effect = read
        self._run()

        self.assertEqual(events, ["first_batch"])
        self.reader.assert_called_once()
        self._assert_no_output()
        self._assert_changed_alert()
        self.assertIsNone(self.app._explicit_export_active)

    def test_stop_between_reader_batches_aborts_without_error_or_success_notice(self):
        events = []

        def read(*, check_cancelled):
            check_cancelled()
            events.append("first_batch")
            self.app._stop_watcher.set()
            check_cancelled()
            events.append("next_batch")
            return self.selection

        self.reader.side_effect = read
        self._run()

        self.assertEqual(events, ["first_batch"])
        self.reader.assert_called_once()
        self._assert_no_output()
        self.app._safe_alert.assert_not_called()

    def test_new_copy_at_reader_return_is_checked_before_serialization(self):
        def read(*, check_cancelled):
            check_cancelled()
            self.generation = 24
            return self.selection

        self.reader.side_effect = read
        self._run()

        self._assert_no_output()
        self._assert_changed_alert()
        self.assertIsNone(self.app._explicit_export_active)

    def test_stop_at_reader_return_is_checked_before_serialization(self):
        def read(*, check_cancelled):
            check_cancelled()
            self.app._stop_watcher.set()
            return self.selection

        self.reader.side_effect = read
        self._run()

        self._assert_no_output()
        self.app._safe_alert.assert_not_called()

    def test_copy_after_last_checkpoint_keeps_writer_generation_guard_and_no_notice(self):
        def write(*args, **kwargs):
            # The external copy occurs after all reader/application checkpoints.
            # The production writer owns this last generation check.
            self.generation = 24
            raise ClipboardChangedError("private pasted payload")

        self.writer.side_effect = write
        self._run()

        self.serializer.assert_called_once_with(self.selection)
        self.writer.assert_called_once_with(
            "<표범위 />", mark_generated=True, expected_change_count=23,
        )
        self._assert_changed_alert()
        self.app._flash_icon_success.assert_not_called()
        self.assertIsNone(self.app._explicit_export_active)
        self.assertFalse(self.app._explicit_export_lock.locked())

    def test_cancel_releases_gate_and_manual_retry_captures_new_generation(self):
        callbacks = []

        def read(*, check_cancelled):
            callbacks.append(check_cancelled)
            check_cancelled()
            if len(callbacks) == 1:
                self.generation = 24
                check_cancelled()
            return self.selection

        self.reader.side_effect = read
        self._run()
        self._assert_no_output()
        self._assert_changed_alert()
        self.assertIsNone(self.app._explicit_export_active)
        for item in (
            self.app.copy_xml_item,
            self.app.copy_excel_flow_item,
        ):
            item._menuitem.setEnabled_.assert_called_with(True)

        self.app._safe_alert.reset_mock()
        self._run()
        self.assertEqual(self.reader.call_count, 2)
        self.assertEqual(len(callbacks), 2)
        self.assertIsNot(callbacks[0], callbacks[1])
        self.serializer.assert_called_once_with(self.selection)
        self.writer.assert_called_once_with(
            "<표범위 />", mark_generated=True, expected_change_count=24,
        )
        self.app._flash_icon_success.assert_called_once_with()
        self.app._safe_alert.assert_called_once_with(
            t("formula.copy_notice_title", "ko"),
            t("formula.copy_notice.partial_references", "ko"),
        )
        self.assertIsNone(self.app._explicit_export_active)
        self.assertFalse(self.app._explicit_export_lock.locked())

    def test_cancel_leaves_new_generation_for_next_watcher_tick(self):
        self.app.enabled = True
        self.app._watch_condition = threading.Condition()
        self.app._watch_epoch = 0
        self.app._last_change_count = 23
        self.app._augment_clipboard = TabledownApp._augment_clipboard.__get__(
            self.app
        )
        self.app._converted_clipboard = Mock(return_value=None)
        deferred_results = []

        def read(*, check_cancelled):
            self.generation = 24
            deferred_results.append(self.app._augment_clipboard())
            check_cancelled()
            return self.selection

        self.reader.side_effect = read
        self._run()
        self.assertEqual(deferred_results, [False])
        self.assertEqual(self.app._last_change_count, 23)
        self.clipboard_reader.assert_not_called()
        self._assert_no_output()
        self._assert_changed_alert()

        new_copy = {"text": "a newly copied non-table value", "html": ""}
        self.clipboard_reader.return_value = new_copy
        ticks = []

        def tick(_seconds):
            ticks.append(None)
            if len(ticks) == 2:
                self.app._stop_watcher.set()
                return True
            return False

        with patch.object(self.app._watch_condition, "wait", side_effect=tick):
            TabledownApp._watch_clipboard(self.app)

        self.assertEqual(len(ticks), 2)
        self.clipboard_reader.assert_called_once_with()
        self.app._converted_clipboard.assert_called_once_with(new_copy)
        self.assertEqual(self.app._last_change_count, 24)
        self.writer.assert_not_called()


if __name__ == "__main__":
    unittest.main()

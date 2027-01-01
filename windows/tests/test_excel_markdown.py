"""Portable Windows tests using the production selection action and CF_HTML writer."""
import importlib.util
from pathlib import Path
import sys
from types import SimpleNamespace
import unittest
from unittest import mock

ROOT = Path(__file__).resolve().parents[2]
sys.path[:0] = [str(ROOT), str(ROOT / "windows")]
import test_windows_port as port
from tabledown_windows import excel_table, excel_formula
from tabledown_windows.conversion import converted_clipboard
from tabledown_windows.html_clipboard import build_cf_html, extract_cf_html
from tablemark.excel_table import ExcelTableSelection
from tablemark.web_clipboard import with_markdown

TABLE = "<table><tr><td>A</td><td>B</td></tr><tr><td>물품</td><td>₩1,000</td></tr></table>"


class ClipboardTests(unittest.TestCase):
    def setUp(self):
        con = SimpleNamespace(CF_TEXT=1, CF_BITMAP=2, CF_METAFILEPICT=3, CF_OEMTEXT=7,
                              CF_DIB=8, CF_UNICODETEXT=13, CF_ENHMETAFILE=14, CF_DIBV5=17)
        self.gui = mock.Mock()
        self.gui.CreateWindow.return_value = 987
        self.native = mock.Mock()
        self.native.RegisterClipboardFormat.side_effect = iter(range(49152, 49180))
        self.data = {}
        self.native.GetClipboardData.side_effect = self.data.__getitem__
        self.native.SetClipboardData.side_effect = self.data.__setitem__
        self.native.IsClipboardFormatAvailable.side_effect = self.data.__contains__
        self.native.EmptyClipboard.side_effect = self.data.clear
        spec = importlib.util.spec_from_file_location(
            "tabledown_windows._markdown_clip_test", ROOT / "windows/tabledown_windows/win_clipboard.py")
        self.clip = importlib.util.module_from_spec(spec)
        with mock.patch.dict(sys.modules, {"win32clipboard": self.native, "win32con": con, "win32gui": self.gui,
                                           "pywintypes": SimpleNamespace(error=OSError)}):
            spec.loader.exec_module(self.clip)
        self.clip.clipboard_change_count = lambda: 7

    def test_confirmation_requires_post_close_sequence_and_our_live_owner(self):
        for write, args in ((self.clip.write_text_only_clipboard, ("XML",)),
                            (self.clip.write_table_clipboard, ("Markdown", TABLE))):
            for owner in (987, 456, None):
                with self.subTest(write=write.__name__, owner=owner):
                    native = self.native
                    self.gui.reset_mock()
                    native.reset_mock()
                    steps = []
                    native.CloseClipboard.side_effect = lambda: steps.append("closed")
                    def count():
                        steps.append("sequence")
                        return 7 if len(steps) == 1 else 12
                    def get_owner():
                        self.gui.DestroyWindow.assert_not_called()
                        steps.append("owner")
                        if owner is None:
                            raise OSError("no owner")
                        return owner
                    self.clip.clipboard_change_count = count
                    native.GetClipboardOwner.side_effect = get_owner
                    written = write(*args, expected_change_count=7)
                    self.assertEqual(written, 12 if owner == 987 else None)
                    self.assertEqual(steps, ["sequence", "closed", "sequence", "owner"])
                    self.gui.DestroyWindow.assert_called_once_with(987)
                    native.EmptyClipboard.assert_called_once()
                    self.assertEqual(self.data[13], args[0])

    def test_retries_open_and_text_read_errors_but_not_write_errors(self):
        failure = OSError("private")
        failure.funcname, failure.winerror = "OpenClipboard", 5
        self.native.OpenClipboard.side_effect = failure
        with mock.patch.object(self.clip.time, "sleep"):
            with self.assertRaises(self.clip.ClipboardReadError) as caught:
                self.clip.read_clipboard()
            self.assertEqual(str(caught.exception), "OpenClipboard (winerror=5)")
            with self.assertRaises(self.clip.ClipboardWriteError) as write_error:
                self.clip.write_clipboard("test")
            self.assertEqual(str(write_error.exception), "clipboard_open_failed")
            self.assertEqual(self.native.OpenClipboard.call_count, 40)
            self.assertEqual(self.gui.DestroyWindow.call_args_list, [mock.call(987), mock.call(987)])
            self.native.EmptyClipboard.assert_not_called()
        self.native.OpenClipboard.side_effect = None
        failure.funcname = "GetClipboardData"
        self.data[13] = "delayed"
        self.native.GetClipboardData.side_effect = failure
        with self.assertRaises(self.clip.ClipboardReadError) as caught:
            self.clip.read_clipboard()
        self.assertEqual(str(caught.exception), "GetClipboardData (winerror=5)")
        self.native.EmptyClipboard.assert_not_called()

    def test_read_and_standalone_marker_check_use_distinct_nonnull_windows(self):
        calls = []
        self.gui.CreateWindow.side_effect = (9001, 9002)
        self.native.OpenClipboard.side_effect = lambda window: calls.append(("open", window))
        self.native.CloseClipboard.side_effect = lambda: calls.append(("close",))
        self.gui.DestroyWindow.side_effect = lambda window: calls.append(("destroy", window))
        self.data[13] = "unchanged"
        self.assertEqual(self.clip.read_clipboard(), {"text": "unchanged"})
        self.assertFalse(self.clip.has_generated_marker())
        self.assertEqual(calls, [
            ("open", 9001), ("close",), ("destroy", 9001),
            ("open", 9002), ("close",), ("destroy", 9002),
        ])
        self.native.EmptyClipboard.assert_not_called()
        self.native.SetClipboardData.assert_not_called()

    def test_unavailable_read_window_never_falls_back_to_null(self):
        self.gui.CreateWindow.return_value = 0
        with self.assertRaisesRegex(self.clip.ClipboardReadError, "clipboard_owner_unavailable"):
            self.clip.read_clipboard()
        self.native.OpenClipboard.assert_not_called()

    def test_cancellation_after_retrieving_native_formats_stops_before_clear(self):
        self.data[50000] = b"original"
        self.native.EnumClipboardFormats.side_effect = [50000, 0]
        with self.assertRaises(self.clip.ClipboardChangedError):
            self.clip.write_clipboard("stale", is_cancelled=lambda: self.native.GetClipboardData.called)
        self.native.EmptyClipboard.assert_not_called()
        self.native.CloseClipboard.assert_called_once()
        self.assertEqual(self.data, {50000: b"original"})

    def test_owner_window_is_thread_local_and_destroyed_after_close_even_on_failure(self):
        calls = []
        self.gui.CreateWindow.side_effect = [101, 102]
        self.native.OpenClipboard.side_effect = lambda owner: calls.append(("open", owner))
        self.native.CloseClipboard.side_effect = lambda: calls.append(("closed",))
        self.gui.DestroyWindow.side_effect = lambda owner: calls.append(("destroy", owner))
        self.clip.write_text_only_clipboard("first")
        self.native.EnumClipboardFormats.return_value = 0
        self.native.SetClipboardData.side_effect = OSError("rejected")
        with self.assertRaises(self.clip.ClipboardWriteError):
            self.clip.write_clipboard("second")
        self.assertEqual(calls, [("open", 101), ("closed",), ("destroy", 101),
                                 ("open", 102), ("closed",), ("destroy", 102)])
        self.assertEqual(self.native.EmptyClipboard.call_count, 2)

    def test_quit_during_open_retry_or_after_lock_retains_original(self):
        self.data[13] = "original"
        for fails in (True, False):
            for write in (self.clip.write_text_only_clipboard,
                          lambda text, **kw: self.clip.write_table_clipboard(text, TABLE, **kw),
                          self.clip.write_clipboard):
                quitting = False

                def open_clipboard(owner):
                    nonlocal quitting
                    self.assertEqual(owner, 987)
                    quitting = True
                    if fails:
                        raise OSError("busy")

                self.native.reset_mock()
                self.gui.reset_mock()
                self.native.OpenClipboard.side_effect = open_clipboard
                self.native.EnumClipboardFormats.return_value = 0
                with mock.patch.object(self.clip.time, "sleep"), self.assertRaises(self.clip.ClipboardChangedError):
                    write("new", expected_change_count=7, is_cancelled=lambda: quitting)
                self.native.OpenClipboard.assert_called_once()
                self.native.EmptyClipboard.assert_not_called()
                self.gui.DestroyWindow.assert_called_once_with(987)
                self.assertEqual(self.data, {13: "original"})

    def test_empty_html_placeholder_allows_markdown_text(self):
        self.data.update({13: "| A | B |", self.clip.HTML_FORMAT_ID: b""})
        self.assertEqual(self.clip.read_clipboard(), {"text": "| A | B |"})

    def test_html_only_update_preserves_unicode_even_if_enumeration_misses_it(self):
        self.data[13] = "  원문\r\n🙂"
        self.native.EnumClipboardFormats.return_value = 0
        self.clip.write_clipboard(html=TABLE)
        self.assertEqual(self.data[13], "  원문\r\n🙂")
        self.native.GetClipboardData.side_effect = [None]
        with self.assertRaises(self.clip.ClipboardReadError):
            self.clip.write_clipboard(html=TABLE)
        self.native.EmptyClipboard.assert_called_once()
        self.native.GetClipboardData.side_effect = ["원문", "lost", "lost"]
        with self.assertRaises(self.clip.ClipboardWriteError):
            self.clip.write_clipboard(html=TABLE)
        self.assertEqual(self.native.EmptyClipboard.call_count, 2)

    def test_delayed_html_is_required_before_empty(self):
        h = self.clip.HTML_FORMAT_ID
        self.data.update({13: "source", h: build_cf_html(TABLE)})
        error = OSError("unavailable")
        error.winerror = 5
        for failure in (None, b"", error, TypeError("wrong handle")):
            self.native.GetClipboardData.side_effect = [failure]
            with self.assertRaises(self.clip.ClipboardReadError):
                self.clip.write_clipboard("text", mark_generated=True)
            self.native.EmptyClipboard.assert_not_called()
            self.assertEqual(self.data, {13: "source", h: build_cf_html(TABLE)})

    def test_automatic_verification_preserves_html_and_detects_missing_formats_once(self):
        h, marker, web = self.clip.HTML_FORMAT_ID, self.clip.GENERATED_FORMAT_ID, self.clip.WEB_CUSTOM_FORMAT_ID
        source = build_cf_html(TABLE) + b"\0"
        for key in (None, h, 13, marker, web):
            self.data.clear()
            self.data.update({13: "original", h: source})
            self.native.reset_mock()
            self.native.EnumClipboardFormats.side_effect = [13, h, 0]

            def read(fmt):
                if self.native.EmptyClipboard.called:
                    if fmt == key:
                        return b"truncated"
                    if fmt == h:
                        return self.data[h] + b"\0\0"
                return self.data[fmt]

            self.native.GetClipboardData.side_effect = read
            def convert():
                self.clip.write_clipboard("markdown", mark_generated=True, markdown="markdown")
            if key is None:
                convert()
            else:
                with self.assertRaises(self.clip.ClipboardWriteError):
                    convert()
            self.assertEqual(self.data[h], source)
            self.native.EmptyClipboard.assert_called_once()

    def test_biff_skips_delayed_data_and_writes(self):
        for fmt in self.clip.EXCEL_FORMAT_IDS:
            with self.subTest(fmt=fmt):
                self.data.clear()
                self.data.update({fmt: b"deferred", self.clip.HTML_FORMAT_ID: build_cf_html(TABLE)})
                result = self.clip.read_clipboard()
                self.assertEqual(result, {"native_excel": True})
                self.assertIsNone(converted_clipboard(result, False))
        self.native.GetClipboardData.assert_not_called()
        self.native.EmptyClipboard.assert_not_called()

    def test_native_header_checked_before_cf_html_fragment_extraction(self):
        raw = build_cf_html(TABLE) + b"\0"
        meta = b'<meta name=ProgId content="Excel.Sheet">'
        new = raw.replace(b"<body>", meta + b"<body>")
        for name in (b"EndHTML", b"StartFragment", b"EndFragment"):
            start = new.index(name + b":") + len(name) + 1
            new = new[:start] + b"%010d" % (int(new[start:start + 10]) + len(meta)) + new[start+10:]
        self.assertEqual(extract_cf_html(new), TABLE)
        self.data[self.clip.HTML_FORMAT_ID] = new
        self.assertEqual(self.clip.read_clipboard(), {"native_excel": True})
        self.data[self.clip.HTML_FORMAT_ID] = raw
        self.assertEqual(self.clip.read_clipboard(), {"html": TABLE})

    def test_explicit_formats_and_generation(self):
        self.data[999] = "previous"
        with self.assertRaises(self.clip.ClipboardChangedError):
            self.clip.write_table_clipboard("old", TABLE, expected_change_count=6)
        self.assertEqual(self.data, {999: "previous"})
        text = "\n|메모|값|\n|---|---|\n|상품|🍊|\n"
        self.clip.write_table_clipboard(text, TABLE, expected_change_count=7)
        self.assertEqual(self.data, {13: text, self.clip.GENERATED_FORMAT_ID: b"Tabledown",
                                    self.clip.HTML_FORMAT_ID: build_cf_html(TABLE),
                                    self.clip.WEB_CUSTOM_FORMAT_ID: with_markdown(text)})
        self.assertEqual(extract_cf_html(self.data[self.clip.HTML_FORMAT_ID]), TABLE)
        self.assertTrue(self.clip.read_clipboard()["generated"])
        self.native.EmptyClipboard.assert_called_once()

    def test_unverified_html_or_markdown_fails_once(self):
        for kind in (self.clip.HTML_FORMAT_ID, self.clip.WEB_CUSTOM_FORMAT_ID):
            with self.subTest(kind=kind):
                self.native.EmptyClipboard.reset_mock()
                self.native.GetClipboardData.side_effect = lambda f: b"lost" if f == kind else self.data[f]
                with self.assertRaises(self.clip.ClipboardWriteError):
                    self.clip.write_table_clipboard("test", TABLE)
                self.native.EmptyClipboard.assert_called_once()


class MarkdownActionTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        port.FormulaExportActionPortableTests.setUpClass.__func__(cls)

    _app = port.FormulaExportActionPortableTests._app

    def run_action(self, *, code=excel_formula.SUCCESS, error=None):
        m = self.module
        app = self._app()
        selection = ExcelTableSelection("Book.xlsx", "A", "$A$1:$B$2", 2, 2,
                                        ("물품", "가격", "사과\n(소)", "₩1,000"), ())

        def run(name, target, *, release):
            try:
                target()
            finally:
                release()

        with (mock.patch.object(m, "_start_worker", side_effect=run),
              mock.patch.object(m, "clipboard_change_count", return_value=17),
              mock.patch.object(m, "read_selected_excel_table",
                                return_value=excel_table.ExcelTableResult(code, selection)) as reader,
              mock.patch.object(m, "write_table_clipboard", side_effect=error, return_value=25) as writer,
              mock.patch.object(m, "write_text_only_clipboard") as xml,
              mock.patch.object(m, "read_clipboard") as old, mock.patch.object(m, "log")):
            app.copy_as_markdown(None, None)
        self.assertFalse(app._formula_export_lock.locked())
        old.assert_not_called()
        xml.assert_not_called()
        self.assertIn("is_cancelled", reader.call_args.kwargs)
        if writer.called:
            self.assertEqual(writer.call_args.kwargs["is_cancelled"], app._stop_watcher.is_set)
        if code == excel_formula.SUCCESS and error is None:
            app._show_message_box_async.assert_not_called()
            app._feedback.notify.assert_called_once_with(m.t("markdown_export.success", "ko"), m.t("copy.ready_title", "ko"), generation=25, pending=False)
            return writer, app._feedback.notify.call_args.args[0]
        app._feedback.notify.assert_not_called()
        return writer, app._show_message_box_async.call_args.args[0]

    def test_tray_reads_selection_and_writes_markdown_and_html(self):
        writer, message = self.run_action()
        text, html = writer.call_args.args
        self.assertIn("사과<br>(소)", text)
        self.assertIn("₩1,000", text)
        self.assertIn("mso-data-placement:same-cell", html)
        self.assertEqual(build_cf_html(html).count(b"<!--StartFragment-->"), 1)
        self.assertEqual(writer.call_args.kwargs["expected_change_count"], 17)
        self.assertEqual(message, self.module.t("markdown_export.success", "ko"))

    def test_preserves_new_copy_and_reports_errors(self):
        writer, message = self.run_action(code="display_overflow")
        writer.assert_not_called()
        self.assertEqual(message, self.module.t("table_export.error.display_overflow", "ko"))
        for exc, key in ((self.module.ClipboardChangedError, "clipboard_changed"),
                         (self.module.ClipboardWriteError, "clipboard_write_failed")):
            with self.subTest(error=key):
                _, message = self.run_action(error=exc())
                self.assertEqual(message, self.module.t("markdown_export.error." + key, "ko"))

    def test_shared_gate(self):
        app = self._app()
        with app._formula_export_lock, mock.patch.object(self.module, "clipboard_change_count") as count:
            app.copy_as_markdown(None, None)
        count.assert_not_called()
        self.assertEqual(app._show_message_box_async.call_args.args[0],
                         self.module.t("markdown_export.error.in_progress", "ko"))

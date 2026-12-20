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
        with mock.patch.dict(sys.modules, {"win32clipboard": self.native, "win32con": con,
                                           "pywintypes": SimpleNamespace(error=OSError)}):
            spec.loader.exec_module(self.clip)
        self.clip.clipboard_change_count = lambda: 7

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
              mock.patch.object(m, "read_stable_selected_excel_table",
                                return_value=excel_table.ExcelTableResult(code, selection)) as reader,
              mock.patch.object(m, "write_table_clipboard", side_effect=error) as writer,
              mock.patch.object(m, "write_text_only_clipboard") as xml,
              mock.patch.object(m, "read_clipboard") as old, mock.patch.object(m, "log")):
            app.copy_as_markdown(None, None)
        self.assertFalse(app._formula_export_lock.locked())
        old.assert_not_called()
        xml.assert_not_called()
        self.assertIn("is_cancelled", reader.call_args.kwargs)
        return writer, app._show_message_box_async.call_args.args[0]

    def test_tray_reads_selection_and_writes_markdown_and_html(self):
        writer, message = self.run_action()
        text, html = writer.call_args.args
        self.assertIn("사과<br>(소)", text)
        self.assertIn("₩1,000", text)
        self.assertIn("mso-data-placement:same-cell", html)
        self.assertEqual(build_cf_html(html).count(b"<!--StartFragment-->"), 1)
        self.assertEqual(writer.call_args.kwargs, {"expected_change_count": 17})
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

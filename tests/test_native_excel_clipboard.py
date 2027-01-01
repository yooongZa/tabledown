"""Native Excel owns copy and cut until the user selects an export command."""
import sys
from types import SimpleNamespace
import threading
import unittest
from unittest.mock import Mock, patch

from tablemark.converter.clipboard import convert_clipboard, is_excel_html

TABLE = "<table><tr><th>A</th><th>B</th></tr><tr><td>x</td><td>1</td></tr></table>"
MARKDOWN = "| A | B |\n|---|---|\n| x | 1 |"


def convert(content):
    return convert_clipboard(content, False, drop_key="drop_types", rendered_formats=set())


class ExcelClipboardPolicyTests(unittest.TestCase):
    def test_excel_producer_never_augments_clipboard(self):
        for payload in ({"html": TABLE}, {"text": MARKDOWN}, {"text": "a\tb", "html": TABLE}):
            with self.subTest(payload=payload):
                self.assertIsNone(convert({"native_excel": True, **payload}))

    def test_excel_header_before_fragment_and_utf16(self):
        for signature in ("<meta name=ProgId content=Excel.Sheet>",
                          '<META NAME="Generator" CONTENT = "Microsoft Excel 16">',
                          "<meta content='Excel.Sheet.12' name='ProgId'>"):
            raw = "<html><head>" + signature + "</head><body>" + TABLE + "</body></html>"
            with self.subTest(signature=signature):
                self.assertTrue(is_excel_html(raw.encode("utf-16")))
                self.assertIsNone(convert({"html": raw, "text": "x\t1"}))

    def test_sheets_browser_word_and_markdown_can_still_convert(self):
        for head in ("<meta charset='utf-8'>", '<meta name=Generator content="Microsoft Word 16">',
                     '<html xmlns:x="urn:schemas-microsoft-com:office:excel">'):
            with self.subTest(head=head):
                self.assertIn("| A | B |", convert({"html": head + TABLE})["markdown"])
        self.assertIn("<table", convert({"text": MARKDOWN})["html"])
        self.assertIsNone(convert({"text": MARKDOWN, "html": TABLE}))


@unittest.skipUnless(sys.platform == "darwin", "macOS pasteboard")
class ExcelNativeMacTests(unittest.TestCase):
    def test_watcher_never_materializes_delayed_excel_formats_or_writes(self):
        from tablemark.app import TabledownApp
        target = SimpleNamespace(
            _clipboard_operation_lock=threading.Lock(),
            _converted_clipboard=lambda data: TabledownApp._converted_clipboard(None, data),
        )
        for kind in ("com.microsoft.appbundleid", "com.microsoft.Excel.biff12"):
            pb = Mock()
            pb.types.return_value = [kind, "public.html", "public.utf8-plain-text"]
            pb.stringForType_.side_effect = {"com.microsoft.appbundleid": "com.microsoft.Excel\0"}.__getitem__
            with (self.subTest(kind=kind), patch("tablemark.clipboard.NSPasteboard") as boards,
                  patch("tablemark.app.write_clipboard") as writer,
                  patch("tablemark.app.clipboard_change_count", return_value=55),
                  patch("tablemark.app.log") as logs):
                boards.generalPasteboard.return_value = pb
                self.assertTrue(TabledownApp._augment_clipboard(target))
                writer.assert_not_called()
                pb.clearContents.assert_not_called()
                logs.assert_not_called()
                if kind == "com.microsoft.appbundleid":
                    pb.stringForType_.assert_called_once_with(kind)
                else:
                    pb.stringForType_.assert_not_called()

    def test_markdown_custom_format_failure_is_not_success(self):
        from tablemark.clipboard import write_table_clipboard, ClipboardWriteError
        from tests.test_excel_formula_macos import FakePasteboard

        for error in ("write", "verification"):
            pb = FakePasteboard()
            pb.change_count = 10
            if error == "verification":
                pb.dataForType_ = Mock(return_value=b"wrong")
            with self.subTest(error=error), patch("tablemark.clipboard.NSPasteboard") as boards:
                boards.generalPasteboard.return_value = pb
                if error == "write":
                    with patch("tablemark.clipboard.NSPasteboardItem") as items:
                        item = items.alloc.return_value.init.return_value
                        item.setData_forType_.return_value = False
                        with self.assertRaises(ClipboardWriteError):
                            write_table_clipboard(MARKDOWN, TABLE, expected_change_count=10)
                        item.setData_forType_.assert_called_once()
                        self.assertEqual(pb.clear_count, 0)
                else:
                    with self.assertRaises(ClipboardWriteError):
                        write_table_clipboard(MARKDOWN, TABLE, expected_change_count=10)
                    pb.dataForType_.assert_called_once()
                    self.assertEqual(pb.clear_count, 1)

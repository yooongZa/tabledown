"""macOS converts native Excel tables. Windows keeps Excel's copy and cut state."""
import sys
from types import SimpleNamespace
import threading
import unittest
from unittest.mock import Mock, patch

from tablemark.converter.clipboard import convert_clipboard, is_excel_html

TABLE = "<table><tr><th>A</th><th>B</th></tr><tr><td>x</td><td>1</td></tr></table>"
MARKDOWN = "| A | B |\n|---|---|\n| x | 1 |"
EXCEL_HEAD = '<html><head><meta name=ProgId content=Excel.Sheet></head><body>'


def convert(content):
    return convert_clipboard(content, False, drop_key="drop_types", rendered_formats=set())


class ExcelClipboardPolicyTests(unittest.TestCase):
    def test_default_policy_preserves_native_excel(self):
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
    def test_watcher_converts_excel_once_and_keeps_html_and_web_markdown(self):
        from AppKit import NSPasteboard
        from tablemark.app import TabledownApp
        from tablemark.clipboard import GENERATED_MARKER_TYPES
        from tablemark.web_clipboard import MAC_WEB_CUSTOM_TYPE, with_markdown

        html = (EXCEL_HEAD + "<table>\r\n <col width=80>\r\n <col width=120>\r\n"
                " <tr><td>코드</td><td>금액</td></tr>\r\n"
                " <tr><td>00172</td><td>2,400</td></tr>\r\n</table></body></html>")
        markdown = "\n| 코드 | 금액 |\n| --- | --- |\n| 00172 | 2,400 |\n"
        target = SimpleNamespace(
            _clipboard_operation_lock=threading.Lock(),
            _converted_clipboard=lambda data: TabledownApp._converted_clipboard(None, data),
            _flash_icon_success=Mock(),
        )
        for kind, value in (("com.microsoft.appbundleid", "com.microsoft.Excel"),
                            ("com.microsoft.Excel.biff12", "native-data")):
            with (self.subTest(kind=kind), patch("tablemark.clipboard.NSPasteboard") as boards,
                  patch("tablemark.app.AppHelper.callAfter") as notify, patch("tablemark.app.log")):
                pb = NSPasteboard.pasteboardWithUniqueName()
                self.addCleanup(pb.releaseGlobally)
                boards.generalPasteboard.return_value = pb
                pb.setString_forType_(value, kind)
                pb.setString_forType_(html, "public.html")
                pb.setString_forType_("코드\t금액\n00172\t2,400", "public.utf8-plain-text")
                original = bytes(pb.dataForType_("public.html"))
                self.assertTrue(TabledownApp._augment_clipboard(target))
                self.assertEqual(pb.stringForType_("public.utf8-plain-text"), markdown)
                self.assertEqual(bytes(pb.dataForType_(MAC_WEB_CUSTOM_TYPE)), with_markdown(markdown))
                self.assertEqual(bytes(pb.dataForType_("public.html")), original)
                self.assertEqual(pb.stringForType_(kind), value)
                for marker, expected in GENERATED_MARKER_TYPES.items():
                    self.assertEqual(pb.stringForType_(marker), expected)
                generation = pb.changeCount()
                self.assertTrue(TabledownApp._augment_clipboard(target))
                self.assertEqual(pb.changeCount(), generation)
                notify.assert_called_once()

    def test_excel_html_still_respects_single_table_limits_and_existing_markdown(self):
        from tablemark.app import TabledownApp

        for rows in ("<tr><td>x</td></tr>", "<tr><td>x</td><td>1</td></tr>",
                     "<tr><td>x</td></tr><tr><td>1</td></tr>"):
            with self.subTest(rows=rows):
                html = EXCEL_HEAD + "<table>" + rows + "</table></body></html>"
                self.assertIsNone(TabledownApp._converted_clipboard(None, {"html": html}))
        html = EXCEL_HEAD + TABLE + "</body></html>"
        mismatched = MARKDOWN.replace("|---|---|", "|---|---|---|")
        for extra in ({"generated": True}, {"text": MARKDOWN}, {"text": mismatched}):
            self.assertIsNone(TabledownApp._converted_clipboard(None, {"html": html, **extra}))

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

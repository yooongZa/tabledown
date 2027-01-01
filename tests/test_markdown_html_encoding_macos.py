"""Read generated clipboard HTML through macOS's actual HTML importer."""

import sys
import unittest
from html import escape
from unittest.mock import Mock, patch

if sys.platform == "darwin":
    from AppKit import (
        NSAttributedString,
        NSDocumentTypeDocumentAttribute,
        NSHTMLTextDocumentType,
        NSPasteboard,
        NSPasteboardTypeString,
    )

    from tablemark import clipboard
    from tablemark.app import TabledownApp
    from tablemark.web_clipboard import MAC_WEB_CUSTOM_TYPE, with_markdown
    from tablemark.clipboard import (
        EXPLICIT_EXPORT_MARKER_TYPES,
        HTML_TYPES,
        STRING_TYPES,
        ClipboardChangedError,
        ClipboardWriteError,
        write_clipboard,
        write_table_clipboard,
    )


@unittest.skipUnless(sys.platform == "darwin", "requires macOS HTML importer")
class MarkdownHtmlEncodingTests(unittest.TestCase):
    def test_adjacent_tables_are_separate_markdown_blocks(self):
        sales = "<table><tr><td>매출</td><td>분기</td></tr><tr><td>100</td><td>봄</td></tr></table>"
        costs = "<table><tr><td>비용</td><td>분기</td></tr><tr><td>40</td><td>여름</td></tr></table>"
        expected = (
            "| 매출 | 분기 |\n| --- | --- |\n| 100 | 봄 |\n\n"
            "| 비용 | 분기 |\n| --- | --- |\n| 40 | 여름 |"
        )
        for separator in ("", "<p><br></p>"):
            with self.subTest(separator=separator):
                html = (
                    '<html xmlns:o="urn:schemas-microsoft-com:office:office">'
                    f"<body>{sales}{separator}{costs}</body></html>"
                )
                update = TabledownApp._converted_clipboard(None, {"html": html})
                self.assertEqual(update["markdown"].strip(), expected)
                self.assertEqual(update["text"], update["markdown"])
                self.assertTrue(HTML_TYPES.isdisjoint(update["drop_types"]))

    def test_advertised_html_must_be_readable_before_replacing_the_board(self):
        pb = Mock()
        pb.types.return_value = ["public.html", "public.utf8-plain-text"]
        pb.pasteboardItems.return_value = [pb]
        pb.stringForType_.return_value = pb.dataForType_.return_value = None
        with patch.object(clipboard, "NSPasteboard") as boards:
            boards.generalPasteboard.return_value = pb
            with self.assertRaises(clipboard.ClipboardReadError):
                clipboard.read_clipboard()
            with self.assertRaises(clipboard.ClipboardReadError):
                write_clipboard(text="new", mark_generated=True)
        pb.clearContents.assert_not_called()

    def test_optional_third_party_format_refusal_does_not_block_the_verified_table(self):
        with (patch.object(clipboard, "NSPasteboard") as boards,
              patch.object(clipboard, "NSPasteboardItem") as items):
            pb = boards.generalPasteboard.return_value
            pb.types.return_value = ["public.html", "org.example.private", "org.example.allowed"]
            pb.pasteboardItems.return_value = [pb]
            pb.dataForType_.side_effect = lambda kind: kind.encode()
            pb.changeCount.return_value = pb.clearContents.return_value = 9
            pb.stringForType_.side_effect = lambda kind: "new" if kind in STRING_TYPES else "Tabledown"
            item = items.alloc.return_value.init.return_value
            for refusal in (False, ValueError("unsupported")):
                def accept(data, kind):
                    if kind != "org.example.private":
                        return True
                    if isinstance(refusal, Exception):
                        raise refusal
                    return refusal
                item.setData_forType_.side_effect = accept
                write_clipboard(text="new", mark_generated=True)
                item.setData_forType_.assert_any_call(b"org.example.allowed", "org.example.allowed")
            self.assertEqual(pb.writeObjects_.call_count, 2)

    def test_plain_text_is_required_for_an_html_only_update_and_newer_copies_win(self):
        with patch.object(clipboard, "NSPasteboard") as boards:
            pb = boards.generalPasteboard.return_value
            pb.types.return_value = ["public.utf8-plain-text"]
            pb.pasteboardItems.return_value = [pb]
            pb.dataForType_.return_value = None
            with self.assertRaises(clipboard.ClipboardReadError):
                write_clipboard(html="<table/>")
            pb.clearContents.assert_not_called()
            pb.changeCount.return_value = pb.clearContents.return_value = 9
            pb.stringForType_.return_value = "<table/>"
            pb.dataForType_.side_effect = [b"source", b"lost"]
            with self.assertRaises(ClipboardWriteError):
                write_clipboard(html="<table/>")
            pb.dataForType_.side_effect = [b"source", b"newer"]
            pb.changeCount.side_effect = [9, 10]
            with self.assertRaises(ClipboardChangedError):
                write_clipboard(html="<table/>")
            self.assertEqual(pb.writeObjects_.call_count, 2)

    def test_legacy_html_is_read_when_the_canonical_alias_is_missing(self):
        with patch.object(clipboard, "NSPasteboard") as boards:
            pb = boards.generalPasteboard.return_value
            pb.types.return_value = [clipboard.LEGACY_HTML_TYPE]
            pb.stringForType_.side_effect = lambda k: "<table/>" if k == clipboard.LEGACY_HTML_TYPE else None
            self.assertEqual(clipboard.read_clipboard(), {"html": "<table/>"})

    def test_automatic_write_prepares_html_and_text_before_clearing(self):
        board = NSPasteboard.pasteboardWithUniqueName()
        try:
            html = "<table><tr><td>한글</td></tr></table>"
            board.setString_forType_(html, "public.html")
            board.setString_forType_("old", "public.utf8-plain-text")
            generation = board.changeCount()
            for field in ("setString_forType_", "setData_forType_"):
                with (self.subTest(field=field),
                      patch.object(clipboard, "NSPasteboard") as boards,
                      patch.object(clipboard, "NSPasteboardItem") as items):
                    boards.generalPasteboard.return_value = board
                    item = items.alloc.return_value.init.return_value
                    getattr(item, field).return_value = False
                    with self.assertRaises(ClipboardWriteError):
                        write_clipboard(text="new", mark_generated=True, expected_change_count=generation)
                    self.assertEqual(board.changeCount(), generation)
                    self.assertEqual(board.stringForType_("public.html"), html)
                    self.assertEqual(board.stringForType_("public.utf8-plain-text"), "old")
        finally:
            board.releaseGlobally()

    def test_automatic_write_readback_or_publication_failure_never_retries(self):
        for fail in ("write", "text", "marker", "html"):
            with self.subTest(fail=fail), patch.object(clipboard, "NSPasteboard") as boards:
                pb = boards.generalPasteboard.return_value
                pb.types.return_value = ["public.html"]
                pb.pasteboardItems.return_value = [pb]
                pb.dataForType_.side_effect = [b"original", b"missing" if fail == "html" else b"original"]
                pb.stringForType_.side_effect = lambda k: (
                    ("lost" if fail == "text" else "new") if k in STRING_TYPES
                    else "missing" if fail == "marker" else "Tabledown"
                )
                pb.writeObjects_.return_value = fail != "write"
                pb.changeCount.return_value = pb.clearContents.return_value = 4
                with self.assertRaises(ClipboardWriteError):
                    write_clipboard(text="new", mark_generated=True)
                pb.clearContents.assert_called_once()
                pb.writeObjects_.assert_called_once()

    def test_browser_markdown_keeps_original_html_and_native_formats(self):
        from tablemark.web_clipboard import MAC_WEB_CUSTOM_TYPE, with_markdown
        html = '<table>\r\n <tr><td>항목</td><td>값</td></tr>\r\n <tr><td>A</td><td>한글 🙂</td></tr>\r\n</table>'
        update = TabledownApp._converted_clipboard(None, {"html": html})
        pasteboard = NSPasteboard.pasteboardWithUniqueName()
        try:
            pasteboard.setString_forType_(html, "public.html")
            pasteboard.setString_forType_("native-data", "test.excel-native")
            original_html = bytes(pasteboard.dataForType_("public.html"))
            with patch("tablemark.clipboard.NSPasteboard") as pasteboards:
                pasteboards.generalPasteboard.return_value = pasteboard
                # A plain spreadsheet table carries its own text/markdown payload.
                self.assertEqual(update["markdown"], update["text"])
                write_clipboard(**update, mark_generated=True,
                                expected_change_count=int(pasteboard.changeCount()))
            self.assertEqual(bytes(pasteboard.dataForType_("public.html")), original_html)
            self.assertEqual(pasteboard.stringForType_("test.excel-native"), "native-data")
            self.assertEqual(bytes(pasteboard.dataForType_(MAC_WEB_CUSTOM_TYPE)),
                             with_markdown(update["text"]))
            with patch("tablemark.clipboard.NSPasteboard") as pasteboards:
                pasteboards.generalPasteboard.return_value = pasteboard
                with self.assertRaises(ClipboardChangedError):
                    write_clipboard(text="stale", markdown="stale", expected_change_count=-1)
            self.assertEqual(bytes(pasteboard.dataForType_(MAC_WEB_CUSTOM_TYPE)),
                             with_markdown(update["text"]))
        finally:
            pasteboard.releaseGlobally()

    def test_automatic_markdown_text_only_recopy_preserves_cells_in_native_import(self):
        values = [r"x\|y", r"\*", r"\\", "&copy;", "&lt;", "<br>", "한글 🍎"]
        html = "<table><tr><th>값</th><th>확인</th></tr>" + "".join(
            "<tr><td>" + escape(value) + "</td><td>tail</td></tr>"
            for value in values
        ) + "</table>"
        automatic = TabledownApp._converted_clipboard(None, {"html": html})
        self.assertTrue(HTML_TYPES.isdisjoint(automatic["drop_types"]))
        markdown = automatic["text"]
        update = TabledownApp._converted_clipboard(None, {"text": markdown})
        self.assertIsNotNone(update)
        self.assertEqual(update["text"], markdown)
        expected = ["값", "확인"] + [cell for value in values for cell in (value, "tail")]

        pasteboard = NSPasteboard.pasteboardWithUniqueName()
        try:
            with patch("tablemark.clipboard.NSPasteboard") as pasteboards:
                pasteboards.generalPasteboard.return_value = pasteboard
                write_clipboard(**update, mark_generated=True)
            self.assertEqual(str(pasteboard.stringForType_(NSPasteboardTypeString)), markdown)
            for html_type in sorted(HTML_TYPES):
                with self.subTest(html_type=html_type):
                    value, _, error = (
                        NSAttributedString.alloc()
                        .initWithData_options_documentAttributes_error_(
                            pasteboard.dataForType_(html_type),
                            {NSDocumentTypeDocumentAttribute: NSHTMLTextDocumentType},
                            None,
                            None,
                        )
                    )
                    self.assertIsNone(error)
                    self.assertIsNotNone(value)
                    self.assertEqual(str(value.string()).splitlines(), expected)
        finally:
            pasteboard.releaseGlobally()

    def test_clipboard_html_preserves_unicode_in_native_rich_text_import(self):
        markdown = (
            "| 항목 | 값 |\n| --- | --- |\n"
            "| 한글 확인 | 사과 🍎 |\n"
            '| 특수문자 | A&B <태그> "인용" |\n'
            "| 줄바꿈 | 첫째<br>둘째 |\n"
            "| English | 123 |"
        )
        expected = [
            "항목", "값", "한글 확인", "사과 🍎",
            "특수문자", 'A&B <태그> "인용"', "줄바꿈", "첫째", "둘째",
            "English", "123",
        ]
        update = TabledownApp._converted_clipboard(None, {"text": markdown})
        self.assertEqual(update["text"], markdown)

        # Exercise the production writer without changing the user's clipboard.
        pasteboard = NSPasteboard.pasteboardWithUniqueName()
        try:
            with patch("tablemark.clipboard.NSPasteboard") as pasteboards:
                pasteboards.generalPasteboard.return_value = pasteboard
                write_clipboard(**update, mark_generated=True)
            self.assertEqual(
                str(pasteboard.stringForType_(NSPasteboardTypeString)), markdown
            )
            for html_type in sorted(HTML_TYPES):
                with self.subTest(html_type=html_type):
                    # A stringForType roundtrip cannot detect a rich-text reader
                    # guessing the wrong encoding. Let AppKit decode raw data
                    # without supplying an out-of-band character encoding.
                    value, _, error = (
                        NSAttributedString.alloc()
                        .initWithData_options_documentAttributes_error_(
                            pasteboard.dataForType_(html_type),
                            {NSDocumentTypeDocumentAttribute: NSHTMLTextDocumentType},
                            None,
                            None,
                        )
                    )
                    self.assertIsNone(error)
                    self.assertIsNotNone(value)
                    self.assertEqual(str(value.string()).splitlines(), expected)
        finally:
            pasteboard.releaseGlobally()

    def test_explicit_table_preserves_unicode_merge_and_breaks_in_native_import(self):
        markdown = (
            "| 항목 | 값 |\n| --- | --- |\n"
            "| 한글 🍎 | 첫째<br>둘째 |\n|  | A&B <태그> |"
        )
        html = (
            '<meta charset="utf-8"><table>'
            "<tr><th>항목</th><th>값</th></tr>"
            '<tr><td rowspan="2">한글 🍎</td><td>첫째<br>둘째</td></tr>'
            "<tr><td>A&amp;B &lt;태그&gt;</td></tr></table>"
        )
        stale_types = {
            "com.microsoft.Excel.biff12", "public.png", "public.rtf"
        }
        pasteboard = NSPasteboard.pasteboardWithUniqueName()
        try:
            pasteboard.declareTypes_owner_(sorted(stale_types), None)
            for pb_type in stale_types:
                pasteboard.setString_forType_("old synthetic copy", pb_type)
            generation = int(pasteboard.changeCount())
            with patch("tablemark.clipboard.NSPasteboard") as pasteboards:
                pasteboards.generalPasteboard.return_value = pasteboard
                write_table_clipboard(
                    markdown, html, expected_change_count=generation
                )

            self.assertEqual(
                {str(pb_type) for pb_type in pasteboard.types()},
                STRING_TYPES | HTML_TYPES | set(EXPLICIT_EXPORT_MARKER_TYPES) | {MAC_WEB_CUSTOM_TYPE},
            )
            self.assertEqual(bytes(pasteboard.dataForType_(MAC_WEB_CUSTOM_TYPE)), with_markdown(markdown))
            for pb_type in stale_types:
                self.assertIsNone(pasteboard.dataForType_(pb_type))
            for pb_type in STRING_TYPES:
                self.assertEqual(str(pasteboard.stringForType_(pb_type)), markdown)
            for pb_type, expected in EXPLICIT_EXPORT_MARKER_TYPES.items():
                self.assertEqual(str(pasteboard.stringForType_(pb_type)), expected)
            for html_type in HTML_TYPES:
                with self.subTest(html_type=html_type):
                    self.assertEqual(str(pasteboard.stringForType_(html_type)), html)
                    value, _, error = (
                        NSAttributedString.alloc()
                        .initWithData_options_documentAttributes_error_(
                            pasteboard.dataForType_(html_type),
                            {NSDocumentTypeDocumentAttribute: NSHTMLTextDocumentType},
                            None,
                            None,
                        )
                    )
                    self.assertIsNone(error)
                    self.assertIsNotNone(value)
                    self.assertEqual(
                        str(value.string()).splitlines(),
                        ["항목", "값", "한글 🍎", "첫째", "둘째", "A&B <태그>"],
                    )
        finally:
            pasteboard.releaseGlobally()

    def test_explicit_table_can_omit_generated_markers(self):
        pasteboard = NSPasteboard.pasteboardWithUniqueName()
        try:
            with patch("tablemark.clipboard.NSPasteboard") as pasteboards:
                pasteboards.generalPasteboard.return_value = pasteboard
                write_table_clipboard("한글", "<table></table>", mark_generated=False)
            self.assertEqual(
                {str(pb_type) for pb_type in pasteboard.types()},
                STRING_TYPES | HTML_TYPES,
            )
        finally:
            pasteboard.releaseGlobally()

    def test_explicit_table_keeps_newer_copy_when_generation_changed(self):
        pasteboard = NSPasteboard.pasteboardWithUniqueName()
        try:
            original_generation = int(pasteboard.changeCount())
            pasteboard.clearContents()
            pasteboard.declareTypes_owner_([NSPasteboardTypeString], None)
            pasteboard.setString_forType_("new synthetic copy", NSPasteboardTypeString)
            newer_generation = int(pasteboard.changeCount())
            with patch("tablemark.clipboard.NSPasteboard") as pasteboards:
                pasteboards.generalPasteboard.return_value = pasteboard
                with self.assertRaisesRegex(ClipboardChangedError, "^clipboard_changed$"):
                    write_table_clipboard(
                        "older export", "<table></table>",
                        expected_change_count=original_generation,
                    )
            self.assertEqual(int(pasteboard.changeCount()), newer_generation)
            self.assertEqual(
                str(pasteboard.stringForType_(NSPasteboardTypeString)),
                "new synthetic copy",
            )
        finally:
            pasteboard.releaseGlobally()

    @staticmethod
    def _mock_pasteboard():
        from tests.test_excel_formula_macos import FakePasteboard

        pasteboard = Mock()
        data = pasteboard.values = {}
        pasteboard.changeCount.return_value = 17
        pasteboard.clearContents.side_effect = lambda: data.clear() or 17
        pasteboard.writeObjects_.side_effect = lambda items: FakePasteboard.writeObjects_(pasteboard, items)
        pasteboard.dataForType_.side_effect = data.get

        def write(value, pb_type):
            data[pb_type] = value
            return True

        pasteboard.setString_forType_.side_effect = write
        pasteboard.stringForType_.side_effect = data.get
        return pasteboard, data

    def test_explicit_writer_returns_only_the_verified_generation(self):
        pasteboard, _ = self._mock_pasteboard()
        with patch.object(clipboard, "NSPasteboard") as boards:
            boards.generalPasteboard.return_value = pasteboard
            self.assertEqual(clipboard.write_text_only_clipboard("new", expected_change_count=17), 17)
            pasteboard.changeCount.side_effect = [17, 17, 17, 18]
            with self.assertRaises(ClipboardChangedError):
                clipboard.write_text_only_clipboard("new", expected_change_count=17)

    def test_explicit_table_rechecks_generation_immediately_before_clear(self):
        pasteboard, _ = self._mock_pasteboard()
        pasteboard.changeCount.side_effect = [17, 18]
        with patch("tablemark.clipboard.NSPasteboard") as pasteboards:
            pasteboards.generalPasteboard.return_value = pasteboard
            with self.assertRaisesRegex(ClipboardChangedError, "^clipboard_changed$"):
                write_table_clipboard("new", "<table></table>", expected_change_count=17)
        pasteboard.clearContents.assert_not_called()
        pasteboard.writeObjects_.assert_not_called()
        pasteboard.setString_forType_.assert_not_called()

    def test_explicit_table_reports_false_write_for_every_format_without_retry(self):
        for failed_type in STRING_TYPES | HTML_TYPES | set(EXPLICIT_EXPORT_MARKER_TYPES):
            with self.subTest(failed_type=failed_type):
                pasteboard, data = self._mock_pasteboard()

                def write(value, pb_type):
                    if pb_type == failed_type:
                        return False
                    data[pb_type] = value
                    return True

                pasteboard.setString_forType_.side_effect = write
                with patch("tablemark.clipboard.NSPasteboard") as pasteboards:
                    pasteboards.generalPasteboard.return_value = pasteboard
                    with self.assertRaisesRegex(ClipboardWriteError, "^clipboard_write_failed$"):
                        write_table_clipboard("한글", "<table></table>")
                pasteboard.clearContents.assert_called_once()
                pasteboard.stringForType_.assert_not_called()
                self.assertEqual(
                    sum(call.args[1] == failed_type for call in pasteboard.setString_forType_.call_args_list),
                    1,
                )

    def test_explicit_table_reports_missing_or_different_readback_for_every_format(self):
        for failed_type in STRING_TYPES | HTML_TYPES | set(EXPLICIT_EXPORT_MARKER_TYPES):
            for incorrect_value in (None, "different synthetic content"):
                with self.subTest(failed_type=failed_type, missing=incorrect_value is None):
                    pasteboard, data = self._mock_pasteboard()
                    pasteboard.stringForType_.side_effect = (
                        lambda pb_type: incorrect_value if pb_type == failed_type else data.get(pb_type)
                    )
                    with patch("tablemark.clipboard.NSPasteboard") as pasteboards:
                        pasteboards.generalPasteboard.return_value = pasteboard
                        with self.assertRaisesRegex(ClipboardWriteError, "^clipboard_write_failed$"):
                            write_table_clipboard("한글", "<table></table>")
                    pasteboard.clearContents.assert_called_once()

    def test_explicit_table_hides_system_exception_contents_and_does_not_retry(self):
        for method in (
            "changeCount", "clearContents", "writeObjects_",
            "setString_forType_", "stringForType_",
        ):
            with self.subTest(method=method):
                pasteboard, _ = self._mock_pasteboard()
                getattr(pasteboard, method).side_effect = RuntimeError("private clipboard contents")
                with patch("tablemark.clipboard.NSPasteboard") as pasteboards:
                    pasteboards.generalPasteboard.return_value = pasteboard
                    with self.assertRaisesRegex(ClipboardWriteError, "^clipboard_write_failed$"):
                        write_table_clipboard("한글", "<table></table>", expected_change_count=17)
                self.assertLessEqual(pasteboard.clearContents.call_count, 1)


if __name__ == "__main__":
    unittest.main()

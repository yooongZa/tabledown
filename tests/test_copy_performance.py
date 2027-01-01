"""Direct Excel grids must agree with the structural HTML path."""
import unittest
from unittest.mock import patch

from tablemark import excel_table as table
from tablemark.converter import html_to_md
from tablemark.converter.clipboard import convert_clipboard, markdown_paste_block
from tablemark.converter.table_xml import TableXmlTooLargeError
from tablemark.excel_formula import ExcelFormulaError, _absolute_address


class DirectGridTests(unittest.TestCase):
    def selection(self, rows, cols, merges=()):
        samples = (
            "머리", "A", None, "ß", "👨‍👩‍👧‍👦", "  3.5  ", "  ", " x\n   \nY",
            "\u00a0", "\u3000", "\v", " \t ", "\f", "\t\n   ", "A\rB\r\nC",
            "|[]~\\_*\x60", "<br>&amp;", "\ue000", "\ue001d", "a\n\nb", "", "#N/A",
            "Order #1", "###", "\n \t\n", "공백   유지", "<!-- tag -->",
        )
        values = tuple(samples[i % len(samples)] for i in range(rows * cols))
        return table.ExcelTableSelection(
            "Book.xlsx", "열", _absolute_address(3, 2, 2 + rows, 1 + cols),
            rows, cols, values, merges,
        )

    def test_text_and_excel_html_at_grid_boundary_and_limit(self):
        for rows, cols in ((7, 9), (8, 8), (64, 1), (1, 64), (625, 16)):
            s = self.selection(rows, cols)
            for fill in (False, True):
                with self.subTest(rows=rows, cols=cols, fill=fill):
                    expected = markdown_paste_block(html_to_md.html_table_to_markdown(
                        table.excel_table_selection_to_html(s),
                        fill_merged_headers=fill, preserve_layout=True,
                    ))
                    text, html = table.excel_table_selection_to_markdown(s, fill_blanks=fill, html_fragment=True)
                    self.assertEqual(text, expected)
                    self.assertEqual(html, table.excel_table_selection_to_html(
                        s, for_excel_paste=True, fragment_markers=False))

    def test_avoids_html_parse_and_still_enforces_combined_budget(self):
        s = self.selection(16, 16)
        with patch.object(table, "html_table_to_markdown", side_effect=AssertionError("reparsed")):
            for fragment in (False, True):
                options = dict(fill_blanks=True, html_fragment=fragment)
                result = table.excel_table_selection_to_markdown(s, **options)
                budget = sum(len(v.encode("utf-8")) for v in result)
                self.assertEqual(table.excel_table_selection_to_markdown(s, **options, max_bytes=budget), result)
                with self.assertRaises(TableXmlTooLargeError):
                    table.excel_table_selection_to_markdown(s, **options, max_bytes=budget - 1)

    def test_merged_grid_keeps_layout_path(self):
        s = self.selection(16, 16, ("$B$3:$D$3", "$B$5:$B$6"))
        with patch.object(table, "displayed_values_to_markdown", side_effect=AssertionError("lost merge")):
            _, html = table.excel_table_selection_to_markdown(s, fill_blanks=True)
        self.assertIn('colspan="3"', html)
        self.assertIn('rowspan="2"', html)

    def test_external_identity_and_hash_validation(self):
        identity = "'[O''Brien.xlsx]Price ! 1'!$B$3:$C$4"
        grid = [["Order #1", "#N/A"], ["", "\ue000\ue001"]]
        payload = ["ok_table_v2", identity, "2", "2", "grid", grid, []]
        result = table.parse_excel_table_result(payload)
        self.assertEqual((result.workbook, result.sheet, result.address),
                         ("O'Brien.xlsx", "Price ! 1", "$B$3:$C$4"))
        self.assertEqual(result.values, ("Order #1", "#N/A", None, "\ue000\ue001"))
        with patch.object(table, "MAX_VALUE_CHARACTERS", 4), self.assertRaisesRegex(ExcelFormulaError, "too_much_text"):
            table.parse_excel_table_result(payload)
        for index, value in (
            (1, "book!$B$3:$C$4"), (1, "[a.xlsx]Sheet!$B$3"), (1, "[a.xlsx]!$B$3:$C$4"),
            (1, "[]Sheet!$B$3:$C$4"), (2, "1"), (3, "3"), (4, "vvvv"),
            (5, [["a", "b"], ["c"]]), (5, [["a", "b"], ["c", 0]]),
            (5, [["a", "b"], ["c", "###"]]), (5, ["a", "b", "c", "d"]),
            (6, ["$B$2:$B$3"]), (6, ["$B$3:$B$4", "$B$3:$C$3"]),
        ):
            with self.subTest(index=index, value=value), self.assertRaises(ExcelFormulaError):
                table.parse_excel_table_result([*payload[:index], value, *payload[index + 1:]])

    def test_literal_hashes_require_raw_text_at_every_matching_coordinate(self):
        grid = [["head", "##"], ["#N/A", "###"]]
        identity = "'[Sales [1].xlsx]Week ! 2'!$A$1:$B$2"

        def read(checked):
            return table.parse_excel_table_result(
                ["ok_table_v2", identity, "2", "2", "checked_grid", [grid, checked], []]
            )

        result = read([["2", "##"], ["4", "###"]])
        self.assertEqual((result.workbook, result.sheet), ("Sales [1].xlsx", "Week ! 2"))
        self.assertEqual(result.values, ("head", "##", "#N/A", "###"))
        for checked in ([], [["2", "##"]], [["2", "##"], ["3", "###"]],
                        [["2", 10], ["4", "###"]], [["2", "##"], ["4", "##"]],
                        [["2", "##"], ["2", "##"]], [["2", "##"], ["4"]]):
            with self.subTest(checked=checked), self.assertRaises(ExcelFormulaError):
                read(checked)

    def test_legacy_script_and_current_compact_text_match(self):
        data = ["bvvv", "\ue000###\ue000a\ue001db\ue000끝", []]
        old = ["ok_table_v1", "A.xlsx", "S", "$A$1:$B$2", "2", "2", *data]
        new = ["ok_table_v2", "[A.xlsx]S!$A$1:$B$2", "2", "2", *data]
        self.assertEqual(table.parse_excel_table_result(old), table.parse_excel_table_result(new))


class ClipboardHTMLTests(unittest.TestCase):
    def test_bare_html_is_parsed_once_and_original_preserved(self):
        source = ("<html><head><title>unused</title></head><body><table>"
                  "<tr><td>Name</td><td>Score</td></tr><tr><td>A &amp; B</td><td>1</td></tr>"
                  "</table></body></html>")
        content = {"html": source, "text": "a\tb"}
        with patch.object(html_to_md, "BeautifulSoup", wraps=html_to_md.BeautifulSoup) as parse:
            result = convert_clipboard(content, False, drop_key="drop", rendered_formats=set())
        parse.assert_called_once()
        self.assertEqual(result["text"], "\n| Name | Score |\n| --- | --- |\n| A &amp; B | 1 |\n")
        self.assertEqual(content["html"], source)
        self.assertNotIn("html", result)

    def test_body_nested_adjacent_and_invalid_tables(self):
        tiny = "<table><tr><td>1</td></tr></table>"
        self.assertEqual(html_to_md.clipboard_tables(tiny, False), (False, None))
        self.assertEqual(html_to_md.clipboard_tables("body" + tiny, False), (True, None))
        self.assertEqual(html_to_md.clipboard_tables(tiny + "<table></table>", False), (False, None))
        multi = html_to_md.clipboard_tables(tiny + tiny, False)[1]
        self.assertEqual(multi, "| 1 |\n| --- |\n\n| 1 |\n| --- |")
        nested = "<table><tr><td>" + tiny + "</td></tr></table>"
        self.assertNotIn("\n\n", html_to_md.clipboard_tables(nested, False)[1] or "")

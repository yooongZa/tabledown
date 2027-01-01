"""Regression properties for Excel selection, table hierarchy and formula exports."""

from dataclasses import replace
from decimal import Decimal
import unittest
from unittest.mock import patch
import xml.etree.ElementTree as ET

from bs4 import BeautifulSoup
from hypothesis import example, given, strategies as st

from tablemark import excel_formula as mac, excel_table as table
from tablemark.converter import formula_export as fx
from tablemark.converter.html_to_md import MultipleTablesError, html_table_to_model, html_table_to_markdown
from tablemark.converter.md_to_tsv import markdown_table_to_rows
from tablemark.converter.table_xml import TableXmlTooLargeError, model_to_xml, table_xml_to_model
from windows.tabledown_windows import excel_formula as win

value = st.text(alphabet="AZ한🙂#&'< >\t\n0123", max_size=18)
label = st.text(alphabet="A한🙂㈜（ㆍ＿& %012", max_size=7)
row_number = st.integers(1, 1048576)


class TableExportProperties(unittest.TestCase):
    @given(label, label, value, st.integers(2, 6))
    @example("㈜", "", "한🙂", 2)
    def test_key_names_blank_ancestors_and_duplicate_leaves(self, key, leaf, text, count):
        """833544e, c3d0d46, 5e66108. Expat must read all values and intermediate groups."""
        headers = [["", "", ""], [key, "중간", "중간"], [key, leaf, leaf]]
        rows = [[str(i), text, str(i + 1)] for i in range(count)]
        xml = model_to_xml(headers, rows)
        root = ET.fromstring(xml)
        self.assertEqual(root.tag, "표")
        self.assertEqual(table_xml_to_model(xml)[1], rows)
        for group in root.findall(".//행/열그룹[@이름='중간']"):
            self.assertEqual(group.get("이름"), "중간")
            self.assertEqual([(c.get("n"), c.get("i")) for c in group], [(leaf, "2"), (leaf, "3")])
        self.assertEqual(len(root.findall(".//행/열그룹[@이름='중간']")), count)
        limit = len(xml.encode())
        self.assertEqual(model_to_xml(headers, rows, max_bytes=limit), xml)
        with self.assertRaises(TableXmlTooLargeError):
            model_to_xml(headers, rows, max_bytes=limit - 1)

    @given(st.integers(1, 5), st.integers(1, 5), st.integers(1, 4))
    def test_titles_full_width_body_and_rightmost_blanks(self, width, body_rows, title_rows):
        """be55635, 1a67820. Single columns, body-wide merges and empty end columns survive."""

        def merged(text):
            return f'<tr><td colspan="{width}">{text}</td></tr>'

        titles = [f"title{i}" for i in range(title_rows)]
        body = [f"v{i}" for i in range(body_rows)]
        values = ["H"] + [""] * (width - 1)
        head = "<tr>" + "".join(f"<td>{v}</td>" for v in values) + "</tr>"
        xml_input = "<table>" + "".join(map(merged, titles)) + head + "".join(map(merged, body)) + "</table>"
        if width > 1:
            self.assertEqual(html_table_to_model(xml_input), ([values], [[v] * width for v in body]))
        else:
            self.assertEqual(
                html_table_to_model(xml_input), ([[titles[0]]], [[v] for v in titles[1:] + values + body])
            )
        for html in (xml_input + xml_input, f"<table><tr><td>{xml_input}</td></tr></table>"):
            with self.assertRaises(MultipleTablesError):
                html_table_to_model(html)

    @given(st.lists(st.booleans(), min_size=1, max_size=9), st.integers(1, 80))
    def test_fill_only_changes_missing_category_and_records_its_sheet_address(self, gaps, start):
        """258f413, 5e66108. Count inferred values at their original sheet offsets."""
        categories = ["G"] + [None if gap else f"G{i}" for i, gap in enumerate(gaps)]
        rows = [("group", "item", "value")] + [(v, f"item{i}", None) for i, v in enumerate(categories)]
        selection = table.ExcelTableSelection(
            "book",
            "sheet",
            f"$D${start}:$F${start + len(rows) - 1}",
            len(rows),
            3,
            tuple(v for row in rows for v in row),
            (),
        )
        for fill in (False, True):
            xml = table.excel_table_selection_to_xml(selection, fill_blanks=fill)
            root = ET.fromstring(xml)
            addresses = [f"$D${start + i + 1}" for i, v in enumerate(categories) if fill and v is None]
            self.assertEqual(root.get("빈칸채움셀").split(), addresses)
            self.assertEqual(root.get("빈칸채움수"), str(len(addresses)))
            expected = []
            last = ""
            for i, v in enumerate(categories):
                last = v or last
                expected.append([last if fill else v or "", f"item{i}", ""])
            self.assertEqual(table_xml_to_model(xml)[1], expected)

    @given(st.integers(2, 6), st.integers(2, 6), st.integers(1, 5))
    def test_explicit_merge_extent_spaces_and_excel_breaks(self, height, width, spaces):
        """2308911, e07dcfa. Fully covered rows and trailing columns occupy the selected rectangle."""
        end = chr(64 + width)
        addr = f"$A$1:${end}${height}"
        text = "A" + " " * spaces + "한\n🙂"
        selection = table.ExcelTableSelection(
            "b", "s", addr, height, width, (text,) + (None,) * (height * width - 1), (addr,)
        )
        structural = table.excel_table_selection_to_html(selection)
        rows = markdown_table_to_rows(html_table_to_markdown(structural, preserve_layout=True))
        expected = [[""] * width for _ in range(height)]
        expected[0][0] = text
        self.assertEqual(rows, expected)
        html = table.excel_table_selection_to_html(selection, for_excel_paste=True)
        soup = BeautifulSoup(html, "html.parser")
        self.assertEqual((int(soup.td["rowspan"]), int(soup.td["colspan"])), (height, width))
        self.assertIn("<!--StartFragment-->", html)
        self.assertIn("&#160;" * spaces, html)
        self.assertIn("mso-data-placement:same-cell", soup.br["style"])
        size = len(html.encode())
        self.assertEqual(
            table.excel_table_selection_to_html(selection, for_excel_paste=True, max_output_bytes=size), html
        )
        with self.assertRaises(TableXmlTooLargeError):
            table.excel_table_selection_to_html(selection, for_excel_paste=True, max_output_bytes=size - 1)


class FormulaProperties(unittest.TestCase):
    @given(row_number, row_number, st.sampled_from([" ", "\t", ""]), st.integers(-50, 50))
    def test_only_actual_static_addresses_are_read(self, row, other, gap, exponent):
        """2b19bf5, 5e66108, 13f4a10. Each unsupported expression gets its own reason."""
        anchor = f"C{row}"
        quoted = f'"A{other}:Z{other}"'
        cases = [
            (f"IFERROR(1E{exponent:+d},#DIV/0!)+LEN({quoted})", ()),
            ("LET(amount,1,amount)+LAMBDA(arg,arg)(0)", ()),
            (f"'단가 표'!A{gap}:{gap}Z", ("whole_row_or_column_reference",)),
            (f"Jan:Mar!B{other}{gap}:{gap}D{other}", ("three_dimensional_reference",)),
            (f"자료B{other}항목", ("defined_name_or_unsupported_syntax",)),
            (f"Sheet2!E{other}#", ("spill_reference",)),
            (f"#REF!B{other}", ("invalid_a1_reference",)),
        ]
        for expr, expected in cases:
            targets, issues = fx.analyze_formula_references("=" + anchor + "+" + expr, "Sheet1")
            self.assertEqual([(t.sheet, t.address) for t in targets], [("Sheet1", f"$C${row}")], expr)
            self.assertEqual(issues, expected, expr)
        calc = f"=SUM(A{row}{gap}:{gap}INDEX(B1:B{other},1))"
        targets, issues = fx.analyze_formula_references(calc, "Sheet1")
        self.assertIn("calculated_range_reference", issues)
        self.assertNotIn(f"$A${row}:$B${other}", [t.address for t in targets])

    @given(st.integers(-999999, 999999), st.integers(-15, 15))
    def test_native_numbers_expand_but_literal_text_keeps_its_spelling(self, mantissa, exponent):
        """2b19bf5. Number/text typing applies equally to results and referenced cells."""
        literal = f"{mantissa}E{exponent:+d}"
        expected = Decimal(literal)
        native, kind = win._typed_value(expected)
        self.assertEqual(kind, "number")
        self.assertEqual(native, fx.normalize_excel_number_text(literal))
        self.assertEqual(Decimal(native), expected)
        self.assertNotIn("e", native.lower())
        self.assertEqual(win._typed_value(literal), (literal, "text"))

    @given(
        st.lists(st.lists(st.integers(1, 6), min_size=1, max_size=5), min_size=1, max_size=4),
        st.integers(0, 6),
        st.sets(st.integers(1, 6), max_size=3),
    )
    def test_reference_order_failure_reason_and_budget_per_unique_target(self, owners, budget, failures):
        """789245b, 5e66108. A failed read counts once and only affects its actual owners."""
        cells = tuple(
            fx.ExcelSelectionCell(f"$A${i}", "1", "=" + "+".join(f"B{n}" for n in refs))
            for i, refs in enumerate(owners, 1)
        )
        selection = fx.ExcelFormulaSelection("book", "Sheet1", f"$A$1:$A${len(cells)}", len(cells), 1, cells)
        order = list(dict.fromkeys(n for refs in owners for n in refs))
        attempted = order[:budget]

        def read(book, target, limit, inputs=None):
            self.assertIsNone(inputs)  # This exercises direct references without recursive tracing.
            n = int(target.address.split("$")[-1])
            if n in failures:
                raise OSError("unreadable coordinate")
            return fx.ExcelFormulaReference(
                target.sheet, target.address, (fx.ExcelReferenceCell(target.address, str(n), "number"),)
            )

        with (
            patch.object(win, "_read_reference", side_effect=read) as reader,
            patch.object(win, "MAX_REFERENCE_RANGES", budget),
        ):
            result = win._enrich_formula_references(object(), selection, max_value_characters=1000)
        self.assertEqual(
            [args.args[1].address for args in reader.call_args_list], [f"$B${n}" for n in attempted]
        )
        for original, cell, refs in zip(cells, result.cells, owners):
            self.assertEqual((cell.value, cell.formula_a1), (original.value, original.formula_a1))
            unique = list(dict.fromkeys(refs))
            self.assertEqual(
                [r.address for r in cell.references],
                [f"$B${n}" for n in unique if n in attempted and n not in failures],
            )
            issues = []
            for n in order:
                if n in unique:
                    if n not in attempted:
                        issues.append("range_count_limit")
                    elif n in failures:
                        issues.append("read_failed")
            self.assertEqual(cell.reference_issues, tuple(dict.fromkeys(issues)))
            self.assertEqual(cell.references_complete, not issues)

    @given(value, st.sampled_from(["A1", "R1C1"]), st.booleans())
    def test_original_formula_and_current_result_survive_escaping_and_byte_limit(self, text, style, compact):
        """1a67820, 2b19bf5, 5e66108. Original result is mandatory, even for R1C1-only formulas."""
        formula = '="' + text.replace('"', '""') + '"'
        cell = fx.ExcelSelectionCell(
            "$A$1",
            text,
            formula if style == "A1" else None,
            formula if style == "R1C1" else None,
            value_kind="text",
        )
        selection = fx.ExcelFormulaSelection("b", "s", "$A$1", 1, 1, (cell,))
        export = fx.formula_selection_to_ai_xml if compact else fx.formula_selection_to_xml
        xml = export(selection)
        node = ET.fromstring(xml).find("행/셀")
        self.assertEqual(node.get("값"), text)
        self.assertEqual(node.get("수식" if style == "A1" else "수식R1C1"), formula)
        with patch.object(fx, "MAX_XML_BYTES", len(xml.encode())):
            self.assertEqual(export(selection), xml)
        with patch.object(fx, "MAX_XML_BYTES", len(xml.encode()) - 1):
            with self.assertRaises(fx.FormulaXmlTooLargeError):
                export(selection)
        with self.assertRaises(ValueError):
            export(replace(selection, cells=(replace(cell, value=None),)))

    @given(st.lists(st.sampled_from(["a", "b", "changed", "fatal"]), min_size=2, max_size=6))
    def test_only_consecutive_equal_snapshots_can_be_exported(self, events):
        """1a67820, 2b19bf5. Selection changes interrupt stability; fatal reads terminate immediately."""
        previous, accepted, calls = None, None, 0
        code = mac.SELECTION_CHANGED
        for calls, event in enumerate(events, 1):
            if event == "fatal":
                code = mac.EXECUTION_FAILED
                break
            if event in ("a", "b") and event == previous:
                accepted = event
                break
            previous = event
        snapshots = {
            k: fx.ExcelFormulaSelection(
                "book", "sheet", "$A$1", 1, 1, (fx.ExcelSelectionCell("$A$1", k, "=1"),)
            )
            for k in ("a", "b")
        }
        errors = {"changed": mac.SELECTION_CHANGED, "fatal": mac.EXECUTION_FAILED}
        win_reads = [
            win.ExcelFormulaResult(win.SUCCESS, snapshots[e])
            if e in snapshots
            else win.ExcelFormulaResult(errors[e])
            for e in events
        ]
        with patch.object(win, "read_selected_excel_formulas", side_effect=win_reads) as reader:
            result = win.read_stable_selected_excel_formulas(max_reads=len(events))
            self.assertEqual(result.selection, snapshots.get(accepted))
            self.assertEqual(result.code, win.SUCCESS if accepted else code)
            self.assertEqual(reader.call_count, calls)
        mac_reads = [snapshots[e] if e in snapshots else mac.ExcelFormulaError(errors[e]) for e in events]
        with patch.object(mac, "read_selected_excel_formulas", side_effect=mac_reads) as reader:
            if accepted:
                self.assertEqual(
                    mac.read_stable_selected_excel_formulas(max_reads=len(events)), snapshots[accepted]
                )
            else:
                with self.assertRaises(mac.ExcelFormulaError) as caught:
                    mac.read_stable_selected_excel_formulas(max_reads=len(events))
                self.assertEqual(caught.exception.code, code)
            self.assertEqual(reader.call_count, calls)

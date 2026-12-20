"""Exercise the standalone skill at its real file/CLI boundary, never a live workbook."""
import json
import os
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.formula import ArrayFormula

from tablemark.converter.formula_export import (
    ExcelFormulaReference, ExcelFormulaSelection, ExcelReferenceCell, ExcelSelectionCell,
    formula_selection_to_ai_xml, formula_selection_to_xml,
)

CLI = Path(__file__).resolve().parents[1] / "skills/tabledown-formula-trace/scripts/trace.py"
NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def save_caches(book, path, cached):
    """Provide known Excel caches without installing or opening Excel."""
    saved = path.with_suffix(".pending")
    book.save(saved)
    with ZipFile(saved) as source, ZipFile(path, "w") as dest:
        parts = {f"xl/worksheets/sheet{i}.xml": s.title for i, s in enumerate(book.worksheets, 1)}
        for entry in source.infolist():
            raw = source.read(entry)
            if entry.filename in parts:
                sheet = parts[entry.filename]
                root = ET.fromstring(raw)
                for cell in root.iter(NS + "c"):
                    pair = (sheet, cell.get("r"))
                    if pair not in cached:
                        continue
                    value = cached[pair]
                    if isinstance(value, str):
                        cell.set("t", "e")
                    cell.find(NS + "v").text = str(value)
                raw = ET.tostring(root, encoding="utf-8")
            dest.writestr(entry, raw)
    saved.unlink()


def nodes(data):
    return {cell["cell"]: cell for cell in data["nodes"]}


class TraceTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)

    def cli(self, *args, fail=None):
        files = {p: p.read_bytes() for p in self.root.iterdir() if p.is_file()}
        status = subprocess.run([sys.executable, str(CLI), *map(str, args)], capture_output=True,
                                encoding="utf-8", cwd=self.root, timeout=12)
        self.assertEqual({p: p.read_bytes() for p in self.root.iterdir() if p.is_file()}, files)
        self.assertEqual(status.returncode, 2 if fail else 0, status.stderr)
        if fail:
            self.assertIn(fail, json.loads(status.stderr)["error"])
            self.assertEqual(status.stdout, "")
            return
        return json.loads(status.stdout)

    def book(self, data, cache=None, filename="copy.xlsx"):
        book = Workbook()
        book.remove(book.active)
        for title, cells in data.items():
            sheet = book.create_sheet(title)
            for address, value in cells.items():
                sheet[address] = value
        path = self.root / filename
        save_caches(book, path, cache or {})
        return path

    def xml(self, sheet, address, value, formula, source, coord, raw, *, inline=False,
            filename="book.xlsx", path="part.xml"):
        ref = ExcelFormulaReference(source, coord, (ExcelReferenceCell(coord, str(raw), "number"),))
        cell = ExcelSelectionCell(address, str(value), formula, value_kind="number", references=(ref,))
        selection = ExcelFormulaSelection(filename, sheet, address, 1, 1, (cell,), "manual", "done")
        dest = self.root / path
        dest.write_text((formula_selection_to_xml if inline else formula_selection_to_ai_xml)(selection), encoding="utf-8")
        return dest

    def test_trace_and_impact_keep_shared_precedents_separate_from_cycles(self):
        path = self.book({"최종 정산": {"D5": "=SUM('월별 집계'!D2:D3)-조정!B2"},
                          "월별 집계": {"D2": "=수량!B2*단가!B2", "D3": "=수량!B3*단가!B3"},
                          "단가": {"B2": "=원가!B2*(1+요율!$B$2)", "B3": "=원가!B3*(1+요율!$B$2)"},
                          "수량": {"B2": 2, "B3": 3}, "원가": {"B2": 1000, "B3": 1500},
                          "요율": {"B2": 0.2}, "조정": {"B2": 300}},
                         {("최종 정산", "D5"): 7500, ("월별 집계", "D2"): 2400, ("월별 집계", "D3"): 5400,
                          ("단가", "B2"): 1200, ("단가", "B3"): 1800})
        data = self.cli(path, "--cell", "최종 정산!D5")
        self.assertFalse(data["recalculated_in_excel"])
        self.assertEqual(len(data["nodes"]), 11)
        self.assertEqual(data["cycles"], [])
        self.assertEqual(data["shared_inputs"], {"요율!B2": ["단가!B2", "단가!B3"]})
        self.assertEqual([n["arithmetic_check"]["comparison"] for n in data["nodes"] if n["formula"]],
                         ["agrees"] * 5)
        impact = self.cli(path, "--impact", "요율!$B$2")["possible_dependents"]
        self.assertEqual(len(impact), 5)
        self.assertEqual((impact[-1]["cell"], impact[-1]["distance"]), ("'최종 정산'!D5", 3))
        self.assertEqual(len(self.cli(path)["sheets"]), 7)

    def test_direct_difference_and_missing_cache_do_not_invent_results(self):
        path = self.book({"A": {"A1": "=B!B2+1", "A2": "=B!B2*120%", "A3": "=B!B2+B!B3"},
                          "B": {"B2": 5}}, {("A", "A1"): 10})
        data = self.cli(path, "--cell", "A!A1:A3")
        self.assertEqual(data["differences"], [{"cell": "A!A1", "saved": "10", "computed": "6"}])
        self.assertEqual(nodes(data)["A!A2"]["arithmetic_check"]["comparison"], "no_saved_result")
        self.assertIsNone(nodes(data)["A!A2"]["value"])
        self.assertNotIn("arithmetic_check", nodes(data)["A!A3"])
        self.assertEqual(nodes(data)["B!B3"]["kind"], "blank")

    def test_named_absolute_reference_local_shadow_and_sheet_quoting(self):
        w = Workbook()
        s = w.active
        s.title = "Fin"
        s["B1"] = "=Rate*3+'O''Brien'!$B$3"
        s["B2"] = '=LET(Rate,0.1,Rate*B3)'
        s["B3"] = 3
        src = w.create_sheet("O'Brien")
        src["B2"], src["B3"] = 0.25, 2
        w.defined_names.add(DefinedName("Rate", attr_text="'O''Brien'!$B$2"))
        path = self.root / "readonly.xlsm"
        w.save(path)
        root = self.cli(path, "--cell", "fin!$b$1")
        self.assertEqual(set(nodes(root)), {"Fin!B1", "'O''Brien'!B2", "'O''Brien'!B3"})
        local = self.cli(path, "--cell", "Fin!B2")
        self.assertIn("local_formula_scope", local["issues"])
        self.assertNotIn("'O''Brien'!B2", nodes(local))

    def test_cycle_terminates_and_unsupported_references_are_explicit(self):
        path = self.book({"A": {"A1": "=B!A1", "B1": '=INDIRECT("C!D5")', "B2": "='[x.xlsx]Data'!A2",
                                 "B3": "=SUM(B!A1:A30000)", "B4": "=SUM(B!B:B)", "B5": "=SUM(T[Qty])",
                                 "B6": '=IF(A1="B!A7",1,2)', "B7": "=1+#REF!", "B8": "=Missing!A1"},
                          "B": {"A1": "=A!A1"}, "C": {"D5": "never follow"}})
        data = self.cli(path, "--cell", "A!A1", "--cell", "A!B1:B8")
        self.assertEqual(data["cycles"], [["A!A1", "B!A1", "A!A1"]])
        self.assertNotIn("C!D5", nodes(data))
        self.assertNotIn("B!A7", nodes(data))
        for problem in ("external_reference", "dynamic_reference", "whole_row_or_column_reference",
                        "range_limit", "structured_or_external_reference", "missing_sheet", "formula_error_literal"):
            self.assertIn(problem, data["issues"])
        self.assertNotIn("arithmetic_check", nodes(data)["A!A1"])

    def test_whole_axes_are_sparse_and_impact_includes_empty_positions(self):
        path = self.book({"계산": {"A1": "=SUM('매출 내역'!$B:$B)", "A3": "=SUM('매출 내역'!$2:$2)"},
                          "매출 내역": {"A2": "항목", "B2": 1, "C2": 8, "B500": 2, "A500": 4, "B4999": 3}})
        data = self.cli(path, "--cell", "계산!A1:A3")
        result = nodes(data)
        self.assertEqual(result["계산!A2"]["kind"], "blank")
        for pos, expected in (("A1", ["B2", "B500", "B4999"]), ("A3", ["A2", "B2", "C2"])):
            node = result["계산!" + pos]
            group = node["references"][0]
            self.assertEqual(group["coverage"], "saved_nonempty_cells_only")
            self.assertEqual(group["cells"], ["'매출 내역'!" + x for x in expected])
            self.assertIn("whole_row_or_column_reference", node["issues"])
            self.assertNotIn("arithmetic_check", node)
        changed = self.cli(path, "--impact", "매출 내역!B99")["possible_dependents"]
        self.assertEqual([c["cell"] for c in changed], ["계산!A1"])
        self.assertIn("node_limit", self.cli(path, "--cell", "계산!A1", "--limit", 2)["issues"])
        xml = self.xml("계산", "$A$1", 6, "=SUM('매출 내역'!B:B)", "매출 내역", "$B$2", 1)
        incomplete = self.cli(xml, "--cell", "계산!A1")
        self.assertIn("whole_row_or_column_not_exported", incomplete["issues"])
        self.assertEqual(len(incomplete["nodes"]), 1)

    def test_html_escapes_script_and_preserves_unicode_when_redirected(self):
        raw = "</script><script>window.bad=true</script>&한글"
        path = self.book({"확인": {"A1": raw}})
        p = subprocess.run([sys.executable, str(CLI), str(path), "--cell", "확인!A1", "--html"],
                           cwd=self.root, capture_output=True, encoding="utf-8", timeout=12,
                           env={**os.environ, "PYTHONIOENCODING": "ascii"})
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertNotIn(raw, p.stdout)
        self.assertIn(r"\u003c/script\u003e\u003cscript\u003ewindow.bad=true", p.stdout)
        self.assertIn(r"\u0026한글", p.stdout)
        self.assertIn("default-src 'none'", p.stdout)
        self.assertNotIn("__TRACE_DATA__", p.stdout)

    def test_direct_output_uses_utf8_and_never_overwrites(self):
        book = self.book({"최종 정산": {"D5": "=매출!A1"}, "매출": {"A1": "배 🙂"}})
        digest = book.read_bytes()
        for ext, flags in (("json", []), ("html", ["--html"])):
            output = self.root / f"한글 보고서.{ext}"
            args = [str(book), "--cell", "최종 정산!D5", *flags, "--output", str(output)]
            run = subprocess.run([sys.executable, str(CLI), *args], cwd=self.root,
                                 capture_output=True, timeout=12,
                                 env={**os.environ, "PYTHONIOENCODING": "cp949"})
            self.assertEqual(run.returncode, 0, run.stderr)
            self.assertEqual((run.stdout, run.stderr), (b"", b""))
            text = output.read_bytes().decode("utf-8")
            self.assertIn("최종 정산", text)
            self.assertIn("배 🙂", text)
            if ext == "json":
                self.assertEqual(nodes(json.loads(text))["매출!A1"]["value"], "배 🙂")
            else:
                self.assertIn("default-src 'none'", text)
                self.assertNotIn("__TRACE_DATA__", text)
            output.write_bytes(b"prior file")
            self.cli(*args, fail="output_already_exists")
            self.assertEqual(output.read_bytes(), b"prior file")
        self.cli(book, "--output", book, fail="expected_json_output")
        self.cli(book, "--cell", "매출!A1", "--html", "--output", "test.json", fail="expected_html_output")
        self.cli(book, "--cell", "매출!B9", "--output", "missing.json", fail="target_empty_or_missing")
        self.assertEqual(book.read_bytes(), digest)

    def test_depth_count_and_range_limits(self):
        path = self.book({"A": {"A1": "=A2+A3", "A2": "=A4", "A3": 1, "A4": 3}})
        self.assertIn("depth_limit", self.cli(path, "--cell", "A1", "--depth", 1)["issues"])
        self.assertIn("node_limit", self.cli(path, "--cell", "A1", "--limit", 1)["issues"])
        self.assertIn("impact_limit", self.cli(path, "--impact", "A4", "--depth", 1)["issues"])
        self.cli(path, "--cell", "A1:A50000", fail="range_limit")
        self.cli(path, "--cell", "A9", fail="target_empty_or_missing")

    def test_pattern_check_distinguishes_flattened_cells_from_bad_references(self):
        path = self.book({"매출": {
            "B2": 2, "B3": 3, "B4": 4,
            "D2": "=B2*'단가 표'!$C2", "D3": 5400, "D4": "=B4*'단가 표'!$C4",
            "E2": "=B2*'단가 표'!$C2", "E3": "=B2*'단가 표'!$C3", "E4": "=B4*'단가 표'!$C4",
            "F2": "=B2*'단가 표'!$C2", "F3": "=B3*'단가 표'!$C3", "F4": "=B4*'단가 표'!$C4",
            "G2": "=G$7+1", "I2": "=I$7+1",
            "K2": "='단가 표'!$C$2", "K3": 1200, "K4": "='단가 표'!$C$2",
            "L2": "=B2", "L3": 2, "L4": "=B2"},
            "단가 표": {"C2": 1200, "C3": 1800, "C4": 1000}})
        # The middle literal is identical to the result an intact formula would give.
        self.assertEqual(self.cli(path, "--cell", "매출!D3")["pattern_exceptions"], [])
        report = self.cli(path, "--cell", "매출!D2:F4", "--cell", "매출!G2:I2")
        by_cell = {x["cell"]: x for x in report["pattern_exceptions"]}
        self.assertEqual({k: x["kind"] for k, x in by_cell.items()},
                         {"매출!D3": "constant", "매출!E3": "different_formula", "매출!H2": "blank"})
        self.assertEqual(by_cell["매출!D3"]["neighbors"], ["매출!D2", "매출!D4"])
        self.assertEqual(by_cell["매출!E3"]["neighbor_formula_at_cell"], "=B3*'단가 표'!$C3")
        self.assertEqual(by_cell["매출!H2"]["neighbor_formula_at_cell"], "=H$7+1")
        self.assertIsNone(nodes(report)["매출!D3"]["formula"])
        anchored = self.cli(path, "--cell", "매출!K2:L4")["pattern_exceptions"]
        self.assertEqual([item["cell"] for item in anchored], ["매출!K3"])
        self.assertEqual(anchored[0]["neighbor_formula_at_cell"], "='단가 표'!$C$2")

    def test_value_only_xml_is_never_classified_as_an_overwritten_formula(self):
        first = self.xml("합계", "$A$1", 2, "=단가!B1*2", "단가", "$B$1", 1)
        last = self.xml("합계", "$A$3", 6, "=단가!B3*2", "단가", "$B$3", 3, path="last.xml")
        link = self.xml("결과", "$C$2", 4, "=합계!A2", "합계", "$A$2", 4, path="other.xml")
        data = self.cli(first, last, link, "--cell", "합계!A1:A3")
        self.assertEqual(data["pattern_exceptions"], [])
        self.assertIn("xml_value_only", nodes(data)["합계!A2"]["issues"])

    def test_combined_xml_v1_v2_and_single_snapshot_boundary(self):
        top = self.xml("정산", "$C$3", 3600, "='단가 표'!B2*3", "단가 표", "$B$2", 1200)
        sub = self.xml("단가 표", "$B$2", 1200, "=원가!A1*1.2", "원가", "$A$1", 1000,
                       inline=True, path="second.xml")
        data = self.cli(top, "--cell", "정산!C3")
        self.assertEqual(nodes(data)["'단가 표'!B2"]["issues"], ["xml_value_only"])
        for files in ((top, sub), (sub, top)):
            report = self.cli(*files, "--cell", "정산!C3")
            self.assertEqual(len(report["nodes"]), 3)
            self.assertIn("multiple_xml_exports_not_one_snapshot", report["notes"])
            self.assertEqual(nodes(report)["'단가 표'!B2"]["formula"], "=원가!A1*1.2")
            self.assertEqual(nodes(report)["원가!A1"]["issues"], ["xml_value_only"])
            self.assertEqual(report["differences"], [])
        impact = self.cli(top, sub, "--impact", "원가!A1")
        self.assertEqual(impact["possible_dependents"][-1]["cell"], "정산!C3")

    def test_mac_and_windows_xml_match_boolean_references_to_selected_cells(self):
        top = self.xml("정산", "$D$2", 0, "=IF(조건!B2,1,0)", "조건", "$B$2", 0)
        sub = self.xml("조건", "$B$2", 0, "=수량!A1>0", "수량", "$A$1", 0,
                       inline=True, path="win.xml")
        mac, win = ET.parse(top), ET.parse(sub)
        mac.find(".//참조셀").attrib.update(값종류="boolean", 값="false")
        mac.write(top, encoding="utf-8")
        for raw in ("False", "0"):
            win.find("./행/셀").attrib.update(값종류="boolean", 값=raw)
            win.write(sub, encoding="utf-8")
            for files in ((top, sub), (sub, top)):
                report = self.cli(*files, "--cell", "정산!D2")
                flag = nodes(report)["조건!B2"]
                self.assertEqual((flag["kind"], flag["value"], flag["formula"]),
                                 ("boolean", "false", "=수량!A1>0"))
                self.assertIn("수량!A1", nodes(report))
        for kind, raw in (("boolean", "True"), ("text", "false"), ("number", "0")):
            win.find("./행/셀").attrib.update(값종류=kind, 값=raw)
            win.write(sub, encoding="utf-8")
            self.cli(top, sub, fail="conflicting_snapshots: 조건!B2")

    def test_boolean_literals_are_typed_and_reject_invalid_values(self):
        path = self.xml("합계", "$A$1", 1, "=IF(조건!B2,1,0)", "조건", "$B$2", 1)
        xml = ET.parse(path)
        for kind, raw, expected in (("boolean", "TRUE", "true"), ("boolean", "-1", "true"),
                                    ("boolean", "1", "true"), ("text", "False", "False"),
                                    ("boolean", "unknown", None)):
            xml.find(".//참조셀").attrib.update(값종류=kind, 값=raw)
            xml.write(path, encoding="utf-8")
            if expected is None:
                self.cli(path, fail="invalid_boolean")
            else:
                cell = nodes(self.cli(path, "--cell", "합계!A1"))["조건!B2"]
                self.assertEqual((cell["kind"], cell["value"]), (kind, expected))

    def test_incomplete_calculation_survives_matching_inputs_and_mixed_exports(self):
        top = self.xml("정산", "$C$3", 3600, "=단가!B2*3", "단가", "$B$2", 1200)
        sub = self.xml("단가", "$B$2", 1200, "=원가!A1*1.2", "원가", "$A$1", 1000, path="more.xml")
        stable = sub.read_text(encoding="utf-8")
        self.assertNotIn("calculation_incomplete", self.cli(top, sub)["notes"])
        for old, new in (("done", "pending"), ("done", "calculating"),
                         ("snapshot_stable", "calculation_incomplete")):
            sub.write_text(stable.replace(old, new), encoding="utf-8")
            report = self.cli(top, sub, "--cell", "정산!C3")
            self.assertIn("calculation_incomplete", report["notes"])
            self.assertEqual(nodes(report)["정산!C3"]["arithmetic_check"]["comparison"], "agrees")

    def test_conflicts_wrong_books_and_unlinked_references_fail_closed(self):
        top = self.xml("정산", "$C$3", 3600, "=단가!B2*3", "단가", "$B$2", 2)
        sub = self.xml("단가", "$B$2", 1200, "=원가!A1*1.2", "원가", "$A$1", 1000, path="second.xml")
        self.cli(top, sub, fail="conflicting_snapshots: 단가!B2")
        sub.write_text(sub.read_text(encoding="utf-8").replace("book.xlsx", "different.xlsx"), encoding="utf-8")
        self.cli(top, sub, fail="workbook_mismatch")
        original = top.read_text(encoding="utf-8")
        top.write_text(original.replace('ref="r1"', 'ref="bad"'), encoding="utf-8")
        self.cli(top, fail="missing_shared_reference")
        top.write_text(original.replace('수식="=단가!B2', '수식="=단가!C8'), encoding="utf-8")
        data = self.cli(top, "--cell", "정산!C3")
        self.assertEqual(len(data["nodes"]), 1)
        self.assertIn("reference_not_exported", data["issues"])
        self.assertIn("unmatched_exported_reference", data["issues"])
        self.assertNotIn("arithmetic_check", data["nodes"][0])

    def test_xml_never_follows_an_external_entity_or_a_general_table(self):
        p = self.root / "bad.xml"
        p.write_text('<!DOCTYPE root [<!ENTITY sample SYSTEM "file:///test-only-no-file">]><root>&sample;</root>', encoding="utf-8")
        self.cli(p, fail="DTDForbidden")
        p.write_text("<표 />", encoding="utf-8")
        self.cli(p, fail="display_values_only")
        p.write_text("<root/>", encoding="utf-8")
        self.cli(p, fail="not_tabledown_formula_xml")
        self.cli(*([p] * 17), fail="supply_one_workbook")
        p.rename(self.root / "wrong.xlsx")
        self.cli(self.root / "wrong.xlsx", fail="BadZipFile")

    def test_exact_lookups_select_only_matching_rows_and_flag_ambiguity(self):
        path = self.book({"Orders": {
            "A1": "P-A",
            "B1": "=VLOOKUP(A1,Price!A1:B3,2,FALSE)",
            "B2": "=INDEX(Price!B1:B3,MATCH(A1,Price!A1:A3,0))",
            "B3": ArrayFormula("B3", "=_xlfn.XLOOKUP(A1,Price!A1:A3,Price!B1:B3)"),
            "B4": "=VLOOKUP(A1,Price!A1:B3,2,TRUE)",
            "B5": '=XLOOKUP("P-*",Price!A1:A3,Price!B1:B3,,2)',
            "B6": '=XLOOKUP("P-A",Price!A1:A3,Price!B1:B3,,0,-1)',
            "B7": '=IFERROR(VLOOKUP(A1,Price!A1:B3,2,0),0)',
            "B8": '=XLOOKUP("P-C",Price!A1:A3,Price!B1:B3)',
        }, "Price": {"A1": "P-A", "A2": "P-B", "A3": "P-A", "B1": 1200, "B2": 1800, "B3": 99}},
            {("Orders", "B1"): 1200, ("Orders", "B2"): 1200, ("Orders", "B3"): 1200})
        result = nodes(self.cli(path, "--cell", "Orders!B1:B8"))
        for r in range(1, 4):
            evidence = result[f"Orders!B{r}"]["match_evidence"]
            self.assertEqual(evidence["contributing_cells"], ["Price!B1"])
            self.assertEqual(evidence["match_count"], 2)
            self.assertEqual(evidence["status"], "first_of_multiple_matches")
            self.assertEqual(evidence["result_check"]["comparison"], "agrees")
        for r in range(4, 8):
            self.assertNotIn("match_evidence", result[f"Orders!B{r}"])
        self.assertEqual(result["Orders!B8"]["match_evidence"]["status"], "no_exact_match")

    def test_cancelled_order_does_not_become_an_error_origin(self):
        path = self.book({"Final": {"D1": '=SUMIFS(Orders!C1:C2,Orders!B1:B2,"완료")'},
                          "Orders": {"B1": "취소", "B2": "완료", "C1": "=BAD(1)", "C2": "=BAD(2)"}},
                         {("Final", "D1"): "#NAME?", ("Orders", "C1"): "#NAME?", ("Orders", "C2"): "#NAME?"})
        report = self.cli(path, "--cell", "Final!D1")
        self.assertIn("Orders!C1", nodes(report))
        self.assertEqual([p["path"] for p in report["error_paths"]], [["Final!D1", "Orders!C2"]])

    def test_sumifs_counts_cancelled_orders_and_error_paths_are_distinct(self):
        terms = 'Orders!A1:A4,A1,Orders!B1:B4,"완료"'
        path = self.book({"Final": {
            "A1": "A", "D1": f"=SUMIFS(Orders!C1:C4,{terms})", "D2": f"=COUNTIFS({terms})",
            "D3": '=SUMIF(Orders!A1:A4,"A",Orders!C1:C4)',
            "D4": '=COUNTIF(Orders!A1:A4,"A")',
            "D5": '=SUMIF(Orders!A1:A4,"A*",Orders!C1:C4)',
            "D6": '=COUNTIF(Orders!C1:C4,">2")',
            "D7": '=SUMIF(Orders!A1:A4,"B",Orders!C1:C4)', "D8": "=D1+D7"},
            "Orders": {"A1": "A", "A2": "A", "A3": "B", "A4": "A", "B1": "완료", "B2": "취소",
                       "B3": "완료", "B4": "완료", "C1": 2400, "C2": 9600, "C3": "=Price!A1*3", "C4": 1200},
            "Price": {"A1": "=UNSUPPORTED(1)"}},
            {("Final", "D1"): 3600, ("Final", "D2"): 2, ("Final", "D3"): 13200, ("Final", "D4"): 3,
             ("Price", "A1"): "#NAME?", ("Orders", "C3"): "#NAME?",
             ("Final", "D7"): "#NAME?", ("Final", "D8"): "#NAME?"})
        report = self.cli(path, "--cell", "Final!D1:D8")
        result = nodes(report)
        self.assertEqual(result["Final!D1"]["match_evidence"]["contributing_cells"], ["Orders!C1", "Orders!C4"])
        for r in range(1, 5):
            self.assertEqual(result[f"Final!D{r}"]["match_evidence"]["result_check"]["comparison"], "agrees")
        for r in range(5, 7):
            self.assertNotIn("match_evidence", result[f"Final!D{r}"])
        self.assertEqual(report["error_paths"][-1]["path"], ["Final!D8", "Final!D7", "Orders!C3", "Price!A1"])
        self.assertEqual(result["Final!D7"]["selection"], "candidate_rows_for_error")
        self.assertNotIn("result_check", result["Final!D7"]["match_evidence"])

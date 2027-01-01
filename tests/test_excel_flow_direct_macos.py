"""First-level input reads use only data requests. No Excel or clipboard access."""
import unittest
from unittest.mock import patch

from tablemark import excel_flow as flow, excel_formula as native

_ID = ("Book.xlsx", "Sheet1", "$A$1")


class Reader:
    uses_data_requests = True
    parallel_reads = True

    def __init__(self, formula="=D1+Sheet2!B1"):
        self.formula = formula
        self.calls = []
        self.failed = set()
        self.missing = set()
        self.input_value = ("number", "1.123456789012345")
        self.inputs_id = _ID
        self.formulas = {}

    @property
    def operations(self):
        return [tuple(r[0] for r in group) for group in self.calls]

    def is_excel_running(self):
        return True

    def run(self, request):
        self.calls.append((request,))
        return self.reply(request)

    def run_group(self, requests):
        self.calls.append(requests)
        return [self.reply(r) for r in requests]

    def reply(self, request):
        op = request[0]
        if op == "root":
            mask = [native.MASK_RESULT_STATUS, *_ID, "1", "1", ["true"]]
            return ["flow_root_v1", mask, [["number", "2"]], self.formula, "missing", ""]
        rows = []
        if op == "references":
            for owner, sheet, address, nr, nc in request[4]:
                if address in self.failed:
                    rows.append(["unresolved", owner, sheet, address])
                else:
                    values = [["number", "1.123456789012345"]] * (nr * nc)
                    rows.append(["ok", owner, sheet, address, str(nr), str(nc), values])
            return [native.REFERENCE_RESULT_STATUS, *_ID, rows]
        for sheet, address, n in request[4]:
            if op == "inputs":
                if address in self.missing:
                    rows.append(["missing", sheet, address])
                    continue
                values = [[self.input_value] * n, [self.formulas.get(address, "")] * n,
                          "hidden" if sheet == "Sheet2" else "visible"]
            else:
                values = [{"labels": "X", "formats": "General"}[op]] * n
            rows.append(["ok", sheet, address, values])
        return [flow._STATUS, *(self.inputs_id if op == "inputs" else _ID), rows]


def read(reader):
    return native.read_selected_excel_formulas(reader, include_flow=True)


class DirectFlowTests(unittest.TestCase):
    def test_only_explicit_flow_pairs_the_two_independent_reads(self):
        baseline, reader = Reader(), Reader()
        plain = native.read_selected_excel_formulas(baseline)
        self.assertEqual(baseline.operations, [("root",), ("references",)])
        result = read(reader)
        self.assertEqual(result.cells, plain.cells)
        self.assertEqual(reader.operations, [("root",), ("inputs", "references"), ("formats", "labels")])
        inputs, references = reader.calls[1]
        self.assertEqual(references, baseline.calls[1][0])
        self.assertEqual(inputs, ("inputs", *_ID, (("Sheet1", "$D$1", 1), ("Sheet2", "$B$1", 1))))
        data = {step.key: step for step in result.flow.steps}
        self.assertTrue(data["Sheet2", "B1"].hidden)
        self.assertEqual(data["Sheet1", "D1"].value, "1.123456789012345")

    def test_no_prefetch_across_unresolved_ambiguous_or_oversized_ranges(self):
        for formula in ("=A1", "=B1+C1", "=SUM(B1:B17)", "=SUM(B1:B4,B3:B5)",
                        '=D1+INDIRECT("B1")', "=sheet1!B1"):
            with self.subTest(formula=formula):
                reader = Reader(formula)
                if formula == "=A1":
                    with self.assertRaisesRegex(native.ExcelFormulaError, native.SELECTION_CHANGED):
                        read(reader)
                else:
                    read(reader)
                self.assertEqual(reader.operations[:2], [("root",), ("references",)])

    def test_missing_adjacent_input_does_not_hide_valid_formula_chain(self):
        reader = Reader("=B1+C1")
        reader.failed.add("$C$1")
        reader.missing.update(("$C$1", "$B$1:$C$1"))
        reader.formulas["$B$1"] = "=D1"
        selection = read(reader)
        self.assertEqual([s.key[1] for s in selection.flow.steps], ["A1", "B1", "D1"])
        self.assertEqual(selection.flow.steps[1].inputs, (("Sheet1", "D1"),))

    def test_adjacent_inputs_still_fit_the_full_region_budget(self):
        reader = Reader("=B1+C1")
        reader.formulas["$B$1:$C$1"] = "=A10"
        with patch.object(flow.live_flow, "MAX_REGIONS", 2):
            selection = read(reader)
        self.assertEqual([s.key[1] for s in selection.flow.steps], ["A1", "B1", "C1", "A10"])

    def test_mixed_formats_fit_in_one_request_without_including_the_gap(self):
        reader = Reader("=D1+B4")
        original = reader.reply

        def reply(request):
            response = original(request)
            if request[0] == "formats":
                for row in response[4]:
                    if row[2] == "$D$1":
                        row[3] = ["0.0%"]
            return response

        reader.reply = reply
        result = read(reader)
        self.assertEqual([s.key[1] for s in result.flow.steps if s.percent], ["D1"])
        self.assertEqual(reader.operations[-1], ("formats", "labels"))
        self.assertCountEqual([x[1] for x in reader.calls[-1][0][4]], ["$A$1", "$D$1", "$B$4"])

    def test_unavailable_separate_format_is_reported_without_repeating_the_request(self):
        reader = Reader("=D1+B4")
        original = reader.reply

        def reply(request):
            response = original(request)
            if request[0] == "formats":
                for row in response[4]:
                    if row[2] == "$D$1":
                        row[:] = ["missing", *row[1:3]]
                    elif row[2] == "$B$4":
                        row[3] = ["0%"]
            return response

        reader.reply = reply
        result = read(reader)
        self.assertEqual([s.key[1] for s in result.flow.steps if s.percent], ["B4"])
        self.assertIn("number_format_unavailable", result.flow.issues)
        self.assertEqual(sum(ops.count("formats") for ops in reader.operations), 1)

    def test_format_planning_preserves_exact_ranges_and_request_limits(self):
        scattered = [flow.Area("S", i, i, i, i) for i in range(1, 4)]
        for n in (0, 13, 14, 15, 16, 29, 30, 31):
            with self.subTest(other_sheets=n):
                areas = scattered + [flow.Area(str(i), 1, 1, 1, 1) for i in range(n)]
                old = list(flow._batches(flow._format_groups(areas)))
                groups = flow._context_formats(areas)
                self.assertEqual(len(list(flow._batches(groups))), len(old))
                self.assertCountEqual([a for g in groups for a in g.parts], areas)
                self.assertEqual(len(groups[0].parts), 1 if n % 16 <= 13 else 3)
        for aligned in ([a._replace(top=1, bottom=1) for a in scattered],
                        [a._replace(left=1, right=1) for a in scattered]):
            self.assertEqual(len(flow._context_formats(aligned)), 1)

    def test_no_prefetch_with_serial_reader_or_shortened_reference_budget(self):
        reader = Reader()
        reader.parallel_reads = False
        self.assertEqual(read(reader), read(Reader()))
        self.assertEqual(reader.operations, [("root",), ("references",), ("inputs",), ("formats",), ("labels",)])
        reader = Reader()
        with patch.object(native, "MAX_REFERENCE_RANGES", 1):
            s = read(reader)
        self.assertIn("range_count_limit", s.cells[0].reference_issues)
        self.assertEqual(reader.operations[1], ("references",))
        self.assertEqual(reader.calls[2][0][4], (("Sheet1", "$D$1", 1),))

    def test_unresolved_or_oversized_targets_are_excluded_from_the_input_batch(self):
        for status in ("read_failed", "value_size_limit"):
            with self.subTest(status=status):
                reader = Reader("=D1+B1")
                if status == "read_failed":
                    reader.failed.add("$B$1")
                limit = 20 if status == "value_size_limit" else native.MAX_VALUE_CHARACTERS
                with patch.object(native, "MAX_VALUE_CHARACTERS", limit):
                    s = read(reader)
                self.assertIn(status, s.cells[0].reference_issues)
                self.assertEqual([r.address for r in s.cells[0].references], ["$D$1"])
                self.assertEqual([step.key for step in s.flow.steps], [("Sheet1", "A1"), ("Sheet1", "D1")])
                self.assertEqual(reader.operations, [("root",), ("inputs", "references"), ("formats", "labels")])

    def test_stale_input_identity_fails_even_for_an_unresolved_reference(self):
        reader = Reader("=B1")
        reader.failed.add("$B$1")
        reader.inputs_id = ("Other.xlsx", *_ID[1:])
        with self.assertRaisesRegex(native.ExcelFormulaError, native.SELECTION_CHANGED):
            read(reader)

    def test_prefetched_types_and_last_digit_are_still_compared_against_direct_values(self):
        for value in (("number", "1.123456789012346"), ("text", "1.123456789012345")):
            with self.subTest(value=value):
                reader = Reader()
                reader.input_value = value
                with self.assertRaisesRegex(native.ExcelFormulaError, native.SELECTION_CHANGED):
                    read(reader)
                self.assertEqual(reader.operations, [("root",), ("inputs", "references")])

    def test_missing_input_does_not_lose_a_valid_direct_value_or_retry(self):
        reader = Reader("=Sheet2!B1")
        reader.missing.add("$B$1")
        result = read(reader)
        self.assertEqual(result.cells[0].references[0].cells[0].value, "1.123456789012345")
        self.assertEqual(len(result.flow.steps), 1)
        self.assertIn("read_failed", result.flow.steps[0].issues)
        self.assertEqual(reader.operations, [("root",), ("inputs", "references"), ("formats", "labels")])

    def test_copy_traverses_the_graph_only_once_even_with_a_larger_retry_budget(self):
        for parallel in (True, False):
            reader = Reader("=B1")
            reader.parallel_reads = parallel
            reader.formulas = {"$B$1": "=C1", "$C$1": "=D1"}
            result = native.read_stable_selected_excel_formulas(reader, include_flow=True, max_reads=3)
            self.assertEqual([step.key[1] for step in result.flow.steps], ["A1", "B1", "C1", "D1"])
            operations = [req for group in reader.calls for req in group]
            self.assertEqual([r[0] for r in operations].count("root"), 1)
            for op in ("formats", "labels", "references"):
                self.assertEqual([r[0] for r in operations].count(op), 1)
            self.assertEqual([part[1] for r in operations if r[0] == "inputs" for part in r[4]],
                             ["$B$1", "$C$1", "$D$1"])

    def test_selection_or_overlapping_value_change_aborts_without_retry(self):
        for change in ("identity", "value"):
            reader = Reader("=B1")
            if change == "identity":
                reader.inputs_id = ("Book.xlsx", "Sheet1", "$C$1")
            else:
                reader.input_value = ("number", "42")
            with self.assertRaisesRegex(native.ExcelFormulaError, native.SELECTION_CHANGED):
                native.read_stable_selected_excel_formulas(reader, include_flow=True)
            self.assertEqual(reader.operations, [("root",), ("inputs", "references")])

    def test_missing_range_in_split_level_is_not_read_twice(self):
        reader = Reader("=B1")
        reader.formulas = {"$B$1": "=C1+E1", "$C$1": "=F1", "$E$1": "=H1"}
        reader.missing.update(("$C$1", "$H$1"))
        result = native.read_stable_selected_excel_formulas(reader, include_flow=True)
        inputs = [p[1] for group in reader.calls for req in group if req[0] == "inputs" for p in req[4]]
        self.assertEqual(inputs, ["$B$1", "$C$1", "$E$1", "$H$1"])
        self.assertTrue(any("read_failed" in step.issues for step in result.flow.steps))

    def test_each_copy_refreshes_the_graph_and_percent_format(self):
        reader = Reader("=B1")
        reader.formulas = {"$B$1": "=C1", "$C$1": "=D1"}
        first = native.read_stable_selected_excel_formulas(reader, include_flow=True)
        reader.formulas["$C$1"] = "=E1"
        original = reader.reply

        def reply(request):
            response = original(request)
            if request[0] == "formats":
                for row in response[4]:
                    row[3] = ["0.00%"] * len(row[3])
            return response

        reader.reply = reply
        second = native.read_stable_selected_excel_formulas(reader, include_flow=True)
        self.assertEqual(reader.operations.count(("root",)), 2)
        self.assertEqual(first.flow.steps[-1].key[1], "D1")
        self.assertEqual(second.flow.steps[-1].key[1], "E1")
        self.assertFalse(any(step.percent for step in first.flow.steps))
        self.assertTrue(all(step.percent for step in second.flow.steps))

    def test_prefetch_corners_only_when_they_fit_the_same_parallel_group(self):
        primary = tuple(flow.Area("S", r, 1, r + 9, 100) for r in range(1, 61, 10))
        corner = (flow.Area("T", 1, 1, 10, 100),)
        for formats, expected in ((0, True), (1, False)):
            batches, included = flow._context_batches(primary, corner, formats, 4)
            self.assertEqual(included, expected)
            self.assertCountEqual([a for batch in batches for a in batch],
                                  primary + corner if expected else primary)
            self.assertLessEqual(len(batches) + formats, 4)

    def test_normal_formula_copy_still_requires_two_agreeing_reads(self):
        reader = Reader()
        result = native.read_stable_selected_excel_formulas(reader)
        self.assertIsNone(result.flow)
        self.assertEqual(reader.operations, [("root",), ("references",)] * 2)

    def test_failed_direct_inputs_still_count_toward_physical_read_limits(self):
        for supply, limit in (("MAX_REGIONS", 4), ("MAX_NODES", 5)):
            reader = Reader("=B1+X1+Z1")
            reader.failed = {"$X$1", "$Z$1"}
            reader.formulas = {"$B$1": "=D1+F1"}
            with patch.object(flow.live_flow, supply, limit):
                with self.assertRaisesRegex(native.ExcelFormulaError, native.SELECTION_CHANGED):
                    read(reader)
            self.assertEqual(reader.operations, [("root",), ("inputs", "references")])

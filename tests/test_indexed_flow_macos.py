"""Exercise the real graph, cache, and numeric data protocol without touching Excel."""
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from xml.etree import ElementTree

from tablemark import excel_formula as excel, excel_flow, indexed_flow as indexed
from tablemark.converter import live_flow
from tablemark.converter.formula_export import formula_selection_to_ai_xml


def fixture():
    return {
        "sheets": ("Budget", "Sheet2"),
        "hidden": set(),
        "cells": {
            ("Budget", "C2"): ("number", "=A2+B2", None, "General"),
            ("Budget", "A2"): ("number", None, None, "General"),
            ("Budget", "B2"): ("number", None, None, "0%;0"),
            ("Budget", "C1"): ("text", None, "1월", None),
        },
        "computed_titles": set(),
    }


class Reader:
    uses_data_requests = True
    parallel_reads = True

    def __init__(self, path):
        self.path = path
        self.flow_cache = indexed.FlowCache()
        self.events = []
        self.analysis_progress = self.events.append
        self.calls = []
        self.sheet = "Budget"
        self.number = "2"
        self.hook = None

    def is_excel_running(self):
        return True

    def run(self, request):
        self.calls.append(request)
        if request == ("root", "indexed"):
            return ["indexed_root_v1", str(self.path), f"[{self.path.name}]{self.sheet}!$C$2",
                    [["number", "3"]], ["=A2+B2"], ["=RC[-2]+RC[-1]"], "automatic"]
        if request[0] != "points":
            raise AssertionError(request[0])
        if self.hook:
            self.hook()
        data = {"A2": ["number", "1"], "B2": ["number", self.number], "C1": ["text", "2월"]}
        return ["indexed_values_v1", *request[1:4],
                [[data[coord] for sheet, coord, kind in chunk] for chunk in request[4]],
                [["T2월"] for box in request[6]]]


class JoinedReader(Reader):
    digest = "approved"
    tamper = None
    address = "$C$2"

    def run(self, request):
        if request[0] != "root":
            return super().run(request)
        root = super().run(("root", "indexed"))
        root[2] = root[2].replace("$C$2", self.address)
        self.calls[-1] = request
        for i, plan in enumerate(request[2] if len(request) == 3 else (), 1):
            if plan[5] != str(self.path) or plan[2:4] != (self.sheet, self.address):
                continue
            data = super().run(plan)
            self.calls.pop()  # both replies travelled in the same request
            payload = ["indexed_root_v2", root, str(i), data]
            if self.tamper:
                self.tamper(payload)
            return payload
        return ["indexed_root_v2", root, "0", []]


class IndexTests(unittest.TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.path = Path(folder.name) / "demo.xlsx"
        self.path.write_bytes(b"first")
        self.reader = Reader(self.path)
        self.book = fixture()
        builder = patch.object(indexed.excel_index, "build", return_value=self.book)
        self.build = builder.start()
        self.addCleanup(builder.stop)

    def capture(self):
        return excel.read_stable_selected_excel_formulas(self.reader, include_flow=True)

    def test_joined_response_reuses_only_addresses_and_reads_new_numbers_and_captions(self):
        self.reader = JoinedReader(self.path)
        self.book["cells"]["Budget", "C1"] = ("text", '=IF(A2>0,"2월","")', None, None)
        self.book["computed_titles"].add(("Budget", "C1"))
        self.reader.number = "72031"
        self.capture()
        self.reader.number = "-7"
        self.reader.tamper = lambda p: p[3][5][0].__setitem__(0, "T3월")
        xml = formula_selection_to_ai_xml(self.capture())
        self.assertIn("3월", xml)
        self.assertNotIn("2월", xml)
        self.assertIn('값="-7"', xml)
        self.assertNotIn("72031", repr(self.reader.calls))
        self.assertNotIn("72031", xml)
        self.assertEqual([r[0] for r in self.reader.calls], ["root", "points", "root"])
        self.assertEqual(self.reader.events, [True, False])

    def test_new_sheet_and_switch_back_dispatch_only_matching_addresses(self):
        self.reader = JoinedReader(self.path)
        for (sheet, addr), item in list(self.book["cells"].items()):
            self.book["cells"]["Sheet2", addr] = item
        for sheet in ("Budget", "Sheet2", "Budget", "Sheet2"):
            self.reader.sheet = sheet
            self.assertEqual(self.capture().sheet, sheet)
        self.assertEqual([r[0] for r in self.reader.calls], ["root", "points"] * 2 + ["root"] * 2)
        self.assertEqual(self.build.call_count, 1)

    def test_different_address_on_same_sheet_needs_its_own_plan(self):
        self.reader = JoinedReader(self.path)
        self.book["cells"]["Budget", "D2"] = self.book["cells"]["Budget", "C2"]
        for addr in ("$C$2", "$D$2", "$C$2", "$D$2"):
            self.reader.address = addr
            self.assertEqual(self.capture().address, addr)
        self.assertEqual([r[0] for r in self.reader.calls], ["root", "points"] * 2 + ["root"] * 2)
        self.assertEqual(self.build.call_count, 1)

    def test_changed_script_or_resaved_file_gets_no_previous_plan(self):
        self.reader = JoinedReader(self.path)
        self.capture()
        self.reader.digest = "new-script"
        self.capture()
        self.path.write_bytes(b"other")
        self.capture()
        self.assertEqual([r for r in self.reader.calls if r[0] == "root"], [("root", "indexed")] * 3)
        self.assertEqual(self.build.call_count, 2)

    def test_joined_file_change_aborts_without_second_query(self):
        self.reader = JoinedReader(self.path)
        self.capture()
        self.reader.hook = lambda: self.path.write_bytes(b"other")
        with self.assertRaises(excel.ExcelFormulaError) as failure:
            self.capture()
        self.assertEqual(failure.exception.code, excel.SELECTION_CHANGED)
        self.assertEqual(len(self.reader.calls), 3)

    def test_unsaved_live_root_discards_offers_and_never_reads_the_saved_book(self):
        self.reader = JoinedReader(self.path)
        self.capture()
        live = Reader(self.path).run(("root", "indexed"))
        live[3] = [["number", "401"]]
        live[4] = ["=B2+399"]
        with patch.object(self.reader, "run", return_value=["live_root_v1", live]) as send, \
                patch.object(indexed, "_contents", side_effect=AssertionError("unsaved")):
            result, root = indexed.read_indexed(excel._SnapshotReader(self.reader, None), self.reader.flow_cache)
        self.assertIsNone(result)
        self.assertEqual(root[1].cells[0].formula_a1, "=B2+399")
        self.assertEqual(root[1].cells[0].value, "401")
        self.assertEqual(send.call_count, 1)
        self.assertFalse(self.reader.flow_cache.offers((True, self.reader.digest)))
        self.assertEqual(self.reader.events, [True, False])

    def test_other_file_cannot_hit_even_with_same_book_sheet_and_address(self):
        self.reader = JoinedReader(self.path)
        self.capture()
        self.reader.path = self.path.parent / "second" / self.path.name
        self.reader.path.parent.mkdir()
        self.reader.path.write_bytes(self.path.read_bytes())
        self.capture()
        self.assertEqual([r[0] for r in self.reader.calls], ["root", "points"] * 2)
        self.assertEqual(self.build.call_count, 2)

    def test_plan_limit_retains_most_recent_twelve_selections(self):
        cache = self.reader.flow_cache
        cache.books[self.path] = "file", self.book
        for i in range(1, 20):
            req = ("points", self.path.name, "Budget", f"$C${i}", ((("Budget", "A2", "number"),),),
                   str(self.path), ())
            cache.remember("reader", self.path, "file", cache._stamp(self.path), req)
        self.assertEqual([q[3] for q in cache.offers("reader")], [f"$C${i}" for i in range(19, 7, -1)])
        cache.books.clear()
        self.assertFalse(cache.offers("reader"))

    def test_large_plans_evict_only_oldest_at_384_locations(self):
        cache = self.reader.flow_cache
        cache.books[self.path] = "file", self.book
        for i in range(1, 4):
            locations = [("Budget", f"A{j}", "formula") for j in range(1, 129)]
            chunks = tuple(tuple(locations[k:k+16]) for k in range(0, 128, 16))
            boxes = () if i < 3 else (("Budget", "$C$1", 1),)
            req = ("points", self.path.name, "Budget", f"$C${i}", chunks, str(self.path), boxes)
            cache.remember("reader", self.path, "file", cache._stamp(self.path), req)
        self.assertEqual([q[3] for q in cache.offers("reader")], ["$C$3", "$C$2"])

    def test_joined_response_rejects_wrong_index_identity_and_missing_data(self):
        for mutate in (
            lambda p: p.__setitem__(2, "2"),
            lambda p: p[3].__setitem__(2, "Sheet2"),
            lambda p: p[3].__setitem__(4, []),
            lambda p: p[1][4].__setitem__(0, "=A2"),
        ):
            self.reader = JoinedReader(self.path)
            self.capture()
            self.reader.tamper = mutate
            with self.assertRaises(excel.ExcelFormulaError):
                self.capture()
            self.assertEqual(len(self.reader.calls), 3)

    def test_repacked_chunks_keep_every_point_and_fit_excel_limit(self):
        wanted = {}
        for i in range(1, 27):
            wanted["Long account name'" if i % 2 else "Budget", f"C{i}"] = "number"
        chunks = indexed._chunks(wanted, "Budget")
        self.assertCountEqual([(s, a, k) for (s, a), k in wanted.items()],
                              [entry for chunk in chunks for entry in chunk])
        for chunk in chunks:
            self.assertLessEqual(len(chunk), 16)
            count = len(chunk)
            size = len("CHOOSE({},)") + sum(indexed._term_length(*item, "Budget") + len(str(i))
                                               for i, item in enumerate(chunk, 1)) + 2 * (count - 1)
            self.assertLessEqual(size, 255)

    def test_compact_live_queries_retain_blank_checks_and_exact_coordinates(self):
        wanted = {("Budget", "B2"): "blank", ("매출 '합계'", "Z4"): "formula"}
        for i in range(1, 43):
            wanted["영업 '비용'", f"A{i}"] = "number"
        # Shorter batches are negotiated only with readers that validate zero.
        original = indexed._live_chunks(wanted, "Budget", compact=False)
        packed = indexed._live_chunks(wanted, "Budget", compact=True)
        self.assertNotIn("scalar", [v[2] for b in original for v in b])
        self.assertLess(len(packed), len(original))
        self.assertCountEqual(list(wanted), [(s, a) for b in packed for s, a, k in b])
        for batch in packed:
            self.assertLessEqual(len(batch), 16)
            terms = []
            for sheet, addr, kind in batch:
                self.assertEqual(wanted[sheet, addr], "number" if kind == "scalar" else kind)
                a = addr if sheet == "Budget" else "'" + sheet.replace("'", "''") + "'!" + addr
                term = f'IF(ISBLANK({a}),"",{a})' if kind == "number" else a
                terms.append(f"ISBLANK({a})" if kind == "blank" else term)
            if len(terms) == 1:
                terms.append("1")
            idx = ",".join(str(n + 1) for n in range(len(terms)))
            expression = "CHOOSE({" + idx + "}," + ",".join(terms) + ")"
            self.assertLessEqual(len(expression.encode("utf-16-le")) // 2, 255)

    def test_v3_reads_changed_inputs_even_with_same_selected_total(self):
        class BatchReader(Reader):
            version = "indexed_root_v3"
            numbers = list(range(16))

            def run(self, request):
                self.calls.append(request)
                if request[0] == "root":
                    data = ["indexed_root_v1", str(self.path), f"[{self.path.name}]Budget!$C$2",
                            [["number", "120"]], ["=SUM(Sheet2!A1:A16)"], ["=SUM(Sheet2!R1C1:R16C1)"], "automatic"]
                    return [self.version, data, "0", []]
                return ["indexed_values_v1", *request[1:4],
                        [[["number", str(self.numbers[int(a[1:]) - 1])] for s, a, k in b] for b in request[4]], []]

        self.book["cells"]["Budget", "C2"] = ("number", "=SUM(Sheet2!A1:A16)", None, "General")
        for n in range(1, 17):
            self.book["cells"]["Sheet2", f"A{n}"] = ("number", None, None, "General")
        self.reader = BatchReader(self.path)
        self.reader.version = "indexed_root_v2"
        previous = formula_selection_to_ai_xml(self.capture())
        self.assertNotIn("scalar", repr(self.reader.calls[-1]))
        self.reader.digest = "new-reader"
        self.reader.version = "indexed_root_v3"
        self.assertEqual(previous, formula_selection_to_ai_xml(self.capture()))
        self.assertEqual(self.reader.calls[-2], ("root", "indexed"))
        self.assertIn("scalar", repr(self.reader.calls[-1]))
        self.reader.flow_cache.clear_plans()
        self.reader.numbers[:2] = [1, 0]
        latest = self.capture()
        self.assertEqual(latest.cells[0].value, "120")
        self.assertEqual([c.value for c in latest.cells[0].references[0].cells[:2]], ["1", "0"])
        self.assertNotEqual(previous, formula_selection_to_ai_xml(latest))
        self.assertEqual(self.build.call_count, 1)
        self.assertEqual(self.reader.events, [True, False])
        self.reader.digest = "previous-reader"
        self.reader.version = "indexed_root_v2"
        restored = self.capture()
        self.assertEqual(self.reader.calls[-2], ("root", "indexed"))
        self.assertNotIn("scalar", repr(self.reader.calls[-1]))
        self.assertEqual(formula_selection_to_ai_xml(latest), formula_selection_to_ai_xml(restored))

    @unittest.skipUnless(sys.platform == "darwin", "requires Cocoa")
    def test_native_failure_does_not_retry_changed_selection(self):
        program = 'on tabledownreadv1(argList)\nreturn {"error","selection_changed"}\nend tabledownreadv1'
        with patch.object(excel.NSAppleScriptExecutor, "_built_in_reader", None), \
                patch("tablemark.excel_reader.reader_source", return_value=program) as source:
            native = excel.NSAppleScriptExecutor()
            with patch.object(native, "run", side_effect=AssertionError("retried")):
                with self.assertRaises(excel.ExcelFormulaError) as error:
                    excel._SnapshotReader(native, None)(lambda: self.fail("recompiled"), "root", "indexed")
            self.assertEqual(error.exception.code, excel.SELECTION_CHANGED)
            source.assert_called_once_with()

    @unittest.skipUnless(sys.platform == "darwin", "requires Cocoa")
    def test_native_reader_compiles_fixed_source_once_and_never_runs_personal_code(self):
        program = ('on tabledownreadv1(argList)\n'
                   'return {item 1 of argList, item 2 of argList}\n'
                   'end tabledownreadv1')
        with patch.object(excel.NSAppleScriptExecutor, "_built_in_reader", None), \
                patch("tablemark.excel_reader.reader_source", return_value=program) as source, \
                patch("tablemark.excel_attachment._execute", side_effect=AssertionError("attached")):
            for arg in ("indexed", '예산 "x" ! 출력', "계획\n한 줄"):
                self.assertEqual(excel.NSAppleScriptExecutor().run_indexed(("root", arg)), ["root", arg])
            source.assert_called_once_with()

    def test_live_fallback_reuses_code_but_not_results_or_area_checks(self):
        calls, checks = [], []

        class Native:
            flow_cache = object()
            supports_indexed_requests = True
            run_indexed = staticmethod(calls.append)
            run = staticmethod(calls.append)

        reader = excel._SnapshotReader(Native(), lambda: checks.append(len(calls)))
        expected = [(kind, "sheet") for kind in ("references", "inputs", "inputs", "formats", "labels")]
        for request in expected:
            reader(lambda: self.fail("recompiled"), *request)
        reader(lambda: "specialized", "areas", "sheet")
        self.assertEqual(calls, [*expected, "specialized"])
        self.assertEqual(checks, [0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6])

    def test_personal_reader_never_switches_to_the_built_in_script(self):
        self.reader.supports_indexed_requests = True
        self.reader.run_indexed = lambda request: self.fail("reader changed")
        self.capture()
        self.assertEqual([r[0] for r in self.reader.calls], ["root", "points"])

    @unittest.skipUnless(sys.platform == "darwin", "requires OSAKit")
    def test_direct_source_accepts_integer_caption_box_size_and_joined_plan(self):
        from tablemark.excel_reader import compile_document
        plan = ("points", "a.xlsx", "Budget", "$C$2", ((("Budget", "A2", "number"),),),
                "/a.xlsx", (("Budget", "$C$1", 1),))
        for request in (plan, ("root", "indexed", (plan,))):
            self.assertTrue(compile_document(indexed._direct(request)))

    def test_single_scan_across_sheets_and_files_and_invalidate_on_save(self):
        for (sheet, addr), item in list(self.book["cells"].items()):
            self.book["cells"]["Sheet2", addr] = item
        self.capture()
        self.reader.sheet = "Sheet2"
        self.capture()
        self.assertEqual(self.reader.events, [True, False])
        other = self.path.with_name("second.xlsx")
        other.write_bytes(b"other")
        self.reader.path = other
        self.capture()
        self.reader.path = self.path
        self.capture()
        self.assertEqual(self.reader.events, [True, False] * 2)
        self.path.write_bytes(b"other")  # same size, different contents
        self.capture()
        self.assertEqual(self.reader.events, [True, False] * 3)
        self.assertEqual(self.build.call_count, 3)
        self.assertEqual([r[0] for r in self.reader.calls], ["root", "points"] * 5)

    def test_amounts_and_format_sections_are_always_live(self):
        first = self.capture()
        self.reader.number = "-4"
        second = self.capture()
        self.assertEqual(first.cells[0].references[1].cells[0].value, "2")
        self.assertEqual(second.cells[0].references[1].cells[0].value, "-4")
        self.assertTrue(first.flow.steps[2].percent)
        self.assertFalse(second.flow.steps[2].percent)
        self.assertNotIn("-4", repr(self.reader.flow_cache.books))

    def test_caption_formula_uses_current_text_and_one_request(self):
        self.book["cells"]["Budget", "C1"] = ("text", '=TEXT(TODAY(),"m월")', "1월", None)
        self.book["computed_titles"].add(("Budget", "C1"))
        xml = formula_selection_to_ai_xml(self.capture())
        self.assertIn("2월", xml)
        self.assertNotIn("1월", xml)
        self.assertEqual(len(self.reader.calls), 2)

    def test_previously_empty_formula_can_supply_a_heading(self):
        self.book["cells"]["Budget", "C1"] = ("text", '=IF(A2>0,"2월","")', None, None)
        self.book["computed_titles"].add(("Budget", "C1"))
        self.assertIn("2월", formula_selection_to_ai_xml(self.capture()))
        self.assertEqual(self.reader.calls[-1][6], (("Budget", "$C$1", 1),))

    def test_no_live_rectangle_limit_on_in_memory_inference(self):
        with patch.object(live_flow, "MAX_LABEL_CELLS", 1), patch.object(live_flow, "MAX_LABEL_AREAS", 1):
            out = ElementTree.fromstring(formula_selection_to_ai_xml(self.capture())).find("계산흐름")
        self.assertTrue(out.findall("제목"))
        self.assertIsNone(out.get("누락"))

    def test_existing_approved_reader_root_is_consumed_once(self):
        plain_root = ["flow_root_v1", ["ok_mask_v2", "Book.xlsx", "Budget", "$C$2", "1", "1", "1", "automatic"],
                      [["number", "1"]], "=1", "present", "=1"]
        with patch.object(self.reader, "run", return_value=plain_root) as send:
            result, root = indexed.read_indexed(excel._SnapshotReader(self.reader, None), self.reader.flow_cache)
        self.assertIsNone(result)
        self.assertEqual(root[1].cells[0].formula_a1, "=1")
        send.assert_called_once_with(("root", "indexed"))
        self.assertEqual(self.reader.events, [])

    def test_unavailable_index_closes_indicator_and_preserves_root(self):
        self.build.side_effect = ValueError("unsupported")
        for i in range(2):
            result, root = indexed.read_indexed(excel._SnapshotReader(self.reader, None), self.reader.flow_cache)
            self.assertIsNone(result)
            self.assertEqual(root[1].cells[0].value, "3")
        self.assertEqual(self.reader.events, [True, False])
        self.assertEqual(self.build.call_count, 1)

    def test_file_changed_during_scan_cancels_before_inputs(self):
        def update(data, suffix, *, decoder=None):
            self.path.write_bytes(b"modified")
            return self.book
        self.build.side_effect = update
        with self.assertRaises(excel.ExcelFormulaError) as failure:
            self.capture()
        self.assertEqual(failure.exception.code, excel.SELECTION_CHANGED)
        self.assertEqual(self.reader.events, [True, False])
        self.assertFalse(self.reader.flow_cache.books)
        self.assertEqual(len(self.reader.calls), 1)

    def test_changed_while_fetching_live_values_is_not_published(self):
        self.reader.hook = lambda: self.path.write_bytes(b"changed")
        with self.assertRaises(excel.ExcelFormulaError) as failure:
            self.capture()
        self.assertEqual(failure.exception.code, excel.SELECTION_CHANGED)
        self.assertEqual(len(self.reader.calls), 2)

    def test_unsupported_input_uses_live_reader_without_repeating_root(self):
        self.book["cells"]["Budget", "B2"] = ("text", None, "plain", None)
        with patch.object(excel, "_read_formulas", side_effect=excel.ExcelFormulaError("cancelled")) as fallback:
            with self.assertRaises(excel.ExcelFormulaError):
                self.capture()
        self.assertEqual(fallback.call_args.kwargs["root"][1].address, "$C$2")
        self.assertEqual(len(self.reader.calls), 1)

    def test_no_script_injection_or_external_range(self):
        for addr in ("A1:B2", "A1)", "A1+1", "XFE1", "A0", "A1048577"):
            with self.subTest(addr=addr), self.assertRaises((indexed._UseLiveReader, ValueError)):
                indexed._chunks({("Sheet", addr): "number"}, "Sheet")
        with self.assertRaises(indexed._UseLiveReader):
            indexed._chunks({("[other]Sheet", "B2"): "number"}, "Sheet")

    @unittest.skipUnless(sys.platform == "darwin", "requires Cocoa")
    def test_async_reader_marshals_progress_to_main_thread_and_skips_reuse(self):
        from Foundation import NSDate, NSRunLoop, NSThread
        events = []
        def progress(active):
            events.append((active, NSThread.isMainThread()))
        with patch.object(excel, "_excel_executor", return_value=self.reader), \
                patch.object(indexed, "workbook_cache", self.reader.flow_cache), \
                patch.object(indexed.excel_index, "prepare_decoder", return_value=object()) as prepare:
            for _ in range(2):
                finished = []
                excel_flow.start_batched_read(lambda: None, lambda *args: finished.append(args),
                                              analysis_progress=progress)
                end = NSDate.dateWithTimeIntervalSinceNow_(3)
                while not finished and end.timeIntervalSinceNow() > 0:
                    NSRunLoop.currentRunLoop().runUntilDate_(NSDate.dateWithTimeIntervalSinceNow_(.03))
                self.assertTrue(finished)
                self.assertIsNone(finished[0][1])
        prepare.assert_called_once_with()
        self.assertIs(self.build.call_args.kwargs["decoder"], prepare.return_value)
        self.assertEqual(events, [(True, True), (False, True)])

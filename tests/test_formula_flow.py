"""Verify live selections and saved workbooks against the same portable graph."""

import json
import shutil
import subprocess
import sys
import unicodedata
import unittest
from dataclasses import replace
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName

from tablemark.converter import live_flow as live
from tablemark.converter.flow_context import (
    Flow,
    Label,
    Step,
    address,
    cycle_keys,
    flow_xml,
    infer_labels,
    months,
    percent_format,
    point,
)
from tablemark.converter.formula_export import (
    ExcelFormulaReference,
    ExcelFormulaSelection,
    ExcelReferenceCell,
    ExcelSelectionCell,
    formula_copy_notice_key,
    formula_selection_to_ai_xml,
    formula_selection_to_xml,
)
from tests.test_formula_trace_skill import CLI, save_caches


def ref(sheet, addr, *values):
    return ExcelFormulaReference(sheet, addr, tuple(ExcelReferenceCell(*v) for v in values))


def selection(*cells):
    addr = cells[0].address if len(cells) == 1 else f"{cells[0].address}:{cells[-1].address}"
    return ExcelFormulaSelection("demo.xlsx", "결과", addr, len(cells), 1, cells, "automatic", "done")


def read_from(source, history=None):
    def fetch(areas, *, labels):
        if history is not None:
            history.append((labels, areas))
        out = {}
        for a in areas:
            for key in a.keys():
                v = source.get(key)
                if labels:
                    out[key] = v if v is None or isinstance(v, str) else False
                elif isinstance(v, live.Reading):
                    out[key] = v
        return out

    return fetch


def fact():
    inputs = (ref("산출", "$D$12", ("$D$12", "3000", "number")),)
    s = selection(
        ExcelSelectionCell("$D$15", "3000", "=산출!D12", "=산출!R[-3]C", inputs, value_kind="number")
    )
    grid = {
        ("결과", "A14"): "외부몰",
        ("결과", "B14"): "판매량",
        ("결과", "B15"): "매출액",
        ("결과", "C4"): "7월",
        ("결과", "D5"): "예산",
        ("결과", "A1"): "단위: 원",
        ("산출", "C4"): "6월",
        ("산출", "D5"): "계획",
        ("산출", "A12"): "외부몰",
        ("산출", "B12"): "매출액",
        ("산출", "D12"): live.Reading("3000", "number", "=B20*C20"),
        ("산출", "B20"): live.Reading("1500", "number"),
        ("산출", "C20"): live.Reading("2", "number"),
        ("산출", "A20"): "고객@example.org",
        ("산출", "D21"): "관계없는 매출",
        ("결과", "C15"): "광고비 비밀",
    }
    return s, grid


class CalculationFlowTests(unittest.TestCase):
    def test_skill_copy_is_portable_and_current(self):
        desktop = CLI.parents[3] / "tablemark/converter/flow_context.py"
        self.assertEqual(desktop.read_bytes(), CLI.with_name("flow_context.py").read_bytes())

    def test_rectangle_and_underlying_source_addresses(self):
        self.assertEqual(point("$XFD$1048576"), (1048576, 16384))
        for v in [(-1, 2), (1, -2), (0, 1), (1, 16385), (1048577, 1)]:
            with self.assertRaises(ValueError):
                address(*v)
        for v in ("A0", "XFE3", "A1:Z9", "A1048577"):
            with self.assertRaises(ValueError):
                point(v)

    def test_table_and_two_formula_dialects_have_one_explicit_optional_graph(self):
        base, grid = fact()
        log = []
        s = live.enrich(base, read_from(grid, log))
        self.assertEqual([x[0] for x in log], [False, False, True])
        self.assertEqual(
            [v.key for v in s.flow.steps],
            [("결과", "D15"), ("산출", "D12"), ("산출", "B20"), ("산출", "C20")],
        )
        for render in (formula_selection_to_ai_xml, formula_selection_to_xml):
            old = ET.fromstring(render(base))
            self.assertIsNone(old.find("계산흐름"))
            text = render(s)
            root = ET.fromstring(text)
            graph = root.find("계산흐름")
            self.assertEqual(graph.get("셀수"), "4")
            self.assertEqual(graph.find("셀").get("입력"), "c2")
            self.assertEqual(graph.findall("셀")[1].get("입력"), "c3 c4")
            labels = {k.get("id"): k for k in graph.findall("제목")}
            self.assertEqual(
                {labels[k].get("값") for k in graph.find("셀").get("제목").split()},
                {"외부몰", "매출액", "7월", "예산", "단위: 원"},
            )
            self.assertEqual(
                graph.find("참조월차이").attrib, {"결과": "c1", "입력": "c2", "판정": "확인필요"}
            )
            self.assertNotIn("example.org", text)
            self.assertNotIn("비밀", text)
            self.assertNotIn("관계없는", text)
            for r in (old, root):
                for el in r.iter():
                    el.tail = None
            root.remove(graph)
            self.assertEqual(ET.tostring(root), ET.tostring(old))
            self.assertIsNone(formula_copy_notice_key(s))

    def test_repeated_edges_are_not_cycles_and_real_cycle_stops(self):
        s, grid = fact()
        grid["산출", "D12"] = live.Reading("3000", "number", "=B20+B20+결과!D15")
        got = live.enrich(s, read_from(grid))
        self.assertEqual(got.flow.cycles, (("결과", "D15"),))
        self.assertEqual(len(got.flow.steps), 3)
        self.assertEqual(len(got.flow.steps[1].inputs), 2)
        self.assertEqual(formula_copy_notice_key(got), "partial_flow")
        self.assertEqual(
            formula_copy_notice_key(replace(got, calculation_state="pending")), "partial_flow_and_calculation"
        )
        self.assertFalse(
            cycle_keys((Step(("X", "A1"), 0, "number", "1", inputs=(("X", "B1"), ("X", "B1"))),))
        )

    def test_no_retry_of_missing_direct_ref_and_unsupported_paths(self):
        s, grid = fact()
        c = replace(s.cells[0], formula_a1="=산출!D12+INDIRECT(A99)+'[other.xlsx]X'!F9")
        log = []
        got = live.enrich(replace(s, cells=(c,)), read_from(grid, log))
        self.assertIn("direct_reference_unavailable", got.flow.steps[0].issues)
        self.assertGreaterEqual(len(got.flow.steps[0].issues), 2)
        for labels, requests in log:
            for a in requests:
                self.assertIn(a.sheet, ("산출", "결과"))
                if not labels:
                    self.assertNotIn(("결과", "A99"), tuple(a.keys()))

    def test_partial_range_has_no_dangling_nodes_or_false_zero(self):
        s, grid = fact()
        grid["산출", "D12"] = live.Reading("3000", "number", "=SUM(B20:D20)")
        got = live.enrich(s, read_from(grid))
        self.assertEqual(len(got.flow.steps), 2)
        self.assertFalse(got.flow.steps[1].inputs)
        self.assertIn("read_failed", got.flow.steps[1].issues)
        grid["산출", "D20"] = live.Reading(None, "blank")
        grid["산출", "C20"] = live.Reading("0", "number")
        got = live.enrich(s, read_from(grid))
        self.assertEqual([(x.kind, x.value) for x in got.flow.steps[-2:]], [("number", "0"), ("blank", None)])

    def test_larger_heading_areas_preserve_sparse_windows_and_never_fill_gaps(self):
        targets = [("보고", "AZ32"), ("외부몰", "AQ16"), ("외부몰", "AE48")]
        expected = {k for s, a in targets for k in live._window(s, *point(a))}
        seen = []

        def reader(areas, *, labels):
            self.assertTrue(labels)
            self.assertLessEqual(len(areas), live.MAX_LABEL_AREAS)
            flat = [k for a in areas for k in a.keys()]
            self.assertEqual(len(flat), len(expected))
            self.assertEqual(set(flat), expected)
            seen.append(areas)
            return {k: "7월" if k[1] == "AZ1" else None for k in flat}

        small = live._labels_for(targets, reader, {})
        large = live._labels_for(targets, reader, {}, area_cells=1024)
        self.assertEqual(small, large)
        self.assertFalse(large[1])
        self.assertLess(len(seen[1]), len(seen[0]))
        self.assertLessEqual(max(a.size for a in seen[0]), 255)
        self.assertLessEqual(max(a.size for a in seen[1]), 1024)
        self.assertGreater(max(a.size for a in seen[1]), 255)

    def test_axis_first_reuses_headings_and_only_adds_missing_rectangles(self):
        rows = (100, 160, 230)
        keys = [("결과", f"Z{r}") for r in rows]
        for local in (True, False):
            source = {("결과", "A1"): "단위: 원", ("결과", "Z2"): "7월"}
            for r in rows:
                source["결과", f"R{r}"] = "매출액"
                if local:
                    for y in (r - 2, r - 10):
                        source["결과", f"R{y}"] = "항목"
                        source["결과", f"Z{y}"] = "5월"
                        source["결과", f"R{y - 1}"] = "단위: 천원"
            cells = []
            for r in range(rows[0], rows[-1] + 1):
                value = source.get(("결과", f"Z{r}"))
                if r in rows:
                    cells.append(ExcelSelectionCell(f"$Z${r}", "2", "=1+1", value_kind="number"))
                else:
                    cells.append(ExcelSelectionCell(f"$Z${r}", value, value_kind="text" if value else "blank"))
            log = []
            result = live.enrich(selection(*cells), read_from(source, log), label_area_cells=1024)
            expected, _ = live._labels_for(keys, read_from(source), {})
            self.assertEqual({s.key: s.labels for s in result.flow.steps}, expected)
            self.assertTrue(all(any(t.text == ("단위: 천원" if local else "단위: 원")
                                    for t in s.labels) for s in result.flow.steps))
            self.assertEqual(len(log), 1 if local else 2)
            reads = [p for labels, batch in log for a in batch for p in a.keys()]
            self.assertEqual(len(reads), len(set(reads)))
            self.assertEqual(("결과", "A1") in reads, not local)

    def test_missing_extra_context_never_exposes_an_unverified_row_key(self):
        rows = (100, 160, 230)
        cells = [ExcelSelectionCell(f"$Z${r}", "2", "=1+1", value_kind="number") if r in rows
                 else ExcelSelectionCell(f"$Z${r}", None, value_kind="blank")
                 for r in range(rows[0], rows[-1] + 1)]
        source = {("결과", f"A{r}"): "판매량" for r in rows}
        source.update({("결과", "A1"): "개인정보", ("결과", "Z2"): "7월"})
        log = []
        def fetch(areas, *, labels):
            result = read_from(source, log)(areas, labels=labels)
            if len(log) > 1:
                result.pop(("결과", "A1"))
            return result

        result = live.enrich(selection(*cells), fetch, label_area_cells=1024)
        self.assertEqual(len(log), 2)
        self.assertEqual(result.flow.issues, ("label_read_failed",))
        self.assertTrue(all(not s.labels for s in result.flow.steps))

    def test_failed_shared_corner_also_invalidates_previously_resolved_titles(self):
        keys = [("S", "Z100"), ("S", "Z200"), ("T", "Z100")]
        fields = {("S", "T99"): "항목", ("S", "Z99"): "7월", ("S", "T95"): "항목",
                  ("S", "Z95"): "6월", ("S", "T100"): "매출액", ("S", "Z100"): False,
                  ("S", "Z200"): False, ("S", "T200"): "영업이익", ("T", "Z1"): "3월"}

        def fetch(areas, *, labels):
            return {p: fields.get(p) for a in areas for p in a.keys() if p != ("S", "A1")}

        full, clipped = live._label_plan(keys, 1024)
        first, extra = live._axis_plan(keys, full, clipped)
        self.assertTrue(any(("S", "A1") in a.keys() for a in extra))
        output = live._captions(keys, fetch(first, labels=True), first, clipped, {}, None,
                                extra=extra, fetch=fetch)
        self.assertEqual(output, live._labels_for(keys, fetch, {}, area_cells=1024))
        labels, issues = output
        self.assertEqual(issues, ("label_read_failed",))
        self.assertEqual(labels[keys[0]], ())
        self.assertEqual(labels[keys[1]], ())
        self.assertTrue(labels[keys[2]])

    def test_merged_title_cache_is_scoped_to_sheet_and_copy(self):
        keys = [("서울", "D5"), ("부산", "D5"), ("서울", "E5")]
        for value in ("단위: 원", "단위: 억원"):
            data = {("서울", "A1"): value, ("서울", "C2"): "9월",
                    ("부산", "A1"): "단위: 천원", ("부산", "C2"): "3월"}
            labels, issues = live._labels_for(keys, read_from(data), {})
            self.assertFalse(issues)
            for key in keys:
                self.assertEqual({a.text for a in labels[key]},
                                 {value, "9월"} if key[0] == "서울" else {"단위: 천원", "3월"})

    def test_stale_direct_and_selected_values_fail_closed(self):
        s, grid = fact()
        grid["산출", "D12"] = live.Reading("3", "number")
        with self.assertRaises(live.ChangedDuringRead):
            live.enrich(s, read_from(grid))
        other = replace(
            s.cells[0], formula_a1="=D15", references=(ref("결과", "$D$15", ("$D$15", "1", "number")),)
        )
        with self.assertRaises(live.ChangedDuringRead):
            live.enrich(replace(s, cells=(other,)), read_from(grid))

    def test_limits_are_explicit_and_the_original_selection_is_unchanged(self):
        s, grid = fact()
        for name, amount, expected in (
            ("MAX_ROOTS", 0, "target_limit"),
            ("MAX_NODES", 1, "node_limit"),
            ("MAX_DEPTH", 0, "depth_limit"),
            ("MAX_CHARS", 2, "flow_text_limit"),
            ("MAX_LABEL_CELLS", 1, "label_window_limit"),
            ("MAX_REGIONS", 0, "flow_range_count_limit"),
        ):
            with self.subTest(name=name), patch.object(live, name, amount):
                got = live.enrich(s, read_from(grid))
                self.assertIn(expected, formula_selection_to_ai_xml(got))
                self.assertIsNone(s.flow)
                self.assertEqual(got.cells, s.cells)
        with self.assertRaisesRegex(ValueError, "flow_size_limit"):
            flow_xml(Flow(()), "book", "cache", "unknown", max_bytes=8)
        with self.assertRaisesRegex(ValueError, "invalid_flow_character"):
            flow_xml(Flow(()), "book\01", "cache", "unknown")

    def test_header_sources_and_month_boundaries(self):
        def labels(data, key):
            return infer_labels(*point(key), lambda r, c: data.get(address(r, c)))

        data = {
            "B1": "7월",
            "E1": "8월",
            "C2": "예산",
            "H1": "9월",
            "B3": "광고비",
            "D3": "비밀",
            "F2": "실적",
            "D2": "비고",
            "G1": False,
        }
        self.assertIn(Label("기간", "B1", "7월"), labels(data, "C5"))
        self.assertFalse(labels({**data, "C3": "sample@example.org"}, "C5"))
        self.assertIn(Label("기간", "E1", "8월"), labels(data, "F5"))
        self.assertNotIn("7월", [h.text for h in labels(data, "F5")])
        self.assertFalse(any(h.role == "기간" for h in labels(data, "G5")))
        self.assertIn(Label("열", "B2", "04"), labels({"A2": "03", "B2": "04"}, "B4"))
        self.assertNotIn("8월", [h.text for h in labels({"A1": "기간", "A2": "8월", "A3": "7월"}, "A3")])

    def test_english_periods_accept_headings_but_not_names_or_messages(self):
        names = "January February March April May June July August September October November December"
        for n, name in enumerate(names.split(), 1):
            for caption in (name, name[:3].upper(), f"{name} 2026 Actual", f"2026-{name[:3]}"):
                with self.subTest(caption=caption):
                    self.assertEqual(months(caption), {n})
                    labels = infer_labels(2, 2, lambda r, c: caption if (r, c) == (1, 2) else None)
                    self.assertIn(Label("기간", "B1", caption), labels)
        for caption in ("May John", "July Smith", "Mar 23 private", "Payout for John",
                        "Payout password", "Payout note", "Janet", "Market"):
            with self.subTest(caption=caption):
                self.assertFalse(months(caption))
                self.assertFalse(infer_labels(2, 2, lambda r, c: caption if (r, c) == (1, 2) else None))

    def test_comparison_caption_keeps_the_actual_heading_even_if_inputs_disagree(self):
        data = {"B2": "Y21. 실적", "D2": "Y21. 계획", "F2": "계획대비",
                "H2": "전년대비", "I3": "%", "A5": "매출액"}

        def labels(**extra):
            grid = {**data, **extra}
            return infer_labels(5, 9, lambda r, c: grid.get(address(r, c)), percent=True)

        self.assertIn(Label("구분", "H2", "전년대비"), labels())
        self.assertNotIn("계획대비", [item.text for item in labels()])
        for extra in ({"H1": "비고"}, {"H2": "전년대비 분석 필요"}, {"I2": False}):
            self.assertNotIn("H2", [item.address for item in labels(**extra)])

    def test_ppl_expense_keeps_only_the_line_item_and_never_a_note(self):
        def labels(value, heading="전체"):
            grid = {"B2": heading, "D2": "8월", "B5": value}
            return infer_labels(5, 4, lambda r, c: grid.get(address(r, c)))

        self.assertIn(Label("항목", "B5", "PPL 발생액"), labels("PPL 발생액"))
        self.assertNotIn("B5", [item.address for item in labels("PPL 발생액 확인 요청")])
        self.assertNotIn("B5", [item.address for item in labels("PPL 발생액", "비고")])

    def test_private_caption_cannot_cross_columns_and_ordinary_record_is_not_a_header(self):
        for text in ("8월 퇴직예정", "8월", "단위: 백만원 사내비밀", "단위: 원", "실적"):
            data = {"A1": "비고", "A2": text, "B1": "7월 예산"}
            got = infer_labels(3, 2, lambda r, c: data.get(address(r, c)))
            self.assertEqual(got, (Label("기간", "B1", "7월 예산"),))
        data = {"A1": "채널", "B1": "기간", "C1": "예산", "B2": "6월", "A3": "외부몰", "B3": "7월"}
        got = infer_labels(3, 3, lambda r, c: data.get(address(r, c)))
        self.assertEqual({h.text for h in got}, {"외부몰", "7월", "예산"})

    def test_financial_line_items_and_months_are_not_notes_or_section_titles(self):
        data = {
            "C4": "22.1월",
            "U4": "22.7월",
            "J16": "배너광고",
            "J17": "프로모션",
            "J18": "기 타",
            "J21": "물류비",
        }

        def captions(extra):
            grid = {**data, **extra}
            return infer_labels(21, 21, lambda r, c: grid.get(address(r, c)))

        self.assertEqual(captions({}), (Label("기간", "U4", "22.7월"), Label("항목", "J21", "물류비")))
        for block in ({"J1": "기타"}, {"J18": "비고"}, {"J18": "내용"}, {"J17": None}, {"J1": "성명"}):
            self.assertEqual(captions(block), (Label("기간", "U4", "22.7월"),))

    def test_financial_axis_with_unit_instead_of_item_heading(self):
        data = {
            "B4": "[단위:억]", "C4": "22.1월", "E4": "22.2월", "AA4": "22.3Q",
            "B5": "매출", "B6": "봄라임농장", "B7": "여름라임농장",
            "C5": False, "C6": False, "C7": False, "AA7": False, "AB7": False,
        }

        def headings(changes, percent=False):
            grid = {**data, **changes}
            return infer_labels(7, 28 if percent else 27, lambda r, c: grid.get(address(r, c)), percent=percent)

        self.assertIn(Label("항목", "B7", "여름라임농장"), headings({}))
        self.assertIn(Label("항목", "B7", "여름라임농장"), headings({}, True))
        self.assertNotIn("봄라임농장", [h.text for h in headings({})])
        self.assertNotIn("[단위:억]", [h.text for h in headings({}, True)])
        for extra in (
            {"B1": "성 명"}, {"B2": "비고"}, {"B3": "메모"}, {"B4": "예시"},
            {"B5": "상세"}, {"C4": "기준"}, {"C6": None}, {"B6": None}, {"AA4": None},
            {"B7": "김예시"}, {"B7": "고객명김예시"}, {"B7": "공유금지자료"},
            {"B7": "개인상담내역"}, {"B7": "확인 부탁드려요"}, {"B7": "010-0000-0000"},
            {"B7": "김예시병가중"}, {"B7": "김예시퇴사예정"}, {"B7": "특이사항있음"},
            {"B7": "김예시팀장"}, {"B7": "유의사항전달"}, {"B7": "김예시휴직중"},
            {"B7": "김예시입원중"}, {"B7": "매출공유금지"}, {"B7": "매출 공유 금지"},
            {"B7": unicodedata.normalize("NFD", "김예시입원중")},
        ):
            with self.subTest(extra=extra):
                self.assertFalse([h for h in headings(extra) if h.address == "B7"])
        for title in ("사업명", "권역", "부문명"):
            second = headings({"Z4": title, "Z7": "수도권"})
            self.assertEqual({h.address for h in second}, {"AA4", "Z7"})
        for title in ("■ 김예시병가중", "■ 매출공유금지", "■ 김예시 입원 중"):
            self.assertNotIn("B3", {t.address for t in headings({"B3": title})})
        self.assertIn(Label("항목", "B7", "매입원가"), headings({"B7": "매입원가"}))

    def test_channel_title_and_units_belong_to_the_local_profit_statement(self):
        grid = {
            "B2": "채널별 매출 - 홈쇼핑", "B4": "[단위:억]", "C4": "22.1월", "U4": "22.7월",
            "B5": "매출", "C5": False, "U5": False,
            "B56": "채널별 매출 - 외부몰", "B57": False, "B58": "단위: 천원",
            "C58": "23.1월", "U58": "23.7월", "B59": "매출", "C59": False, "U59": False,
            "B60": "봄라임농장", "C60": False, "U60": False,
            "B62": "매출이익", "C62": False, "U62": False, "V62": False,
        }

        def labels(r, c, **extra):
            values = {**grid, **extra}
            return infer_labels(r, c, lambda y, x: values.get(address(y, x)), percent=c == 22)

        for r, c, cell in [(59, 21, "B59"), (60, 21, "B60"), (62, 22, "B62")]:
            expected = {"B56", "U58", cell}
            if c == 21:
                expected.add("B58")
            self.assertEqual({v.address for v in labels(r, c)}, expected)
        for title in ("채널별 매출 - 김예시", "주의 외부몰", "채널별 매출 - 외부몰 공유금지", None):
            self.assertFalse([v for v in labels(59, 21, B56=title) if v.role == "그룹"])
        self.assertFalse([v for v in labels(59, 21, B57="다른 표") if v.role == "그룹"])

    def test_right_hand_year_has_its_own_item_and_unit_across_month_pairs(self):
        fields = {
            "B2": "채널별 매출 - 외부몰", "B4": "[단위:억]", "C4": "22.1월",
            "B5": "매출", "B6": "봄라임농장", "C5": False, "C6": False,
            "AX4": "단위: 천원", "AY4": "21.1월", "BK4": "21.7월", "BU4": "21.12월",
            "AX5": "매출", "AX6": "여름라임농장", "AY5": False, "AY6": False,
            "BK6": False, "BL6": False, "BU6": False, "BV6": False,
            "BJ1": "비고", "BJ6": "메모", "BB6": "직원 급여", "BD6": "광고비",
        }
        trace = [("보고", pos) for pos in ("BK6", "BL6", "BU6", "BV6")]

        def reader(areas, *, labels):
            return {p: fields.get(p[1]) for a in areas for p in a.keys()}

        for key in trace:
            percent = key[1] in ("BL6", "BV6")
            h, issues = live._labels_for([key], reader, {}, {key: percent})
            self.assertFalse(issues)
            period = "BK4" if key[1] in ("BK6", "BL6") else "BU4"
            expected = {"AX6", period}
            if not percent:
                expected.add("AX4")
            self.assertEqual({t.address for t in h[key]}, expected)
        fields["AX1"] = "개인정보"
        h, issues = live._labels_for(trace, reader, {})
        self.assertFalse(issues)
        self.assertFalse([t for titles in h.values() for t in titles if t.role != "기간"])

    def test_month_pairs_after_hidden_columns_and_unlabelled_following_table(self):
        fields = {
            "B2": "채널별 매출 - 홈쇼핑", "B4": "[단위:억]", "C4": "22.1월", "B5": "매출",
            "B6": "봄라임농장", "C5": False, "C6": False,
            "AP4": "단위: 천원", "AQ4": "23년 01월", "DB4": "23년 04월",
            "AP5": "매출", "AP6": "여름라임농장", "AQ5": False, "AQ6": False, "DB6": False,
            "AP10": "영업이익", "DB10": False, "AP14": "비용", "DB14": False, "DC14": False,
        }
        def values(r, c):
            return fields.get(address(r, c))

        first = {t.address for t in infer_labels(*point("DB6"), values)}
        self.assertEqual(first, {"AP4", "AP6", "DB4"})
        # A second table below two fully empty rows has no known unit or period.
        tail = {t.address for t in infer_labels(*point("DC14"), values)}
        self.assertEqual(tail, {"AP14"})
        self.assertLessEqual(len(list(live._window("S", 32, 16384))), 2048)

    def test_yearly_comparison_uses_current_scale_and_channel_not_preceding_months(self):
        fields = {
            "B4": "단위: 원", "C4": "7월", "B5": "매출",
            "B71": "[단위:억]", "C71": "23년 7월", "B72": "매출", "C72": False,
            "C92": "전사", "I92": "홈쇼핑", "B93": "단위: 천원",
            "C93": "Y.21", "E93": "Y.22", "G93": "증감", "I93": "Y.21",
            "B94": "매출", "C94": False, "B95": "봄라임농장", "C95": False,
        }
        for c, refs in (
            (3, {"C92", "B93", "C93", "B95"}), (5, {"C92", "B93", "E93", "B95"}),
            (7, {"C92", "B93", "G93", "B95"}), (9, {"I92", "B93", "I93", "B95"}),
        ):
            headings = infer_labels(95, c, lambda r, x: fields.get(address(r, x)))
            self.assertEqual({v.address for v in headings}, refs)
        fields["I92"] = "김예시"
        headings = infer_labels(95, 9, lambda r, x: fields.get(address(r, x)))
        self.assertFalse([v for v in headings if v.role == "그룹"])

    def test_sensitive_headers_override_axis_and_never_supply_dates_as_periods(self):
        for title in (
            "생년월일",
            "DOB",
            "Date of birth",
            "성 명",
            "계좌번호",
            "설명",
            "사유",
            "비 고",
            "비\t고",
        ):
            for content in (live.CalendarValue("2000-10-02", "36801"), "직원 급여"):
                fields = {
                    "A1": "채널",
                    "A3": "외부몰",
                    "C1": "7월",
                    "C2": "예산",
                    "B1": title,
                    "B2": "항목",
                    "B3": content,
                }

                def reader(areas, *, labels):
                    return {p: fields.get(p[1]) for a in areas for p in a.keys()}

                key = "보고", "C3"
                headings, issues = live._labels_for([key], reader, {})
                self.assertEqual({h.text for h in headings[key]}, {"외부몰", "7월", "예산"})
                self.assertFalse(issues)

    def test_new_table_bounds_do_not_depend_on_a_publishable_name(self):
        data = {
            "A1": "1. 외부몰",
            "A2": "구분",
            "C2": "7월",
            "C3": "예산",
            "A28": "■ 제품A",
            "A29": "구분",
            "C29": "8월",
            "C30": "실적",
            "C38": "9월",
            "C39": "목표",
            "A50": "매출",
        }
        for column in ("제품명", "구분", "채널", "품목"):
            for title in ("■ 제품B", None, "※ 참고", "■ 김예시 연봉", "■ 김예시 급여"):
                fields = {**data, "A37": title, "A38": column}
                got = {h.text for h in infer_labels(50, 3, lambda r, c: fields.get(address(r, c)))}
                expected = {"9월", "목표", "매출"}
                if title == "■ 제품B":
                    expected.add(title)
                elif title in ("■ 김예시 연봉", "■ 김예시 급여"):
                    # Treat the entire compensation column as protected.
                    expected.remove("매출")
                self.assertEqual(got, expected)

    def test_stacked_sections_do_not_inherit_another_scale(self):
        fields = {
            "A1": "단위: 원",
            "A2": "■ 제품A",
            "A3": "구분",
            "B3": "7월",
            "A4": "매출",
            "B4": False,
            "A9": "■ 제품B",
            "A10": "구분",
            "B10": "7월",
            "A11": "매출",
        }

        def captions(r):
            return infer_labels(r, 2, lambda y, x: fields.get(address(y, x)))

        self.assertIn(Label("단위", "A1", "단위: 원"), captions(4))
        for marker in (None, "단위: 원 내부문서", "단위: 천원", "[단위:억]", "Unit: USD"):
            fields["A8"] = marker
            got = captions(11)
            self.assertEqual({h.text for h in got if h.role != "단위"}, {"■ 제품B", "7월", "매출"})
            expected = (
                [Label("단위", "A8", marker)] if marker in ("단위: 천원", "[단위:억]", "Unit: USD") else []
            )
            self.assertEqual([h for h in got if h.role == "단위"], expected)

    def test_horizontal_sections_respect_the_nearest_header_and_unit(self):
        fields = {
            "A1": "단위: 억원",
            "D1": "단위: 천원",
            "A37": "■ 상품A",
            "A38": "구분",
            "B38": "7월",
            "A50": "물류비",
            "D37": "■ 상품B",
            "D38": "구분",
            "E38": "9월",
            "D50": "매출",
        }
        captions = infer_labels(50, 5, lambda r, c: fields.get(address(r, c)))
        self.assertEqual({h.text for h in captions}, {"단위: 천원", "■ 상품B", "9월", "매출"})
        for r, expected in ((69, True), (70, False)):
            labels = infer_labels(r, 5, lambda r, c: fields.get(address(r, c)))
            self.assertEqual("■ 상품B" in {h.text for h in labels}, expected)
        fields.update(
            {"D73": "■ 김예시 연봉", "D74": "제품명", "E74": "10월", "E75": "실적", "D86": "직원 급여"}
        )
        labels = infer_labels(86, 5, lambda r, c: fields.get(address(r, c)))
        self.assertEqual({h.text for h in labels}, {"10월", "실적"})
        fields["E39"] = "%"
        labels = infer_labels(50, 5, lambda r, c: fields.get(address(r, c)))
        self.assertEqual([h.text for h in labels if h.role == "단위"], ["%"])

    def test_excel_number_format_sections_and_literal_percent_signs(self):
        for fmt, value, expected in [
            ("0.00%", "0.25", True),
            ("0%;[Red]-0%", "-0.2", True),
            (r"0\%", "25", False),
            ('0"%"', "25", False),
            ('0";%"', "25", False),
            ("0_%;0*%", "-25", False),
            ("0.0%;[Red]0.0;0", "-0.5", False),
            ("0.0%;[Red]0.0;0", "0.5", True),
            ("0.0%;[Red]0.0;0", "0", False),
            ('0%;-0%;"-";@', "0", None),
            ("[>1]0;0%", "0.5", None),
            (None, "25", None),
        ]:
            with self.subTest(fmt=fmt, value=value):
                self.assertIs(percent_format(fmt, value), expected)

    def test_table_currency_does_not_override_local_units_or_quantity_labels(self):
        cells = {"A1": "단위: 천원", "A2": "구분", "B2": "항목", "C2": "7월", "C3": "예산"}
        for title, unit, expected in [
            ("매출액", None, ["단위: 천원"]),
            ("판매단가", None, ["단위: 천원"]),
            ("영업이익률", "%", ["%"]),
            ("매출비중 (%)", None, []),
            ("영업이익률", None, []),
            ("증감률", None, []),
            ("달성률", None, []),
            ("판매수량", "개", ["개"]),
            ("수량", None, []),
            ("거래건수", None, []),
            ("단가 (원)", None, []),
            ("판매단가", "원", ["원"]),
        ]:
            with self.subTest(title=title, unit=unit):
                cells.update(A4=title, B4=unit)
                headings = infer_labels(4, 3, lambda r, c: cells.get(address(r, c)))
                self.assertEqual([h.text for h in headings if h.role == "단위"], expected)
                self.assertIn(title, [h.text for h in headings])

    def test_only_numbers_in_flow_are_checked_for_display_units(self):
        s, data = fact()
        calls = []

        def read_formats(areas):
            keys = [k for a in areas for k in a.keys()]
            calls.extend(keys)
            return {k: ("0%" if k[0] == "결과" else "General") for k in keys}

        traced = live.enrich(s, read_from(data), read_formats=read_formats)
        self.assertCountEqual(calls, [step.key for step in traced.flow.steps])
        self.assertTrue(traced.flow.steps[0].percent)
        self.assertNotIn("단위: 원", [h.text for h in traced.flow.steps[0].labels])
        self.assertTrue(all(not n.percent for n in traced.flow.steps[1:]))
        original = ET.fromstring(formula_selection_to_ai_xml(traced)).find("계산흐름/셀")
        self.assertEqual((original.get("표시단위"), original.get("값")), ("%", "3000"))
        missing = live.enrich(s, read_from(data), read_formats=lambda areas: {})
        self.assertIn("number_format_unavailable", missing.flow.issues)
        self.assertNotIn("단위: 원", [h.text for h in missing.flow.steps[0].labels])
        self.assertEqual(s.cells, missing.cells)

    def test_units_embedded_in_axis_labels_override_sheet_and_column_currency(self):
        grid = {"A1": "단위: 천원", "A2": "구분", "B2": "7월", "C2": "8월", "C3": "단위: 천원"}
        for title in [
            "반품률(%)",
            "주문 수(건)",
            "반품 수(건)",
            "할인율",
            "판매수량",
            "증감률",
            "반품률（％）",
            "고객수",
            "회원 수",
            "거래 건수",
            "유료 가입자 수",
            "매장수",
            "Customer Count",
        ]:
            with self.subTest(title=title):
                grid["A4"] = title
                for c in (2, 3):
                    h = infer_labels(4, c, lambda r, x: grid.get(address(r, x)))
                    self.assertIn(title, [item.text for item in h])
                    self.assertFalse([item for item in h if item.role == "단위"])
        grid.update(A4="매출액", B4="원")
        headings = infer_labels(4, 3, lambda r, c: grid.get(address(r, c)))
        self.assertEqual([h for h in headings if h.role == "단위"], [Label("단위", "B4", "원")])

    def test_incomplete_header_window_blocks_its_captions_but_not_other_sheets(self):
        fields = {
            "A1": "채널",
            "A40": "외부몰",
            "B1": "메모",
            "B40": "매출 조정 대상 예시",
            "C1": "7월",
            "C2": "예산",
        }

        def reader(areas, *, labels):
            return {p: fields.get(p[1]) for a in areas if a.sheet == "정상" or a.top > 16 for p in a.keys()}

        keys = [("일부", "C40"), ("정상", "C40")]
        headings, issues = live._labels_for(keys, reader, {})
        self.assertEqual(issues, ("label_read_failed",))
        self.assertFalse(headings[keys[0]])
        self.assertEqual({h.text for h in headings[keys[1]]}, {"외부몰", "7월", "예산"})

    def test_selection_values_formulas_and_caption_overlap_are_consistent(self):
        for second in (live.Reading("23", "number"), live.Reading("5", "number", "=2+3")):
            sel = selection(
                ExcelSelectionCell("$A$1", "5", value_kind="number"),
                ExcelSelectionCell(
                    "$A$2",
                    "5",
                    "=B1",
                    references=(ref("결과", "$B$1", ("$B$1", "5", "number")),),
                    value_kind="number",
                ),
            )
            data = {("결과", "B1"): live.Reading("5", "number", "=A1"), ("결과", "A1"): second}
            with self.assertRaises(live.ChangedDuringRead):
                live.enrich(sel, read_from(data))
        sel = selection(
            ExcelSelectionCell("$A$1", "7월", value_kind="text"),
            ExcelSelectionCell("$A$2", "5", "=2+3", value_kind="number"),
        )
        with self.assertRaises(live.ChangedDuringRead):
            live.enrich(sel, read_from({("결과", "A1"): "8월"}))


class FlowSkillTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.book = self.root / "test.xlsx"

    def run_cli(self, *args, fail=None):
        status = subprocess.run(
            [sys.executable, "-B", str(CLI), *map(str, args)],
            cwd=self.root,
            encoding="utf-8",
            capture_output=True,
            timeout=20,
        )
        self.assertEqual(status.returncode, 2 if fail else 0, status.stderr)
        if fail:
            self.assertEqual(status.stdout, "")
            self.assertIn(fail, json.loads(status.stderr)["error"])
        return status.stdout

    def write(self, data, cache=None, hidden=(), names=None):
        w = Workbook()
        w.remove(w.active)
        for sheet, values in data.items():
            ws = w.create_sheet(sheet)
            if sheet in hidden:
                ws.sheet_state = "hidden"
            for pos, val in values.items():
                ws[pos] = val
        for name, target in (names or {}).items():
            w.defined_names.add(DefinedName(name, attr_text=target))
        save_caches(w, self.book, cache or {})

    def xml(self, cell, *extra):
        return ET.fromstring(self.run_cli(self.book, "--cell", cell, "--xml", *extra))

    def test_selection_uses_only_row_major_formula_roots_and_keeps_shared_inputs(self):
        self.write(
            {"보고": {
                "A1": "단위: 천원", "B1": "7월", "C1": "8월", "D1": "9월",
                "A2": "매출액", "B2": 10, "C2": "=B2+'원 자료'!B2", "D2": "='원 자료'!B2*2",
                "A3": "비용", "B3": "=C2-B2", "D3": 987654321, "E3": "=D3",
            }, "원 자료": {"B2": 20}},
            {("보고", "C2"): 30, ("보고", "D2"): 40, ("보고", "B3"): 20},
            hidden=["원 자료"],
        )
        original = self.book.read_bytes()
        options = ("--selection", "보고!B2:D3", "--xml")
        actual = self.run_cli(self.book, *options)
        expected = self.run_cli(
            self.book, "--cell", "보고!C2", "--cell", "보고!D2", "--cell", "보고!B3",
            "--xml", "--depth", "5", "--limit", "200",
        )
        self.assertEqual(actual, expected)
        root = ET.fromstring(actual)
        cells = {c.get("id"): c for c in root.findall("셀")}
        self.assertEqual([cells[k].get("주소") for k in root.get("기준").split()], ["C2", "D2", "B3"])
        self.assertCountEqual(
            [(c.get("시트"), c.get("주소")) for c in cells.values()],
            [("보고", "C2"), ("보고", "D2"), ("보고", "B3"), ("보고", "B2"), ("원 자료", "B2")],
        )
        shared = root.find('셀[@시트="원 자료"]')
        self.assertEqual(shared.get("숨긴시트"), "예")
        for addr in ("C2", "D2"):
            self.assertIn(shared.get("id"), root.find(f'셀[@주소="{addr}"]').get("입력").split())
        self.assertIn("단위: 천원", {h.get("값") for h in root.findall('제목[@종류="단위"]')})
        self.assertNotIn("987654321", actual)
        out = self.root / "selection.xml"
        self.run_cli(self.book, *options, "--output", out)
        self.run_cli(self.book, *options, "--output", out, fail="output_already_exists")
        self.assertEqual(out.read_text(encoding="utf-8"), actual)
        self.run_cli(out, *options, fail="selection_requires_workbook")
        self.assertEqual(self.book.read_bytes(), original)

    def test_multiple_selections_are_independent_reusable_snapshots_of_one_read(self):
        self.write(
            {"보고": {"A1": "단위: 천원", "B1": "7월", "A2": "매출액",
                      "B2": "='원 자료'!B2", "C2": "=B2*2", "E2": 987654321},
             "원 자료": {"A1": "단위: 원", "B1": "8월", "A2": "비용",
                       "B2": "=B3+1", "B3": 5}},
            {("보고", "B2"): 6, ("보고", "C2"): 12, ("원 자료", "B2"): 6},
            hidden=["원 자료"],
        )
        selections = ["보고!C2", "'원 자료'!B2", "보고!B2:C2", "보고!C2"]
        out = self.root / "결과"
        args = [arg for addr in selections for arg in ("--selection", addr)]
        # Keep skill imports isolated from similarly named test and stdlib modules.
        check = """
import runpy, sys
from pathlib import Path
from unittest.mock import patch
sys.path.insert(0, str(Path(sys.argv[1]).parent))
import flow_reader
main = runpy.run_path(sys.argv[1])["main"]
with patch.object(flow_reader, "_checked_bytes", wraps=flow_reader._checked_bytes) as read, \\
     patch.object(flow_reader, "load_workbook", wraps=flow_reader.load_workbook) as load, \\
     patch.object(flow_reader._Parser, "records", autospec=True, side_effect=flow_reader._Parser.records) as sheets:
    assert main(sys.argv[2:]) == 0
    assert (read.call_count, load.call_count, sheets.call_count) == (1, 1, 2)
"""
        status = subprocess.run([sys.executable, "-B", "-c", check, CLI, self.book, *args,
                                 "--xml", "--output-dir", out], cwd=self.root,
                                text=True, capture_output=True, timeout=20)
        self.assertEqual(status.returncode, 0, status.stderr)
        self.assertEqual(status.stdout, "")
        self.assertEqual(sorted(p.name for p in out.iterdir()), ["01.xml", "02.xml", "03.xml", "04.xml"])
        for i, addr in enumerate(selections, 1):
            path = out / f"{i:02}.xml"
            xml = path.read_text(encoding="utf-8")
            self.assertEqual(xml, self.run_cli(self.book, "--selection", addr, "--xml"))
            self.assertEqual(ET.fromstring(xml).get("값기준"), "저장된셀값")
            self.assertNotIn("987654321", xml)
            imported = ET.fromstring(self.run_cli(path, "--xml"))
            self.assertEqual(imported.get("값기준"), "수식XML")
            self.assertEqual(imported.get("기준"), ET.fromstring(xml).get("기준"))

    def test_multiple_selections_validate_every_range_before_creating_files(self):
        self.write({"S": {"A1": "=B1", "B1": 2}}, {("S", "A1"): 2})
        out = self.root / "batch"
        args = (self.book, "--xml", "--selection", "S!A1", "--output-dir", out)
        self.run_cli(*args, "--selection", "S!B1", fail="no_formulas_in_selection")
        self.assertFalse(out.exists())
        self.run_cli(*args, "--selection", "S!A1:Z9999", fail="range_limit")
        self.assertFalse(out.exists())
        out.mkdir()
        (out / "01.xml").write_bytes(b"existing")
        self.run_cli(*args, "--selection", "S!A1", fail="output_already_exists")
        self.assertEqual((out / "01.xml").read_bytes(), b"existing")
        self.assertFalse((out / "02.xml").exists())

    def test_multiple_selections_require_explicit_bounded_output(self):
        for args in [
            ["--selection", "S!A1"] * 2,
            ["--selection", "S!A1"] * 17 + ["--output-dir", "batch"],
            ["--cell", "S!A1", "--output-dir", "batch"],
            ["--selection", "S!A1", "--output-dir", "batch", "--output", "other.xml"],
        ]:
            status = subprocess.run([sys.executable, "-B", CLI, self.book, "--xml", *args],
                                    cwd=self.root, capture_output=True, timeout=20)
            self.assertEqual(status.returncode, 2)
            self.assertIn(b"usage:", status.stderr)
            self.assertFalse(status.stdout)
            self.assertFalse((self.root / "batch").exists())

    def test_selection_defaults_match_explicit_depth_and_cell_limits(self):
        self.write({"S": {**{f"A{i}": f"=A{i + 1}" for i in range(1, 7)}, "A7": 1,
                          "B1": "=SUM(B2:B201)", "B2": 2}})
        actual = self.run_cli(self.book, "--selection", "S!A1:B1", "--xml")
        expected = self.run_cli(self.book, "--cell", "S!A1", "--cell", "S!B1", "--xml",
                                "--depth", "5", "--limit", "200")
        self.assertEqual(actual, expected)
        self.assertIn("depth_limit", actual)
        self.assertIn("node_limit", actual)

    def test_selection_range_and_formula_caps_leave_explicit_cell_mode_unchanged(self):
        self.write({"S": {**{f"A{i}": "=1" for i in range(1, 102)}, "B1": 0, "B2": "텍스트"}})
        for area, code in (("B1:B10001", "range_limit"), ("A1:A101", "target_limit"),
                           ("B1:B3", "no_formulas_in_selection")):
            with self.subTest(area=area):
                self.run_cli(self.book, "--selection", f"S!{area}", "--xml", fail=code)
        accepted = ET.fromstring(self.run_cli(self.book, "--selection", "S!A1:CV100", "--xml"))
        self.assertEqual(len(accepted.get("기준").split()), 100)
        explicit = self.xml("S!B1:B2")
        self.assertEqual([c.get("값") for c in explicit.findall("셀")], ["0", "텍스트"])
        self.assertEqual(len(explicit.get("기준").split()), 2)

    def test_selection_does_not_silently_skip_an_unreadable_formula(self):
        self.write({"S": {"A1": "=1", "A2": "=2"}})
        with ZipFile(self.book) as original:
            parts = {entry: original.read(entry) for entry in original.infolist()}
        with ZipFile(self.book, "w") as modified:
            for entry, data in parts.items():
                if entry.filename == "xl/worksheets/sheet1.xml":
                    root = ET.fromstring(data)
                    root.find('.//{*}c[@r="A2"]/{*}f').text = None
                    data = ET.tostring(root, encoding="utf-8")
                modified.writestr(entry, data)
        path = self.root / "incomplete.xml"
        self.run_cli(self.book, "--selection", "S!A1:A2", "--xml", "--output", path,
                     fail="unresolved_selection_formula")
        self.assertFalse(path.exists())

    def test_selection_follows_static_ranges_without_projecting_matching_rows(self):
        data = {f"A{i}": "몰" if i == 2 else "기타" for i in range(1, 41)}
        data.update({f"B{i}": i * 100 for i in range(1, 41)})
        data["C1"] = '=SUMIF(A1:A40,"몰",B1:B40)'
        data["C2"] = "=SUM(D:D)+Rate+B2"
        data["D1"] = 90
        self.write({"S": data}, {("S", "C1"): 200, ("S", "C2"): 380}, names={"Rate": "'S'!$D$1"})
        saved = self.root / "selection.xml"
        self.run_cli(self.book, "--selection", "S!C1:C2", "--xml", "--output", saved)
        for root in (ET.parse(saved).getroot(), ET.fromstring(self.run_cli(saved, "--xml"))):
            ids = {c.get("id"): c.get("주소") for c in root.findall("셀")}
            owner = root.find('셀[@주소="C1"]')
            self.assertEqual(len(owner.get("입력").split()), 80)
            self.assertIsNone(owner.get("입력범위"))
            self.assertNotIn("D1", ids.values())
            other = root.find('셀[@주소="C2"]')
            self.assertEqual(ids[other.get("입력")], "B2")
            self.assertIn("unsupported_defined_name", other.get("누락"))
            self.assertIn("whole_row_or_column_reference", other.get("누락"))
        self.assertEqual(self.xml("S!C1").find("셀").get("입력범위"), "일치행만")

    def test_selection_does_not_include_a_partial_range_at_the_edge_limit(self):
        self.write({"S": {**{f"A{i}": "=SUM(B1:B100)" for i in range(1, 22)}, "B1": 1}})
        root = ET.fromstring(self.run_cli(self.book, "--selection", "S!A1:A21", "--xml"))
        self.assertEqual(len(root.find('셀[@주소="A20"]').get("입력").split()), 100)
        last = root.find('셀[@주소="A21"]')
        self.assertIsNone(last.get("입력"))
        self.assertIn("edge_limit", last.get("누락"))

    def test_xlsb_batches_keep_sheet_boundaries_sparse_cells_and_signed_percent_formats(self):
        runtime = CLI.parents[1] / ".runtime" / "sheetjs-0.20.3.cjs"
        if not runtime.is_file() or not shutil.which("node"):
            self.skipTest("optional XLSB reader not installed")
        self.assertEqual(sha256(runtime.read_bytes()).hexdigest(),
                         "cc015130aa8521e7f088f88898eba949ccdcbfb38df0bd129b44b7273c3a6f41")
        # The same addresses in two sheets straddle the 1,024-record boundary.
        create = r"""
const x = require(process.argv[1]), b = x.utils.book_new();
for (const name of ['하나','둘']) {
    const ws = x.utils.aoa_to_sheet(Array.from({length:1025}, (_,i) => [i+1]));
    ws.A1024.z = ws.A1025.z = '0%;0;0%';
    ws.A1024.v = -1;
    ws.A1025.v = name === '하나' ? 0.125 : 0.25;
    ws.F1027 = {t:'s', v:'문자\n열'};
    ws['!ref'] = 'A1:F1027';
    x.utils.book_append_sheet(b, ws, name);
}
process.stdout.write(x.write(b, {type:'buffer', bookType:'xlsb'}));
"""
        path = self.root / "data.xlsb"
        path.write_bytes(subprocess.check_output(["node", "-e", create, str(runtime)], timeout=20))
        result = self.run_cli(path, "--xml", "--cell", "둘!A1024:A1025",
                              "--cell", "하나!A1025", "--cell", "하나!F1027")
        self.assertEqual(
            [(c.get("시트"), c.get("주소"), c.get("값"), c.get("표시단위"))
             for c in ET.fromstring(result).findall("셀")],
            [("둘", "A1024", "-1", None), ("둘", "A1025", "0.25", "%"),
             ("하나", "A1025", "0.125", "%"), ("하나", "F1027", "문자\n열", None)],
        )

    def test_report_with_unit_over_two_products_is_searchable_after_xml_import(self):
        self.write(
            {"실적": {
                "A1": "단위: 백만원", "B1": "7월", "C1": "8월", "D1": "9월", "E1": "3Q",
                "A2": "매출액", "B2": 60, "C2": 30, "D2": 50, "E2": "=SUM(B2:D2)",
                "A3": "봄라임농장", "B3": 10, "C3": 20, "D3": 15, "E3": "=SUM(B3:D3)",
                "A4": "여름라임농장", "B4": 50, "C4": 10, "D4": 35, "E4": "=SUM(B4:D4)",
            }},
            {("실적", "E2"): 140, ("실적", "E3"): 45, ("실적", "E4"): 95},
        )
        xml = self.root / "products.xml"
        xml.write_text(self.run_cli(self.book, "--cell", "실적!E3:E4", "--xml"), encoding="utf-8")
        for source in (self.book, xml):
            for i, title in enumerate(("봄라임농장", "여름라임농장"), 3):
                for period, col in (("7월", "B"), ("3Q", "E")):
                    found = json.loads(self.run_cli(source, "--find", f"{title} {period}", "--sheet", "실적"))
                    self.assertEqual([m["cell"] for m in found["matches"]], [f"실적!{col}{i}"])
                    self.assertEqual(found["matches"][0]["headings"]["A" + str(i)], title)

    def test_repeated_channel_sales_search_respects_metric_and_selected_month(self):
        values = {}
        for offset, name in ((0, "자사몰"), (36, "외부몰"), (51, "홈쇼핑")):
            values.update({
                f"A{1+offset}": f"채널별 매출 - {name}",
                f"A{3+offset}": "[단위:억]", f"B{3+offset}": "7월", f"C{3+offset}": "8월",
                f"A{4+offset}": "매출", f"B{4+offset}": 30, f"C{4+offset}": 35,
                f"A{5+offset}": "비용", f"B{5+offset}": 10, f"C{5+offset}": 12,
            })
        self.write({"채널월별": values})
        xml = self.root / "channels.xml"
        xml.write_text(self.run_cli(self.book, "--cell", "채널월별!B40:C41", "--xml"), encoding="utf-8")
        for source in (self.book, xml):
            for query, expected in [
                ("외부몰 7월 매출", ["채널월별!B40"]),
                ("외부몰 7월 비용", ["채널월별!B41"]),
                ("외부몰 7월 예산", []),
            ]:
                found = json.loads(self.run_cli(source, "--find", query, "--sheet", "채널월별"))
                self.assertEqual([m["cell"] for m in found["matches"]], expected)

    def test_margin_lookup_requires_matching_period_profit_sales_and_arithmetic(self):
        w = Workbook()
        s = w.active
        s.title = "채널별"
        for coord, value in {
            "B56": "채널별 매출 - 외부몰", "B58": "단위: 천원", "C58": "2026년 1월",
            "U58": "2026년 7월", "W58": "2026년 8월", "B59": "매출", "C59": 23,
            "U59": 4000, "W59": 4000, "B60": "비용", "U60": 4000,
            "B62": "매출이익", "C62": 5, "U62": 1000, "W62": 1000,
            "B63": "영업이익", "U63": 800, "V63": "=+U63/$U$59",
            "V62": "=U62/U$59", "X62": "=W62/W$59",
        }.items():
            s[coord] = value
        for coord in ("V62", "V63", "X62"):
            s[coord].number_format = "0.0%"
        caches = {("채널별", "V62"): 0.25, ("채널별", "V63"): 0.2, ("채널별", "X62"): 0.25}
        save_caches(w, self.book, caches)
        xml = self.root / "margin.xml"
        xml.write_text(self.run_cli(self.book, "--cell", "채널별!V62:V63", "--xml"), encoding="utf-8")

        def lookup(source, metric="매출이익률"):
            found = self.run_cli(source, "--find", "외부몰 7월 " + metric, "--sheet", "채널별")
            return json.loads(found)["matches"]

        for source in (self.book, xml):
            for metric, row in (("매출이익률", 62), ("영업이익률", 63)):
                result = lookup(source, metric)
                self.assertEqual([hit["cell"] for hit in result], [f"채널별!V{row}"])
                self.assertEqual(result[0]["display_unit"], "%")
                self.assertEqual(result[0]["ratio_basis"], {"numerator": f"U{row}", "denominator": "U59"})
                self.assertEqual(result[0]["headings"]["B" + str(row)], metric[:-1])
                self.assertNotIn("4000", json.dumps(result))
                self.assertNotIn("0.25", json.dumps(result))
            self.assertEqual(lookup(source, "매출이익률 예산"), [])
            self.assertEqual(lookup(source, "순이익률"), [])

        # These formulas give the same fraction, but do not establish this margin.
        for formula in ("=U62/U60", "=U62/W59", "=W62/W59", "=U62/U59+0", "=0.25"):
            with self.subTest(formula=formula):
                s["V62"] = formula
                save_caches(w, self.book, caches)
                self.assertEqual(lookup(self.book), [])
        s["V62"] = "=U62/U$59"
        save_caches(w, self.book, {**caches, ("채널별", "V62"): 0.26})
        self.assertEqual(lookup(self.book), [])
        s["V62"].number_format = "General"
        save_caches(w, self.book, caches)
        self.assertEqual(lookup(self.book), [])

    def test_margin_sheet_name_and_quantity_are_not_profit_evidence(self):
        w = Workbook()
        s = w.active
        s.title = "매출이익률"
        for coord, value in {
            "B2": "채널별 매출 - 외부몰", "B4": "단위: 원", "C4": "7월",
            "B5": "매출액", "C5": 100, "B6": "매출이익", "C6": 25, "D6": "=C6/C5",
            "B7": "비용", "C7": 100, "D7": "=C7/C5", "B8": "매출이익률", "C8": 0.25,
        }.items():
            s[coord] = value
        s["D6"].number_format = s["D7"].number_format = s["C8"].number_format = "0%"
        for scale, cells in (("원", ["D6", "C8"]), ("개", ["C8"])):
            s["B4"] = "단위: " + scale
            save_caches(w, self.book, {(s.title, "D6"): 0.25, (s.title, "D7"): 1})
            result = self.run_cli(self.book, "--find", "외부몰 7월 매출이익률", "--sheet", s.title)
            found = json.loads(result)["matches"]
            self.assertEqual([m["cell"] for m in found], [s.title + "!" + c for c in cells])
            self.assertNotIn("ratio_basis", found[-1])  # The margin is a literal heading here.

    def test_margin_search_does_not_reconnect_omitted_xml_inputs(self):
        w = Workbook()
        s = w.active
        s.title = "보고"
        for coord, value in {
            "A1": "단위: 원", "B1": "7월", "A2": "매출액", "B2": 8, "A3": "매출이익",
            "B3": 2, "C3": "=B3/B2",
        }.items():
            s[coord] = value
        s["C3"].number_format = "0%"
        save_caches(w, self.book, {("보고", "C3"): 0.25})
        graph = self.xml("보고!B2:C3")
        xml = self.root / "omitted.xml"
        xml.write_text(ET.tostring(graph, encoding="unicode"), encoding="utf-8")

        def lookup():
            return json.loads(self.run_cli(xml, "--find", "7월 매출이익률", "--sheet", "보고"))["matches"]

        self.assertEqual([hit["cell"] for hit in lookup()], ["보고!C3"])
        graph.find('셀[@주소="C3"]').attrib.pop("입력")
        xml.write_text(ET.tostring(graph, encoding="unicode"), encoding="utf-8")
        self.assertEqual(lookup(), [])

    def test_margin_is_not_a_change_in_margin_or_an_unsupported_quantity(self):
        w = Workbook()
        s = w.active
        s.title = "손익"
        for coord, value in {
            "A1": "단위: 박스", "B1": "7월", "A2": "매출액", "B2": 8, "A3": "매출이익",
            "B3": 2, "C3": "=B3/B2", "A4": "매출이익률 증감", "B4": 0.1,
            "A5": "매출이익률 차이", "B5": 0.2, "A6": "매출이익률 (%)", "B6": 0.25,
        }.items():
            s[coord] = value
        for coord in ("C3", "B4", "B5", "B6"):
            s[coord].number_format = "0%"
        for scale in ("단위: 박스", None):
            s["A1"] = scale
            save_caches(w, self.book, {("손익", "C3"): 0.25})
            xml = self.root / "changes.xml"
            xml.write_text(self.run_cli(self.book, "--cell", "손익!B2:C6", "--xml"), encoding="utf-8")
            for source in (self.book, xml):
                hits = self.run_cli(source, "--find", "7월 매출이익률", "--sheet", s.title)
                self.assertEqual([m["cell"] for m in json.loads(hits)["matches"]], ["손익!B6"])
                change = self.run_cli(source, "--find", "7월 매출이익률 증감", "--sheet", s.title)
                self.assertEqual([m["cell"] for m in json.loads(change)["matches"]], ["손익!B4"])

    def test_percent_formats_survive_xml_and_search_without_scaling(self):
        w = Workbook()
        s = w.active
        s.title = "전사"
        s["B4"] = "[단위:억]"
        s["U4"] = "22.7월"
        s["B5"] = "매출액"
        s["U5"] = 20
        s["B9"] = "매출이익"
        s["U9"] = 5
        s["V9"] = "=U9/U$5"
        s["V9"].number_format = "0.0%"
        s["V10"] = "=U9/U$5"
        s["V10"].number_format = "0%"
        save_caches(w, self.book, {("전사", "V9"): 0.25, ("전사", "V10"): 0.25})
        graph = self.xml("전사!V9:V10")
        labels = {h.get("id"): h.get("값") for h in graph.findall("제목")}
        for node in graph.findall("셀"):
            units = [labels[ref] for ref in node.get("제목", "").split()]
            if node.get("주소").startswith("V"):
                self.assertEqual((node.get("표시단위"), node.get("값")), ("%", "0.25"))
                self.assertNotIn("[단위:억]", units)
            else:
                self.assertIsNone(node.get("표시단위"))
                self.assertIn("[단위:억]", units)
        dest = self.root / "ratio.xml"
        ET.ElementTree(graph).write(dest, encoding="utf-8")
        for p in [self.book, dest]:
            m = json.loads(self.run_cli(p, "--find", "7월 매출이익 %", "--sheet", "전사"))["matches"]
            self.assertEqual([(e["cell"], e.get("display_unit")) for e in m], [("전사!V9", "%")])
        second = ET.fromstring(self.run_cli(dest, "--xml"))
        self.assertEqual([e.attrib for e in graph.findall("셀")], [e.attrib for e in second.findall("셀")])
        graph.find("셀").set("표시단위", "천원")
        ET.ElementTree(graph).write(dest, encoding="utf-8")
        self.run_cli(dest, "--xml", fail="invalid_display_unit")

    def test_search_separates_literal_percent_and_counts_from_money(self):
        self.write(
            {
                "실적": {
                    "A1": "단위: 천원",
                    "A2": "구분",
                    "B2": "7월",
                    "A3": "반품률(%)",
                    "B3": 25,
                    "A4": "주문 수(건)",
                    "B4": 20,
                    "A5": "할인율",
                    "B5": 10,
                    "A6": "매출액",
                    "B6": 200,
                }
            }
        )
        found = json.loads(self.run_cli(self.book, "--find", "7월 천원", "--sheet", "실적"))
        self.assertEqual([m["cell"] for m in found["matches"]], ["실적!B6"])
        g = self.xml("실적!B3")
        self.assertEqual(g.find("셀").get("값"), "25")
        self.assertIsNone(g.find("셀").get("표시단위"))
        self.assertIn("반품률(%)", [h.get("값") for h in g.findall("제목")])

    def test_workbook_roundtrip_is_reproducible_including_saved_values_and_edges(self):
        self.write(
            {
                "광고": {"C1": "7월", "C2": "예산", "A3": "외부몰", "C3": "='B & B'!D3+Cost"},
                "B & B": {"D1": "6월", "D2": "실적", "D3": "=B3*C3", "B3": 15, "C3": 20},
                "가정": {"A1": 4},
            },
            {("광고", "C3"): 304, ("B & B", "D3"): 300},
            hidden=["가정"],
            names={"Cost": "'가정'!$A$1"},
        )
        before = sha256(self.book.read_bytes()).digest()
        listing = json.loads(self.run_cli(self.book, "--sheets"))
        self.assertEqual(listing, {"sheets": ["광고", "B & B"], "hidden_count": 1})
        xml = self.root / "flow.xml"
        self.assertEqual(self.run_cli(self.book, "--cell", "광고!C3", "--xml", "--output", xml), "")
        data = xml.read_bytes()
        self.run_cli(self.book, "--cell", "광고!C3", "--xml", "--output", xml, fail="output_already_exists")
        self.assertEqual(xml.read_bytes(), data)
        self.assertEqual(sha256(self.book.read_bytes()).digest(), before)
        root = ET.fromstring(data)
        self.assertEqual(root.get("셀수"), "5")
        self.assertTrue(root.get("재계산요청"))
        self.assertEqual(root.find("이름참조").get("이름"), "Cost")
        self.assertIsNotNone(root.find("참조월차이"))
        self.assertEqual(root.find('셀[@숨긴시트="예"]').get("시트"), "가정")
        self.assertEqual(root.find("셀").get("수식"), "='B & B'!D3+Cost")
        expected, actual = (json.loads(self.run_cli(path, "--cell", "광고!C3")) for path in (self.book, xml))
        self.assertEqual(expected["nodes"], actual["nodes"])
        self.assertFalse(actual["issues"])
        second = ET.fromstring(self.run_cli(xml, "--xml"))
        self.assertEqual([v.attrib for v in root], [v.attrib for v in second])

    def test_find_handles_sections_spaced_captions_and_distinct_plan_labels(self):
        self.write(
            {
                "계획": {
                    "C87": "2. 외부몰",
                    "B88": "구    분",
                    "C89": "7월",
                    "C90": "예산",
                    "D90": "실적",
                    "E89": "8월",
                    "E90": "예산",
                    "B91": "매  출  액",
                    "C91": 123456,
                    "D91": 110000,
                    "E91": 444444,
                }
            }
        )

        def search(terms, area="A1:G99"):
            data = self.run_cli(self.book, "--find", terms, "--sheet", "계획", "--range", area)
            self.assertNotIn("123456", data)
            return [m["cell"] for m in json.loads(data)["matches"]]

        self.assertEqual(search("외부몰 7월 예산 매출액"), ["계획!C91"])
        self.assertEqual(search("외부몰 7월 실적"), ["계획!D91"])
        self.assertFalse(search("외부몰 7월 추정"))
        self.assertFalse(search("7월 예산", "D1:G99"))
        self.assertFalse(search("1월"))

    def test_repeated_profit_statements_resolve_the_local_product_and_month(self):
        grid = {
            "I5": "전 체",
            "K5": "연간",
            "AK5": "6월",
            "J21": "물류비",
            "AK21": "=AK51+AK81",
            "I34": "※ 상품A",
            "I35": "전 체",
            "K35": "연간",
            "AK35": "7월",
            "J51": "물류비",
            "I64": "※ 상품B",
            "I65": "전 체",
            "K65": "연간",
            "AK65": "8월",
            "J81": "물류비",
            "AK51": 100,
            "AK81": 200,
            "I48": "※ 참고문구",
        }
        self.write({"외부몰": grid}, {("외부몰", "AK21"): 300})
        graph = self.xml("외부몰!AK21")
        names = {h.get("id"): (h.get("주소"), h.get("값")) for h in graph.findall("제목")}

        def captions(addr):
            return {names[h] for h in graph.find(f"셀[@주소='{addr}']").get("제목").split()}

        self.assertEqual(captions("AK51"), {("I34", "※ 상품A"), ("AK35", "7월"), ("J51", "물류비")})
        self.assertEqual(captions("AK81"), {("I64", "※ 상품B"), ("AK65", "8월"), ("J81", "물류비")})
        self.assertEqual(graph.find("참조월차이").get("입력"), "c2 c3")
        for query, wanted in [("상품A 7월 물류비", ["외부몰!AK51"]), ("상품A 8월", []), ("상품B 6월", [])]:
            found = json.loads(self.run_cli(self.book, "--sheet", "외부몰", "--find", query))
            self.assertEqual([r["cell"] for r in found["matches"]], wanted)
        for changed in (
            {"I34": "※ 전송금지"},
            {"I34": "※ 팀장 연락처"},
            {"I35": None},
            {"I45": "전체", "K45": "연간", "AK45": "8월"},
        ):
            records = {**grid, **changed}
            self.assertFalse(
                any(
                    h.text.startswith("※")
                    for h in infer_labels(51, 37, lambda r, c: records.get(address(r, c)))
                )
            )

    def test_overlapping_cycles_do_not_certify_the_later_branch(self):
        self.write({"S": {"A2": "=B2+C2", "B2": "=A2", "C2": '=SUMIF(D2,"Paid",B2)',
                          "D2": "Paid", "E2": "=1+1"}},
                   {("S", pos): 0 for pos in ("A2", "B2", "C2")} | {("S", "E2"): 2})
        saved = self.root / "cycle.xml"
        saved.write_text(self.run_cli(self.book, "--cell", "S!A2", "--cell", "S!E2", "--xml"), encoding="utf-8")
        for source in (self.book, saved):
            args = (source, "--cell", "S!A2", "--cell", "S!E2")
            data = json.loads(self.run_cli(*args))
            by_cell = {n["cell"]: n for n in data["nodes"]}
            xml = ET.fromstring(self.run_cli(*args, "--xml"))
            by_addr = {c.get("주소"): c for c in xml.findall("셀")}
            for addr in ("A2", "B2", "C2"):
                node = by_cell["S!" + addr]
                self.assertIn("cycle", node["issues"])
                self.assertNotIn("match_evidence", node)
                self.assertNotIn("arithmetic_check", node)
                self.assertIsNone(by_addr[addr].get("검산"))
                self.assertIsNone(by_addr[addr].get("일치입력"))
            self.assertEqual(by_addr["E2"].get("검산"), "agrees")
            self.assertNotIn("cycle", by_cell["S!D2"]["issues"])

    def test_blank_missing_cache_zero_and_cycle_are_separate(self):
        self.write({"S": {"A1": "=A2+A3+A4", "A2": 0, "A4": "=A1"}})
        root = self.xml("S!A1")
        cells = {v.get("주소"): v for v in root.findall("셀")}
        self.assertEqual(cells["A1"].get("값종류"), "uncached")
        self.assertIsNone(cells["A1"].get("값"))
        self.assertEqual(cells["A2"].get("값"), "0")
        self.assertEqual(cells["A3"].get("값종류"), "blank")
        self.assertEqual(root.get("순환"), "c1")
        self.assertEqual(root.get("추적상태"), "일부")
        self.assertIn("depth_limit", self.xml("S!A1", "--depth", 1).findall("셀")[-1].get("누락"))

    def test_only_explicit_edges_survive_import_and_untrusted_labels_are_escaped(self):
        self.write(
            {"S": {"A1": "=B1", "B1": "=C1", "C1": 17, "C2": "=C1"}},
            {("S", a): 17 for a in ("A1", "B1", "C2")},
        )
        root = self.xml("S!A1")
        target = self.root / "attack.xml"
        root.find("셀").set("입력", "c2 c3")
        ET.ElementTree(root).write(target, encoding="utf-8")
        self.run_cli(target, "--cell", "S!A1", fail="unexpected_flow_edge")
        root.find("셀").set("입력", "unknown")
        ET.ElementTree(root).write(target, encoding="utf-8")
        self.run_cli(target, "--cell", "S!A1", fail="invalid_flow_link")
        root.find("셀").set("입력", "")
        ET.ElementTree(root).write(target, encoding="utf-8")
        self.run_cli(target, "--cell", "S!A1", fail="orphan_flow_node")

    def test_spreadsheet_xml_import_does_not_need_any_original_workbook(self):
        s, grid = fact()
        for render in (formula_selection_to_ai_xml, formula_selection_to_xml):
            p = self.root / "paste.xml"
            p.write_text(render(live.enrich(s, read_from(grid))), encoding="utf-8")
            out = json.loads(self.run_cli(p, "--cell", "결과!D15"))
            self.assertFalse(out["issues"])
            self.assertEqual([c["value"] for c in out["nodes"]], ["3000", "3000", "1500", "2"])
            self.assertEqual(out["nodes"][1]["formula"], "=B20*C20")
            root = ET.fromstring(self.run_cli(p, "--xml"))
            self.assertEqual(root.get("셀수"), "4")
            self.assertIn("외부몰", [h.get("값") for h in root.findall("제목")])

    def test_sparse_whole_axis_does_not_expand_on_import(self):
        self.write({"S": {"B1": "=SUM(A:A)", "A1": 5, "A999999": 2}}, {("S", "B1"): 7})
        root = self.xml("S!B1")
        self.assertEqual(root.get("셀수"), "3")
        self.assertEqual(root.find("셀").get("입력범위"), "저장된셀만")
        self.assertIsNone(root.find("이름참조"))
        p = self.root / "sparse.xml"
        ET.ElementTree(root).write(p, encoding="utf-8")
        result = json.loads(self.run_cli(p, "--cell", "S!B1"))
        self.assertEqual(len(result["nodes"]), 3)
        self.assertNotIn("arithmetic_check", result["nodes"][0])

    def test_matching_rows_only_if_exact_aggregate_agrees_and_no_unrelated_records(self):
        rows = {"A1": "채널", "B1": "기간", "C1": "예산"}
        for r in range(2, 202):
            rows["A" + str(r)] = "외부몰" if r % 2 == 0 else "해외"
            rows["B" + str(r)] = "7월" if r in (40, 120) else "8월"
            rows["C" + str(r)] = r * 100
        f = "=SUMIFS(입력!C2:C201,입력!A2:A201,A2,입력!B2:B201,B2)"
        self.write(
            {"최종": {"C1": "예산", "A2": "외부몰", "B2": "7월", "C2": f, "D2": f}, "입력": rows},
            {("최종", "C2"): 16000, ("최종", "D2"): 17000},
        )
        root = self.xml("최종!C2")
        self.assertEqual(root.get("셀수"), "9")
        owner = root.find("셀")
        self.assertEqual(owner.get("수식"), f)
        self.assertEqual(owner.get("검산"), "agrees")
        self.assertEqual(owner.get("일치행수"), "2")
        self.assertEqual(owner.get("검색행수"), "200")
        self.assertEqual(owner.get("입력범위"), "일치행만")
        self.assertNotIn("8월", ET.tostring(root, encoding="unicode"))
        self.assertNotIn("해외", ET.tostring(root, encoding="unicode"))
        p = self.root / "projected.xml"
        ET.ElementTree(root).write(p, encoding="utf-8")
        result = json.loads(self.run_cli(p, "--cell", "최종!C2"))
        self.assertEqual(len(result["nodes"]), 9)
        self.assertIn("filtered_export_not_rechecked", result["issues"])
        self.assertNotIn("match_evidence", result["nodes"][0])
        again = ET.fromstring(self.run_cli(p, "--xml")).find("셀")
        for attr in ("검색행수", "일치행수", "일치입력"):
            self.assertEqual(owner.get(attr), again.get(attr))
        self.assertEqual(again.get("검산"), "prior_agreement_not_rechecked")
        without_evidence = ET.fromstring(ET.tostring(root, encoding="unicode"))
        for key in ("검색행수", "일치행수", "일치입력", "검산"):
            without_evidence.find("셀").attrib.pop(key)
        ET.ElementTree(without_evidence).write(p, encoding="utf-8")
        self.run_cli(p, "--xml", fail="invalid_filtered_evidence")
        limited = self.xml("최종!C2", "--limit", "2")
        self.assertEqual(limited.find("셀").get("입력범위"), "일부입력")
        self.assertIsNone(limited.find("셀").get("일치입력"))
        ET.ElementTree(limited).write(p, encoding="utf-8")
        self.assertEqual(ET.fromstring(self.run_cli(p, "--xml")).find("셀").get("입력범위"), "일부입력")
        key_id = root.find("셀[@주소='A40']").get("id")
        for attr, value in (
            ("일치행수", "99999"),
            ("일치행수", "19"),
            ("일치입력", key_id),
            ("일치입력", key_id + " " + owner.get("일치입력").split()[1]),
        ):
            original = owner.get(attr)
            owner.set(attr, value)
            ET.ElementTree(root).write(p, encoding="utf-8")
            self.run_cli(p, "--xml", fail="invalid_filtered_evidence")
            owner.set(attr, original)
        bad = self.xml("최종!D2")
        self.assertIsNone(bad.find("셀").get("입력범위"))
        self.assertEqual(bad.find("셀").get("검산"), "differs")
        self.assertEqual(bad.find("셀").get("검산값"), "16000")
        self.assertIsNone(bad.find("셀").get("일치입력"))

    def test_stale_aggregation_never_labels_contributors_and_preserves_prior_result(self):
        records = {f"A{i}": "외부몰" if i == 2 else "해외" for i in range(1, 41)}
        records.update({f"B{i}": i * 100 for i in range(1, 41)})
        for size, limit in ((3, 50), (40, 100), (40, 10)):
            f = f'=SUMIF(A1:A{size},"외부몰",B1:B{size})'
            self.write({"금액": {**records, "C1": f}}, {("금액", "C1"): 250})
            xml = self.xml("금액!C1", "--limit", str(limit))
            p = self.root / "stale.xml"
            ET.ElementTree(xml).write(p, encoding="utf-8")
            second = ET.fromstring(self.run_cli(p, "--xml"))
            for g in (xml, second):
                item = g.find("셀")
                self.assertEqual(item.get("검산값"), "200")
                self.assertIsNone(item.get("일치입력"))
                self.assertIsNone(item.get("일치행수"))
            self.assertEqual(xml.find("셀").get("검산"), "differs")
            expected = "differs" if limit > 2 * size else "prior_difference_not_rechecked"
            self.assertEqual(second.find("셀").get("검산"), expected)
        data = json.loads(self.run_cli(p, "--cell", "금액!C1"))
        self.assertEqual(data["differences"][0]["basis"], "prior_xml_not_rechecked")
        xml.find("셀").set("검산값", "250")
        ET.ElementTree(xml).write(p, encoding="utf-8")
        self.run_cli(p, "--xml", fail="invalid_prior_difference")

    def test_filtered_lookups_and_counts_survive_without_rechecking_absent_rows(self):
        data = {f"A{i}": "몰" if i in (9, 18) else "다른곳" for i in range(1, 41)}
        data.update({f"B{i}": i for i in range(1, 41)})
        data.update({f"C{i}": i * 100 for i in range(1, 41)})
        data.update(
            {
                "D1": '=VLOOKUP("몰",A1:C40,3,FALSE)',
                "D2": '=XLOOKUP("몰",A1:A40,C1:C40)',
                "D3": '=INDEX(C1:C40,MATCH("몰",A1:A40,0))',
                "D4": '=COUNTIF(A1:A40,"몰")',
                "D5": '=COUNTIFS(A1:A40,"몰",B1:B40,9)',
            }
        )
        self.write({"가격": data}, {("가격", f"D{i}"): v for i, v in enumerate((900, 900, 900, 2, 1), 1)})
        result = self.xml("가격!D1:D5")
        p = self.root / "projected.xml"
        ET.ElementTree(result).write(p, encoding="utf-8")
        graph = ET.fromstring(self.run_cli(p, "--xml"))
        for cell in graph.findall("셀")[:5]:
            self.assertEqual(cell.get("검산"), "prior_agreement_not_rechecked")
            self.assertEqual(cell.get("검색행수"), "40")
            self.assertTrue(cell.get("일치입력"))
        result.find("셀[@주소='C9']").set("값", "5")
        ET.ElementTree(result).write(p, encoding="utf-8")
        self.run_cli(p, "--xml", fail="invalid_filtered_evidence")

    def test_xlsb_local_sheet_qualifiers_match_excel_and_keep_literal_text(self):
        # The public XLSB cases use the optional binary reader. Exercise its
        # decoded tokens here without requiring Node or downloading a runtime.
        examples = [
            ("=2024!A1+TRUE!B1+R!C2+RC!D2", "='2024'!A1+'TRUE'!B1+'R'!C2+'RC'!D2"),
            ("=A1!$A$1+R2C3!A1", "='A1'!$A$1+'R2C3'!A1"),
            ("=SUM(XFD1!A1:$A$8)+XFE1!B2", "=SUM('XFD1'!A1:$A$8)+XFE1!B2"),
            ("='Sales.2024'!A1+'Ünicode'!B2", "=Sales.2024!A1+Ünicode!B2"),
            ("='가격₩'!A1+'₩가격'!B2+'서울·인천'!C1", "=가격₩!A1+'₩가격'!B2+서울·인천!C1"),
            ("='Q1.매출'!A1+'A1..B2'!C3", "=Q1.매출!A1+'A1..B2'!C3"),
            ("=SUM('Bob''s'!A1,'A!B'!C2)", "=SUM('Bob''s'!A1,'A!B'!C2)"),
            ('=INDIRECT("A1!C1")&"TRUE!A1"&A1!B2', """=INDIRECT("A1!C1")&"TRUE!A1"&'A1'!B2"""),
            ("='[old.xlsb]2024'!A1+2024!A2", "='[old.xlsb]2024'!A1+'2024'!A2"),
            ("='A1:TRUE'!C4+Missing!C2+2024!Name", "='A1:TRUE'!C4+Missing!C2+2024!Name"),
            ("=SUM('Sales.2024'!A1,  1)", "=SUM('Sales.2024'!A1,  1)"),
            ("=SUM('Bad!A1)", "=SUM('Bad!A1)"),
        ]
        names = [
            "2024", "TRUE", "R", "RC", "A1", "R2C3", "XFD1", "XFE1", "Sales.2024",
            "Ünicode", "가격₩", "₩가격", "서울·인천", "Q1.매출", "A1..B2", "Bob's", "A!B",
        ]
        command = (
            "import json, sys; from flow_export import _xlsb_formula; "
            "names, cases = json.load(sys.stdin); sheets = {s.casefold():s for s in names}; "
            "print(json.dumps([_xlsb_formula(f, sheets) for f in cases]))"
        )
        result = subprocess.run(
            [sys.executable, "-B", "-c", command], cwd=CLI.parent,
            input=json.dumps([names, [text for text, _ in examples]]),
            capture_output=True, encoding="utf-8", timeout=20, check=True,
        )
        self.assertEqual(json.loads(result.stdout), [expected for _, expected in examples])

    def test_xlsx_and_imported_xml_preserve_original_formula_spelling(self):
        formula = "='Sales.2024'!B1"
        self.write({"보고": {"D7": formula}, "Sales.2024": {"B1": 70}}, {("보고", "D7"): 70})
        flow = self.xml("보고!D7")
        self.assertEqual(flow.find("셀").get("수식"), formula)
        flow.set("수식기준", "XLSB토큰에서복원")
        path = self.root / "saved.xml"
        ET.ElementTree(flow).write(path, encoding="utf-8")
        result = ET.fromstring(self.run_cli(path, "--xml"))
        self.assertEqual(result.find("셀").get("수식"), formula)

    def test_xlsb_missing_placeholder_and_real_sheet_with_similar_name(self):
        steps = (
            Step(
                ("결과", "A1"),
                0,
                "number",
                "1",
                "=SH33TJSSRC355!A1+SH33TJSSRC_Report!A1",
                inputs=(("SH33TJSSRC_Report", "A1"),),
            ),
            Step(("SH33TJSSRC_Report", "A1"), 1, "number", "1"),
        )
        p = self.root / "placeholder.xml"
        p.write_text(
            flow_xml(Flow(steps), "file.xlsb", "저장된셀값", "unknown", binary=True), encoding="utf-8"
        )
        result = ET.fromstring(self.run_cli(p, "--xml"))
        self.assertEqual(result.get("셀수"), "2")
        self.assertEqual(result.find("셀").get("누락"), "xlsb_unresolved_or_external_reference")
        self.assertEqual(result.find("셀").get("입력"), "c2")

    def test_unused_sheet_is_not_read_and_active_sheet_requires_well_formed_cells(self):
        self.write({"active": {"A1": "=B1", "B1": 1}, "other": {"A1": 123}}, {("active", "A1"): 1})
        src = self.book.with_name("original.xlsx")
        self.book.rename(src)
        with ZipFile(src) as before, ZipFile(self.book, "w") as after:
            for item in before.infolist():
                data = before.read(item)
                if item.filename == "xl/worksheets/sheet2.xml":
                    self.assertIn(b">123<", data)
                    data = data.replace(b">123<", b">not_a_number<")
                after.writestr(item, data)
        self.assertEqual(self.xml("active!A1").get("셀수"), "2")
        self.run_cli(self.book, "--cell", "other!A1", "--xml", fail="invalid_workbook_or_xml")

    def test_direct_roundtrip_boolean_escaped_text_and_literal_formula(self):
        self.write({"S": {"B1": "예산 & <광고>", "B2": "=A2", "A2": True, "B3": "=C3", "C3": '="복구"'}})
        r = self.xml("S!B2")
        self.assertEqual(r.findall("셀")[1].get("값"), "true")
        self.assertEqual(r.find("제목").get("값"), "예산 & <광고>")

    def test_exact_captions_override_name_and_preceding_block_and_survive_xml_search(self):
        title = "외부몰 7월 예산"
        self.write(
            {
                title: {
                    "A1": "채널",
                    "B1": "6월",
                    "B2": "예산",
                    "A3": "외부몰",
                    "B3": 10,
                    "B5": "7월 실적",
                    "A6": "외부몰",
                    "B6": 20,
                    "B8": "7월 예산",
                    "A9": "자사몰",
                    "B9": 30,
                    "A10": "외부몰",
                    "B10": 40,
                }
            }
        )

        def candidates(path):
            result = self.run_cli(path, "--sheet", title, "--find", title)
            return [x["cell"] for x in json.loads(result)["matches"]]

        self.assertEqual(candidates(self.book), [f"'{title}'!B10"])
        root = self.xml(f"{title}!B6")
        self.assertNotIn("예산", [x.get("값") for x in root.findall("제목")])
        snap = self.root / "from-app.xml"
        self.run_cli(self.book, "--cell", f"{title}!B3:B10", "--xml", "--output", snap)
        self.assertEqual(candidates(snap), [f"'{title}'!B10"])

    def test_english_payout_title_and_month_aliases_survive_xml(self):
        self.write({"Report": {"A1": "Channel", "B1": "July 2026", "C1": "Jun",
                                "B2": "Payout", "C2": "Net payout", "A3": "Online",
                                "B3": "=C3", "C3": 654321}},
                   {("Report", "B3"): 654321})
        xml = self.xml("Report!B3")
        self.assertIsNotNone(xml.find("참조월차이"))
        saved = self.root / "payout.xml"
        ET.ElementTree(xml).write(saved, encoding="utf-8")
        for source in (self.book, saved):
            for term, address in (("Jul", "B3"), ("7월", "B3"), ("June", "C3")):
                found = self.run_cli(source, "--sheet", "Report", "--find", f"Online {term} payout")
                self.assertNotIn("654321", found)
                result = json.loads(found)
                self.assertFalse(result["partial"])
                self.assertNotIn("partial_reason", result)
                self.assertEqual([row["cell"] for row in result["matches"]], ["Report!" + address])
                self.assertIn("B2" if address == "B3" else "C2", result["matches"][0]["headings"])

    def test_monthly_english_metrics_remain_searchable(self):
        labels = ("Jan Fee", "Feb Fee", "Jan Net Payout", "Jan Commission",
                  "Jan Cost", "Jan Profit", "Jan Rate", "Jan Units",
                  "Sales Jul", "Feb Profit (USD)", "September Fees")
        titles = {address(1, i): text for i, text in enumerate(labels, 2)}
        row = {address(2, i): i for i in range(2, len(labels) + 2)}
        self.write({"S": {"A1": "Channel", "A2": "Online", **titles, **row}})
        for i, label in enumerate(labels, 2):
            with self.subTest(label=label):
                found = self.run_cli(self.book, "--sheet", "S", "--find", "Online " + label)
                self.assertEqual([m["cell"] for m in json.loads(found)["matches"]], ["S!" + address(2, i)])

    def test_find_distinguishes_result_limit_from_scan_limit(self):
        def search():
            return json.loads(self.run_cli(self.book, "--sheet", "S", "--find", "Payout"))

        self.write({"S": {"A1": "Payout", **{f"A{i}": i for i in range(2, 27)}}})
        result = search()
        self.assertTrue(result["partial"])
        self.assertEqual(result["partial_reason"], "match_limit")
        self.assertEqual(len(result["matches"]), 24)
        self.write({"S": {"A1": "Payout", "A2": "Notes", **{f"A{i}": i for i in range(3, 12004)}}})
        result = search()
        self.assertTrue(result["partial"])
        self.assertEqual(result["partial_reason"], "scan_limit")
        self.assertEqual(result["matches"], [])

    def test_truncated_aggregate_exposes_conditions_without_confirming_rows(self):
        self.write({"S": {"A1": "Online", "B1": "Paid",
                           "C1": "=SUMIFS(C2:C3001,A2:A3001,A1,B2:B3001,B1)",
                           "D1": "=A1+SUM(C2:C3001)"}},
                   {("S", "C1"): 15000, ("S", "D1"): 15000})
        raw = self.run_cli(self.book, "--cell", "S!C1", "--cell", "S!D1", "--xml")
        saved = self.root / "partial.xml"
        saved.write_text(raw, encoding="utf-8")
        for result in (raw, self.run_cli(saved, "--xml")):
            root = ET.fromstring(result)
            self.assertEqual(root.get("추적상태"), "일부")
            node = root.find("셀[@주소='C1']")
            self.assertEqual(node.get("입력범위"), "일부입력")
            self.assertIn("range_limit", node.get("누락"))
            self.assertIn("partial_input_set", node.get("누락"))
            self.assertEqual(len(node.get("입력").split()), 2)
            for attr in ("검산", "일치입력", "검색행수", "일치행수"):
                self.assertIsNone(node.get(attr))
            self.assertIsNone(root.find("셀[@주소='D1']").get("입력범위"))

    def test_dates_match_korean_month_and_conflicts_need_review(self):
        from datetime import date

        self.write(
            {
                "S": {
                    "B2": date(2026, 7, 1),
                    "C2": date(2026, 6, 1),
                    "B3": "예산",
                    "C3": "실적",
                    "A4": "외부몰",
                    "B4": "=C4",
                    "C4": 300,
                }
            },
            {("S", "B4"): 300},
        )
        root = self.xml("S!B4")
        self.assertIsNotNone(root.find("참조월차이"))
        self.assertTrue(root.find("제목").get("값").startswith("2026-07-01"))
        results = json.loads(self.run_cli(self.book, "--sheet", "S", "--find", "외부몰 7월 예산"))
        self.assertEqual([row["cell"] for row in results["matches"]], ["S!B4"])

    def test_tampered_app_targets_and_captions_fail(self):
        base, grid = fact()
        doc = ET.fromstring(formula_selection_to_ai_xml(live.enrich(base, read_from(grid))))
        graph = doc.find("계산흐름")
        p = self.root / "tampered.xml"
        graph.set("기준", "c2")
        ET.ElementTree(doc).write(p, encoding="utf-8")
        self.run_cli(p, "--xml", fail="flow_target_not_in_selection")
        graph.set("기준", "c1")
        graph.find("제목").set("주소", "D15")
        ET.ElementTree(doc).write(p, encoding="utf-8")
        self.run_cli(p, "--xml", fail="self_flow_caption")

    def test_desktop_dynamic_operators_keep_static_edges_and_original_expression(self):
        for formula, sheet, export, pos in (
            ("=@A1", "결과", "$A$1", "A1"),
            ("=@Sheet1!A1", "Sheet1", "$A$1", "A1"),
            ("=A1# + B2", "결과", "$B$2", "B2"),
            ("=IFERROR(A1#,$B$2)", "결과", "$B$2", "B2"),
        ):
            with self.subTest(formula=formula):
                sel = selection(
                    ExcelSelectionCell(
                        "$D$1",
                        "12",
                        formula,
                        references=(ref(sheet, export, (export, "12", "number")),),
                        value_kind="number",
                    )
                )
                enriched = live.enrich(sel, read_from({(sheet, pos): live.Reading("12", "number")}))
                snap = self.root / "live.xml"
                snap.write_text(formula_selection_to_ai_xml(enriched), encoding="utf-8")
                nodes = json.loads(self.run_cli(snap, "--cell", "결과!D1"))["nodes"]
                self.assertEqual(nodes[0]["formula"], formula)
                self.assertEqual(nodes[-1]["cell"], sheet + "!" + pos)
                self.assertEqual(len(nodes), 2)

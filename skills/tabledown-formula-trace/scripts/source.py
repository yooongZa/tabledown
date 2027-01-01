"""Local, bounded readers for saved Excel workbooks and Tabledown snapshots."""
from __future__ import annotations

from contextlib import ExitStack, closing
from dataclasses import dataclass, field
from datetime import date, time, timedelta
from decimal import Decimal, InvalidOperation
from io import BytesIO
from pathlib import Path
import re
from zipfile import ZipFile

from defusedxml.ElementTree import fromstring
from openpyxl import load_workbook
from openpyxl.utils.cell import get_column_letter, range_boundaries

MAX_BYTES = 32 * 1024**2
MAX_XML = 10_000_000
MAX_CELLS = 500_000
MAX_AREA = 3_000_000
MAX_LINKS = 50_000
MAX_FORMULA = 16_384

Key = tuple[str, str]
_A1 = re.compile(r"\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}")
_KINDS = {"number", "text", "boolean", "error", "blank"}
# Match Tabledown's formula literals, including Excel COM and AppleScript spellings.
_BOOLEANS = {"true": "true", "1": "true", "-1": "true", "false": "false", "0": "false"}


def bounds(address: str) -> tuple[int, int, int, int]:
    parts = address.split(":")
    if len(parts) > 2 or not all(_A1.fullmatch(s) for s in parts):
        raise ValueError("invalid_a1")
    x, y, end_x, end_y = range_boundaries(address)
    if max(x, end_x) > 16384 or max(y, end_y) > 1048576:
        raise ValueError("invalid_a1")
    return min(x, end_x), min(y, end_y), max(x, end_x), max(y, end_y)


def rect(address: str) -> str:
    x, y, xx, yy = bounds(address)
    start = get_column_letter(x) + str(y)
    return start if (x, y) == (xx, yy) else start + ":" + get_column_letter(xx) + str(yy)


def expand(address: str, limit: int):
    x, y, xx, yy = bounds(address)
    if (xx - x + 1) * (yy - y + 1) > limit:
        raise ValueError("range_limit")
    for r in range(y, yy + 1):
        for c in range(x, xx + 1):
            yield get_column_letter(c) + str(r)


def address_of(key: Key) -> str:
    sheet, cell = key
    if re.fullmatch(r"[\w.]+", sheet) is None:
        sheet = "'" + sheet.replace("'", "''") + "'"
    return f"{sheet}!{cell}"


@dataclass
class Cell:
    kind: str
    value: str | None = None
    formula: str | None = None
    issues: tuple[str, ...] = ()
    # None for a workbook. XML lists only the source ranges exported for this cell.
    exported: tuple[Key, ...] | None = None
    reference_only: bool = False
    # Explicitly exported slices of whole axes or filtered lookup ranges.
    slices: dict[Key, tuple[Key, ...]] = field(default_factory=dict)
    # Counts from a projected XML are historical evidence, never a new check.
    prior_match: dict | None = None
    prior_difference: str | None = None


@dataclass
class Book:
    name: str
    source: str
    sheets: dict[str, str] = field(default_factory=dict)
    cells: dict[Key, Cell] = field(default_factory=dict)
    calc: list[dict] = field(default_factory=list)
    names: dict[tuple[str, str], str] = field(default_factory=dict)
    notes: list[str] = field(default_factory=list)
    hidden: set[str] = field(default_factory=set)
    labels: dict[Key, tuple] = field(default_factory=dict)
    # True denotes an Excel percent display, None an unresolved format.
    # The stored value itself remains a fraction, never multiplied by 100.
    percentages: dict[Key, bool | None] = field(default_factory=dict)
    flow_roots: list[Key] = field(default_factory=list)
    flow_flags: set[str] = field(default_factory=set)

    def sheet(self, name: str) -> str:
        if not name or len(name) > 255 or any(c in name for c in "[]:*/?\\"):
            raise ValueError("invalid_sheet_name")
        return self.sheets.setdefault(name.casefold(), name)

    def record(self, key: Key, cell: Cell):
        old = self.cells.get(key)
        if old is not None:
            same = (old.kind, old.value) == (cell.kind, cell.value)
            if not same and old.kind == cell.kind == "number":
                same = Decimal(old.value) == Decimal(cell.value)
            if not same or (not old.reference_only and not cell.reference_only and old != cell):
                raise ValueError("conflicting_snapshots: " + address_of(key))
            if cell.reference_only:
                return
        if len(self.cells) >= MAX_CELLS:
            raise ValueError("cell_limit")
        self.cells[key] = cell


def _value(cell) -> tuple[str, str | None]:
    v = cell.value
    if v is None:
        return "blank", None
    if cell.data_type == "e":
        return "error", str(v)
    if isinstance(v, bool):
        return "boolean", str(v).lower()
    if isinstance(v, (date, time, timedelta)):
        return "date_or_time", str(v)
    if isinstance(v, (int, float)):
        return "number", str(v)
    return "text", str(v)


def _excel(path: Path, raw: bytes) -> Book:
    with ZipFile(BytesIO(raw)) as archive:
        entries = archive.infolist()
        if len(entries) > 4096 or sum(i.file_size for i in entries) > 96 * 1024**2:
            raise ValueError("workbook_size_limit")
        if len(set(archive.namelist())) != len(entries):
            raise ValueError("ambiguous_workbook_parts")
        if any(i.flag_bits & 1 for i in entries):
            raise ValueError("encrypted_workbook")
        # Only explicitly qualified absolute, single-area names can be followed.
        # Relative/dynamic names may depend on the active cell or another workbook.
        meta = fromstring(archive.read("xl/workbook.xml"), forbid_dtd=True)
    result = Book(path.name, "workbook")
    result.notes.append("saved_cache_only_no_recalculation")
    with ExitStack() as stack:
        def open_copy(values):
            wb = load_workbook(BytesIO(raw), read_only=True, data_only=values,
                               keep_links=False, keep_vba=False)
            return stack.enter_context(closing(wb))

        formulas, values = open_copy(False), open_copy(True)
        calc = formulas.calculation
        result.calc.append({"mode": getattr(calc, "calcMode", None) or "unknown",
                            "recalc_requested": bool(getattr(calc, "fullCalcOnLoad", False)
                                                     or getattr(calc, "forceFullCalc", False)),
                            "freshness": "unverified"})
        for item in meta.findall("./{*}definedNames/{*}definedName"):
            idx = item.get("localSheetId")
            scope = formulas.sheetnames[int(idx)].casefold() if idx is not None else ""
            name = item.get("name", "").casefold()
            result.names[scope, name] = (item.text or "").strip()
        area = 0
        for sheet in formulas.worksheets:
            title = result.sheet(sheet.title)
            other = values[sheet.title]
            # Avoid trusting a stale A1 dimension. Count sparse row positions as well.
            sheet.reset_dimensions()
            other.reset_dimensions()
            for i, (line, cached) in enumerate(zip(sheet, other, strict=True), 1):
                area += max(1, len(line))
                if area > MAX_AREA or i > 1048576 or len(line) > 16384:
                    raise ValueError("sheet_scan_limit")
                for j, (c, v) in enumerate(zip(line, cached, strict=True), 1):
                    if c.value is None:
                        continue
                    formula, issues = None, []
                    kind, value = _value(v)
                    if c.data_type == "f":
                        formula = c.value if isinstance(c.value, str) else getattr(c.value, "text", None)
                        if not isinstance(c.value, str):
                            # Modern Excel can store even a single-key XLOOKUP
                            # as an array formula. Never infer a spilled result.
                            if (getattr(c.value, "ref", None) == c.coordinate
                                    and re.match(r"^=(?:_xlfn\.)?XLOOKUP\(", formula or "", re.I)):
                                issues.append("single_cell_array_lookup")
                            else:
                                issues.append("array_or_data_table")
                        if not formula or not formula.startswith("="):
                            issues.append("unknown_formula")
                            formula = None
                        if value is None:
                            kind = "uncached"
                            issues.append("missing_cache")
                    if formula and len(formula) > MAX_FORMULA:
                        raise ValueError("formula_length_limit")
                    result.record((title, get_column_letter(j) + str(i)),
                                  Cell(kind, value, formula, tuple(issues)))
    if not result.sheets:
        raise ValueError("no_worksheets")
    return result


def _xml_cell(el, *, ref=False, exported=None) -> Cell:
    kind, value = el.get("값종류"), el.get("값")
    if kind not in _KINDS or (value is None) != (kind == "blank"):
        raise ValueError("invalid_xml_value")
    if kind == "boolean":
        value = _BOOLEANS.get(value.casefold())
        if value is None:
            raise ValueError("invalid_boolean")
    if kind == "number":
        try:
            if len(value) > 100 or not Decimal(value).is_finite():
                raise ValueError("invalid_number")
        except InvalidOperation as exc:
            raise ValueError("invalid_number") from exc
    formula = el.get("수식")
    if formula is not None and (len(formula) > MAX_FORMULA or not formula.startswith("=") or ref):
        raise ValueError("invalid_xml_formula")
    issues = el.get("참조누락이유", "").split(",") if el.get("참조상태") == "일부" else []
    # Never execute XML text, including the optional substituted expression.
    return Cell(kind, value, formula, tuple(i or "partial" for i in issues), exported, ref)


def _xml(raw: bytes, existing: Book | None) -> Book:
    if len(raw) > MAX_XML:
        raise ValueError("xml_size_limit")
    root = fromstring(raw, forbid_dtd=True)
    if root.tag == "계산흐름":
        from flow_export import import_flow
        name = root.get("통합문서")
        if not name or (existing and existing.name != name):
            raise ValueError("workbook_mismatch")
        book = existing or Book(name, "xml")
        book.calc.append({"mode": root.get("계산모드", "unknown"),
                          "state": root.get("계산상태", "unknown"),
                          "status": root.get("계산결과상태", "freshness_unverified")})
        import_flow(root, book)
        return book
    if root.tag == "표":
        raise ValueError("display_values_only: use Tabledown formula XML or the workbook")
    if root.tag != "표범위" or root.get("형식버전") not in ("1", "2"):
        raise ValueError("not_tabledown_formula_xml")
    name = root.get("통합문서")
    if not name or (existing is not None and existing.name != name):
        raise ValueError("workbook_mismatch")
    book = existing or Book(name, "xml")
    title = book.sheet(root.get("시트"))
    compact = root.get("형식버전") == "1"
    if compact != (root.find("참조목록") is not None):
        raise ValueError("wrong_xml_layout")
    selection = rect(root.get("주소", ""))
    selected = tuple(expand(selection, 10000))
    x, y, xx, yy = bounds(selection)
    if (int(root.get("행수", 0)), int(root.get("열수", 0))) != (yy-y+1, xx-x+1):
        raise ValueError("inconsistent_selection")
    book.calc.append({"sheet": title, "range": selection, "version": root.get("형식버전"),
                      "mode": root.get("계산모드", "unknown"), "state": root.get("계산상태", "unknown"),
                      "status": root.get("계산결과상태", "unknown")})
    used = 0

    def read_group(group):
        nonlocal used
        sheet = book.sheet(group.get("시트"))
        addr = rect(group.get("주소", ""))
        expected = tuple(expand(addr, 2048))
        used += len(expected)
        if used > MAX_LINKS:
            raise ValueError("reference_limit")
        cells = group.findall("참조셀")
        if len(cells) != len(expected) or any(rect(c.get("주소", "")) != a for c, a in zip(cells, expected)):
            raise ValueError("inconsistent_reference_range")
        for a, c in zip(expected, cells):
            book.record((sheet, a), _xml_cell(c, ref=True))
        return sheet, addr

    groups = {}
    for g in root.findall("./참조목록/참조범위"):
        gid = g.get("id")
        if not gid or gid in groups:
            raise ValueError("invalid_shared_reference")
        groups[gid] = read_group(g)
    rows = root.findall("행")
    if len(rows) != yy-y+1 or any(len(r.findall("셀")) != xx-x+1 for r in rows):
        raise ValueError("inconsistent_rows")
    owners = root.findall("./행/셀")
    for addr, el in zip(selected, owners, strict=True):
        if rect(el.get("주소", "")) != addr:
            raise ValueError("inconsistent_cell_address")
        if compact and el.findall("참조범위") or not compact and el.findall("참조"):
            raise ValueError("mixed_xml_layout")
        refs = []
        for link in el.findall("참조"):
            if link.get("ref") not in groups:
                raise ValueError("missing_shared_reference")
            refs.append(groups[link.get("ref")])
        refs.extend(read_group(g) for g in el.findall("참조범위"))
        if refs and not el.get("수식"):
            raise ValueError("reference_without_formula")
        book.record((title, addr), _xml_cell(el, exported=tuple(refs)))
    flows = root.findall("계산흐름")
    if len(flows) > 1:
        raise ValueError("duplicate_flow")
    if flows:
        from flow_export import import_flow
        targets = {(title, a) for a, c in zip(selected, owners, strict=True) if c.get("수식")}
        import_flow(flows[0], book, desktop_targets=targets)
    return book


def read(paths: list[Path]) -> Book:
    if not 1 <= len(paths) <= 16:
        raise ValueError("supply_one_workbook_or_up_to_16_xml_exports")
    if not all(p.is_file() for p in paths) or sum(p.stat().st_size for p in paths) > MAX_BYTES:
        raise ValueError("missing_file_or_size_limit")
    if len(paths) == 1 and paths[0].suffix.lower() in (".xlsx", ".xlsm"):
        return _excel(paths[0], paths[0].read_bytes())
    if not all(p.suffix.lower() == ".xml" for p in paths):
        raise ValueError("supply_one_workbook_or_formula_xml")
    book = None
    for p in paths:
        book = _xml(p.read_bytes(), book)
    if any(c["state"] in ("calculating", "pending") or c["status"] == "calculation_incomplete"
           for c in book.calc):
        book.notes.append("calculation_incomplete")
    if len(paths) > 1:
        book.notes.append("multiple_xml_exports_not_one_snapshot")
    if any(c.reference_only for c in book.cells.values()):
        book.notes.append("xml_reference_values_may_have_unexported_formulas")
    return book

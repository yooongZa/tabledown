"""Bounded, on-demand worksheet access for calculation XML and title search."""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import warnings
from contextlib import contextmanager
from functools import lru_cache
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from defusedxml.ElementTree import fromstring, iterparse
from flow_context import percent_format, point
from openpyxl import DEFUSEDXML, load_workbook
from openpyxl.styles.numbers import BUILTIN_FORMATS, BUILTIN_FORMATS_MAX_SIZE
from openpyxl.utils.cell import get_column_letter
from openpyxl.worksheet._reader import DATA_TAG, FORMULA_TAG, ROW_TAG, WorkSheetParser
from openpyxl.worksheet.formula import ArrayFormula
from source import MAX_FORMULA, Book, Cell, read

MAX_FILE = 80 * 1024**2
MAX_EXPANDED = 512 * 1024**2
MAX_RECORDS = 1_500_000
MAX_TEXT = 64_000_000
MAX_SHEETS = 256


def _checked_bytes(path: Path) -> bytes:
    if not path.is_file() or path.stat().st_size > MAX_FILE:
        raise ValueError("missing_file_or_size_limit")
    with path.open("rb") as f:
        data = f.read(MAX_FILE + 1)
    if len(data) > MAX_FILE:
        raise ValueError("file_size_limit")
    with ZipFile(BytesIO(data)) as z:
        entries = z.infolist()
        if len(entries) > 8192 or sum(i.file_size for i in entries) > MAX_EXPANDED:
            raise ValueError("workbook_size_limit")
        if len({i.filename.casefold() for i in entries}) != len(entries):
            raise ValueError("ambiguous_workbook_parts")
        for i in entries:
            if i.flag_bits & 1:
                raise ValueError("encrypted_workbook")
            if i.filename.startswith("/") or ".." in i.filename.split("/") or "\\" in i.filename:
                raise ValueError("invalid_workbook_part")
            if (
                i.filename == "xl/sharedStrings.xml"
                and i.file_size > 64 * 1024**2
                or i.filename in {"xl/workbook.xml", "xl/styles.xml", "xl/workbook.bin"}
                and i.file_size > 16 * 1024**2
            ):
                raise ValueError("workbook_metadata_limit")
        expected = "xl/workbook.bin" if path.suffix.lower() == ".xlsb" else "xl/workbook.xml"
        if expected not in z.namelist():
            raise ValueError("wrong_workbook_type")
    return data


class _SheetCells(dict):
    """Only sheets addressed by roots, references or the explicit search are scanned."""

    def __init__(self, sheets, load):
        super().__init__()
        self.pending = set(sheets)
        self.load = load
        self.characters = 0
        self.records = 0

    def ensure(self, name):
        if name not in self.pending:
            return
        self.pending.remove(name)
        for coord, cell in self.load(name):
            self.records += 1
            self.characters += len(cell.value or "") + len(cell.formula or "")
            if self.records > MAX_RECORDS or self.characters > MAX_TEXT:
                raise ValueError("worksheet_data_limit")
            if len(cell.formula or "") > MAX_FORMULA:
                raise ValueError("formula_length_limit")
            if cell.kind == "blank" and not cell.formula and not cell.issues:
                continue
            key = name, coord
            if dict.__contains__(self, key):
                raise ValueError("duplicate_cell")
            self[key] = cell

    def __contains__(self, key):
        self.ensure(key[0])
        return super().__contains__(key)

    def get(self, key, default=None):
        self.ensure(key[0])
        return super().get(key, default)

    def __getitem__(self, key):
        self.ensure(key[0])
        return super().__getitem__(key)


class _Parser(WorkSheetParser):
    """Read the original formula and its cache from the same OOXML element.

    openpyxl 3.1 handles styles, rich strings and relative shared formulas.
    Never infer a formula from a string starting with '='.
    """

    def parse_cell(self, element):
        data = super().parse_cell(element)
        row, col = data["row"], data["column"]
        if not (1 <= row <= 1048576 and 1 <= col <= 16384):
            raise ValueError("out_of_bounds")
        addr = get_column_letter(col) + str(row)
        value, typ = data["value"], data["data_type"]
        kind = {"e": "error", "b": "boolean", "n": "number", "d": "date_or_time"}.get(typ, "text")
        if value is None:
            kind = "blank"
        elif kind == "boolean":
            value = str(value).lower()
        else:
            value = str(value)
        f, issues = None, []
        tag = element.find(FORMULA_TAG)
        if tag is not None:
            raw = self.parse_formula(element)
            if isinstance(raw, str) and raw != "=":
                f = raw
            elif isinstance(raw, ArrayFormula) and raw.text:
                f = raw.text
                if raw.ref == addr and re.match(r"^=(?:_xlfn\.)?XLOOKUP\(", f, re.I):
                    issues.append("single_cell_array_lookup")
                else:
                    issues.append("array_or_data_table")
            else:
                issues.append("unknown_formula")
            if value is None:
                # A stored string with an explicit empty v is different from
                # openpyxl's uncalculated numeric formula with an empty v.
                if element.get("t") == "str" and element.find("{*}v") is not None:
                    value, kind = "", "text"
                else:
                    kind = "uncached"
                    issues.append("missing_cache")
        return addr, Cell(kind, value, f, tuple(issues)), data["style_id"]

    def records(self):
        # Do not expand sparse dimensions, merged spans or entire column styles.
        for _, item in iterparse(self.source, forbid_dtd=True):
            if item.tag == ROW_TAG:
                _, row = self.parse_row(item)
                yield from row
                item.clear()
            elif item.tag == DATA_TAG:
                break


def _xlsx(book, wb, meta):
    if len(wb.worksheets) > MAX_SHEETS:
        raise ValueError("sheet_count_limit")
    for sheet in wb.worksheets:
        title = book.sheet(sheet.title)
        if sheet.sheet_state != "visible":
            book.hidden.add(title)
    for item in meta.findall("./{*}definedNames/{*}definedName"):
        idx = item.get("localSheetId")
        scope = wb.sheetnames[int(idx)].casefold() if idx is not None else ""
        book.names[scope, item.get("name", "").casefold()] = (item.text or "").strip()
    calc = wb.calculation
    book.calc.append(
        {
            "mode": getattr(calc, "calcMode", None) or "unknown",
            "recalc_requested": bool(
                getattr(calc, "fullCalcOnLoad", False) or getattr(calc, "forceFullCalc", False)
            ),
            "freshness": "unverified",
        }
    )

    # A cell's style index points to a format ID, not directly to a number
    # format string. Keep only styles containing a possible percent sign.
    formats = {}
    for i, style in enumerate(wb._cell_styles):
        ident = style.numFmtId
        if ident < BUILTIN_FORMATS_MAX_SIZE:
            code = BUILTIN_FORMATS.get(ident, "General")
        else:
            idx = ident - BUILTIN_FORMATS_MAX_SIZE
            code = wb._number_formats[idx] if idx < len(wb._number_formats) else None
        if code is None or "%" in code:
            formats[i] = code

    def load(name):
        ws = wb[name]
        with ws._get_source() as stream:
            parser = _Parser(
                stream,
                ws._shared_strings,
                data_only=True,
                epoch=wb.epoch,
                date_formats=wb._date_formats,
                timedelta_formats=wb._timedelta_formats,
            )
            for coord, cell, style in parser.records():
                if cell.kind == "number" and (style in formats or not 0 <= style < len(wb._cell_styles)):
                    book.percentages[name, coord] = percent_format(formats.get(style), cell.value)
                yield coord, cell

    book.cells = _SheetCells(book.sheets.values(), load)


def _xlsb(book, raw, only_sheets):
    from setup_xlsb import library, verify

    node = shutil.which("node")
    if not node or not library.is_file():
        raise ValueError("xlsb_requires_node_and_setup_xlsb")
    verify(library.read_bytes())
    args = [
        node,
        "--max-old-space-size=1024",
        str(Path(__file__).with_name("xlsb.cjs")),
        str(library),
        "list" if only_sheets else "read",
    ]
    # No path to the workbook, shell, environment-based JS preload or child log.
    env = {k: os.environ[k] for k in ("SYSTEMROOT", "PATH") if k in os.environ}
    child = subprocess.run(
        args, input=raw, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, timeout=100, env=env, check=False
    )
    if child.returncode:
        raise ValueError("xlsb_decode_or_size_limit")
    rows = BytesIO(child.stdout)
    meta = json.loads(next(rows, b"{}"))
    if not meta.get("sheets") or len(meta["sheets"]) > MAX_SHEETS:
        raise ValueError("xlsb_invalid_worksheets")
    for name, hidden in meta["sheets"]:
        title = book.sheet(name)
        if hidden:
            book.hidden.add(title)
    book.calc.append({"mode": "unknown", "freshness": "unverified"})
    book.notes.append("xlsb_reconstructed_formulas")
    for name, ref, index in meta.get("names", []):
        scope = "" if index is None else meta["sheets"][index][0].casefold()
        book.names[scope, name.casefold()] = ref
    if only_sheets:
        return
    index = {}
    for line in rows:
        if line.startswith(b"{"):
            idx = json.loads(line)["sheet"]
            if idx != len(index) or idx >= len(meta["sheets"]):
                raise ValueError("xlsb_invalid_worksheets")
            index[meta["sheets"][idx][0]] = idx, rows.tell()
    if len(index) != len(meta["sheets"]) or set(index) != set(book.sheets.values()):
        raise ValueError("xlsb_invalid_worksheets")

    # Worksheets often repeat the same layout. Reuse only address checks
    # and value-independent formats for this input, never another cell's value.
    checked_point = lru_cache(maxsize=16384)(point)

    @lru_cache(maxsize=256)
    def common_unit(code):
        return percent_format(code, None)

    def load(name):
        sheet, offset = index[name]
        rows.seek(offset)
        for line in rows:
            if line.startswith(b"{"):
                break
            for idx, coord, kind, value, formula, issues, *formats in json.loads(line):
                if idx != sheet:
                    raise ValueError("xlsb_invalid_worksheets")
                checked_point(coord)
                if kind == "number" and formats:
                    code = formats[0]
                    unit = common_unit(code)
                    book.percentages[name, coord] = unit if unit is not None else percent_format(code, value)
                yield coord, Cell(kind, value, formula, tuple(issues))

    book.cells = _SheetCells(book.sheets.values(), load)


@contextmanager
def open_flow(paths, *, only_sheets=False):
    """Read only the requested local file. Treat a single XML snapshot as data."""
    if len(paths) != 1 or paths[0].suffix.lower() not in (".xlsx", ".xlsm", ".xlsb"):
        yield read(paths)
        return
    path = paths[0]
    raw = _checked_bytes(path)
    book = Book(path.name, "workbook")
    book.notes.append("saved_cache_only_no_recalculation")
    if path.suffix.lower() == ".xlsb":
        _xlsb(book, raw, only_sheets)
        yield book
        return
    if not DEFUSEDXML:
        raise ValueError("missing_defusedxml")
    with ZipFile(BytesIO(raw)) as archive:
        meta = fromstring(archive.read("xl/workbook.xml"), forbid_dtd=True)
    with warnings.catch_warnings():
        # Do not print raw workbook content in library warnings.
        warnings.simplefilter("ignore")
        wb = load_workbook(BytesIO(raw), read_only=True, data_only=True, keep_links=False, keep_vba=False)
        try:
            _xlsx(book, wb, meta)
            if not book.sheets:
                raise ValueError("no_worksheets")
            yield book
        finally:
            wb.close()

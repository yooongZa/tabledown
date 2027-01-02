# /// script
# requires-python = ">=3.10"
# dependencies = ["openpyxl>=3.1.5,<3.2", "defusedxml>=0.7.1,<1"]
# ///
"""Find Excel headers, then read a range as Markdown or Tabledown formula XML."""
from __future__ import annotations

import argparse
import csv
import html
import io
import json
import math
import re
import sys
import warnings
from contextlib import ExitStack, closing
from dataclasses import dataclass
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

MAX_CELLS = 10_000
MAX_INPUT = 32 * 1024**2
MAX_CHARS = 5_000_000
MAX_OUTPUT = 10_000_000
PAGE_SIZE = 50
HEADER_ROWS = 32
HEADER_COLS = 64
LABEL_LIMIT = 64
NO_CACHE = "[no cached result]"


class ExportError(Exception):
    """An actionable error that contains no workbook contents."""


@dataclass(frozen=True)
class Cell:
    value: str | None = None
    kind: str = "blank"
    formula: str | None = None

    @property
    def missing(self):
        return self.formula is not None and self.value is None


@dataclass(frozen=True)
class Area:
    left: int
    top: int
    right: int
    bottom: int

    @property
    def width(self):
        return self.right - self.left + 1

    @property
    def height(self):
        return self.bottom - self.top + 1

    def check(self):
        if not (1 <= self.width and 1 <= self.height and
                self.right <= 16_384 and self.bottom <= 1_048_576):
            raise ExportError("Use a top-left to bottom-right A1 range within the sheet.")
        if self.height * self.width > MAX_CELLS:
            raise ExportError("Select at most 10,000 cells.")
        return self


def area_for(address):
    def point(part):
        match = re.fullmatch(r"\$?([a-zA-Z]{1,3})\$?([1-9][0-9]{0,6})", part)
        if not match:
            raise ExportError("Expected one cell or rectangle, for example B2:D8.")
        col = 0
        for c in match[1].upper():
            col = 26 * col + ord(c) - 64
        return col, int(match[2])

    start, sep, end = address.partition(":")
    return Area(*point(start), *point(end if sep else start)).check()


def absolute(col, row):
    letters = ""
    while col:
        col, index = divmod(col - 1, 26)
        letters = chr(65 + index) + letters
    return f"${letters}${row}"


def read_input(source):
    if source == "-":
        data = sys.stdin.buffer.read(MAX_INPUT + 1)
    else:
        path = Path(source)
        if not path.is_file():
            raise ExportError("Provide a readable local file.")
        with path.open("rb") as stream:
            data = stream.read(MAX_INPUT + 1)
    if not data or len(data) > MAX_INPUT:
        raise ExportError("Provide a nonempty file up to 32 MiB.")
    return data


def delimited(raw, dialect, area):
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        raise ExportError("Export the table as UTF-8 CSV or TSV.") from None
    if "\x00" in text:
        raise ExportError("Unexpected NUL in text input. Use UTF-8 CSV or TSV.")
    csv.field_size_limit(MAX_CHARS)
    # A quote in pasted tab-separated text must never consume the next row.
    reader = csv.reader(io.StringIO(text, newline=""), strict=True,
                        delimiter="," if dialect == "csv" else "\t",
                        quotechar=None if dialect == "tsv" else '"')
    rows, width = [], 0
    for index, line in enumerate(reader, 1):
        # Measure records before slicing. A short row can still have an empty
        # cell in a column established by a different record.
        width = max(width, len(line))
        if area:
            if area.top <= index <= area.bottom:
                rows.append(line[area.left - 1:area.right])
            if index >= area.bottom and width >= area.right:
                break
        else:
            rows.append(line)
            if len(rows) * max(1, width) > MAX_CELLS:
                raise ExportError("Select at most 10,000 cells.")
    if area:
        if len(rows) != area.height:
            raise ExportError("The requested rows extend beyond the input.")
        if area.right > width:
            raise ExportError("The requested columns extend beyond the input.")
        width = area.width
    if not width:
        raise ExportError("No columns found in the selected input.")
    return [[Cell(v, "text") for v in row] + [Cell()] * (width - len(row)) for row in rows]


def excel_cell(source, cached):
    formula = None
    if source.data_type == "f":
        formula = source.value
        if not isinstance(formula, str):
            # Only the anchor has a formula in a saved array.
            formula = getattr(formula, "text", None)
        if not formula or not formula.startswith("=") or len(formula) == 1:
            raise ExportError("The selection contains a formula without readable A1 text.")
    v = cached.value
    if v is None:
        return Cell(formula=formula)
    if cached.data_type == "e":
        return Cell(str(v), "error", formula)
    if isinstance(v, bool):
        return Cell(str(v).lower(), "boolean", formula)
    if isinstance(v, (int, float)):
        if isinstance(v, float) and not math.isfinite(v):
            raise ExportError("Non-finite number in workbook.")
        return Cell(str(v), "number", formula)
    return Cell(str(v), "text", formula)


def sheet_list(book, page):
    visible = [s for s in book.worksheets if s.sheet_state == "visible"]
    start = (page - 1) * PAGE_SIZE
    if page < 1 or (page > 1 and start >= len(visible)):
        raise ExportError("Choose a listed worksheet page.")
    return {
        "sheets": [{"name": s.title, "reported_range": bounds(s)}
                   for s in visible[start:start + PAGE_SIZE]],
        "hidden_count": len(book.worksheets) - len(visible),
        "next_page": page + 1 if start + PAGE_SIZE < len(visible) else None,
    }


def bounds(sheet):
    # Dimensions in saved workbooks can be missing, stale or inflated by formatting.
    if sheet.max_column and sheet.max_row:
        return sheet.calculate_dimension()


def hidden_axes(sheet, area):
    # Read-only worksheets in openpyxl 3.1 do not expose row/column visibility.
    from defusedxml.ElementTree import iterparse
    rows, cols = set(), set()
    with sheet._get_source() as src:
        index = 0
        default_hidden = False
        for event, e in iterparse(src, events=("start", "end"), forbid_dtd=True):
            if event == "end":
                e.clear()
                continue
            hidden = e.get("hidden") in ("1", "true")
            if e.tag.endswith("}sheetFormatPr"):
                default_hidden = e.get("zeroHeight") in ("1", "true")
            elif e.tag.endswith("}row"):
                index = int(e.get("r", index + 1))
                if index > area.bottom:
                    break
                hidden |= default_hidden and e.get("hidden") not in ("false", "0")
                if hidden and index >= area.top:
                    rows.add(index)
            elif hidden and e.tag.endswith("}col"):
                cols.update(range(max(area.left, int(e.get("min"))),
                                  min(area.right, int(e.get("max"))) + 1))
    return rows, cols


def header_candidates(sheet, area):
    if sheet.sheet_state != "visible":
        raise ExportError("Choose a visible worksheet for discovery.")
    if area is None:
        x, y = sheet.min_column or 1, sheet.min_row or 1
        area = Area(x, y, min(16384, x + HEADER_COLS - 1),
                    min(1048576, y + HEADER_ROWS - 1)).check()
    if area.width > HEADER_COLS or area.height > HEADER_ROWS:
        raise ExportError("Preview at most 32 rows and 64 columns per window.")

    hidden_rows, hidden_cols = hidden_axes(sheet, area)
    result = {"sheet": sheet.title, "reported_range": bounds(sheet),
              "window": f"{absolute(area.left, area.top)}:{absolute(area.right, area.bottom)}",
              "hidden_axes_skipped": bool(hidden_rows or hidden_cols),
              "header_candidates": [], "shortened": []}
    # A wider row below sparse labels may already be a data record.
    # Return at most one row. For an ambiguous title, suggest coordinates only.
    rows = sheet.iter_rows(min_row=area.top, max_row=area.bottom,
                           min_col=area.left, max_col=area.right)
    single = False
    for i, row in enumerate(rows, area.top):
        if i in hidden_rows:
            continue
        cells = [c for j, c in enumerate(row, area.left)
                 if j not in hidden_cols and c.value is not None]
        if any(c.row != i or not area.left <= c.column <= area.right for c in cells):
            raise ExportError("A cell has an inconsistent worksheet address.")
        if not cells:
            # Blank or hidden-only rows cannot turn a possible record into a header.
            continue
        if not all(c.data_type in ("s", "d") or
                   (type(c.value) is int and 1900 <= c.value <= 2100) for c in cells):
            break
        if len(cells) == 1 and min(area.height, area.width) > 1 and sheet.max_column != sheet.min_column:
            result.setdefault("check_range", cells[0].coordinate)
            single = True
            continue
        if single:
            result["check_range"] = f"{cells[0].coordinate}:{cells[-1].coordinate}"
            break
        result.pop("check_range", None)
        labels = {}
        for c in cells:
            value = str(c.value)
            if len(value) > LABEL_LIMIT:
                result["shortened"].append(c.coordinate)
            labels[c.coordinate] = value[:LABEL_LIMIT]
        result["header_candidates"].append(labels)
        break
    return result


def excel(raw, args, area):
    try:
        from defusedxml.ElementTree import fromstring
        from openpyxl import DEFUSEDXML, load_workbook
    except ImportError:
        raise ExportError("Excel needs openpyxl 3.1.5+ and defusedxml 0.7.1+.") from None
    if not DEFUSEDXML:
        raise ExportError("Enable defusedxml for openpyxl before reading Excel files.")
    with ZipFile(io.BytesIO(raw)) as archive:
        entries = archive.infolist()
        if len(entries) > 4096 or sum(e.file_size for e in entries) > 96 * 1024**2:
            raise ExportError("Workbook exceeds 4,096 parts or 96 MiB expanded.")
        if len(set(archive.namelist())) != len(entries) or any(e.flag_bits & 1 for e in entries):
            raise ExportError("Duplicate or encrypted workbook parts.")
        fromstring(archive.read("xl/workbook.xml"), forbid_dtd=True)

    with ExitStack() as stack:
        # Both views read the same snapshot, even if Excel saves the file again.
        def view(values):
            book = load_workbook(io.BytesIO(raw), read_only=True, data_only=values,
                                 keep_links=False, keep_vba=False)
            stack.enter_context(closing(book))
            return book

        formulas = view(False)
        if args.format == "sheets":
            return sheet_list(formulas, args.page if args.page is not None else 1)
        sheet = args.sheet
        if sheet not in [ws.title for ws in formulas.worksheets]:
            raise ExportError("Specify the exact worksheet name.")
        if args.format == "headers":
            return header_candidates(formulas[sheet], area)
        values = view(True)
        mode = getattr(formulas.calculation, "calcMode", None) or "unknown"

        def selected(book):
            return book[sheet].iter_rows(min_col=area.left, min_row=area.top,
                                         max_col=area.right, max_row=area.bottom)

        rows, size = [], 0
        for line, cached in zip(selected(formulas), selected(values), strict=True):
            row = []
            for col, (c, v) in enumerate(zip(line, cached, strict=True), area.left):
                if c.value is not None and (c.row != area.top + len(rows) or c.column != col):
                    raise ExportError("A cell has an inconsistent worksheet address.")
                row.append(excel_cell(c, v))
            size += sum(len(c.value or "") + len(c.formula or "") for c in row)
            if size > MAX_CHARS:
                raise ExportError("Selection exceeds 5 million characters.")
            rows.append(row)
        # A read-only iterator can end at the last saved row, before the selection ends.
        while len(rows) < area.height:
            rows.append([Cell()] * area.width)
        if not any(c.value is not None or c.formula for row in rows for c in row):
            raise ExportError("No saved cells in this range. Check the sheet and range.")
        return rows, mode


def markdown(rows, no_header):
    def whitespace(match):
        run = match.group()
        # HTML decodes these numeric references as nothing or as an ellipsis.
        if run[0] in "\v\x1c\x1d\x1e\x1f\x85":
            raise ExportError(f"Replace U+{ord(run[0]):04X} with a space or line break before Markdown export.")
        return f"&#{ord(run[0])};" * len(run)

    def escape(cell):
        value = NO_CACHE if cell.missing else cell.value or ""
        value = value.replace("\r\n", "\n").replace("\r", "\n")
        text = html.escape(value, quote=False)
        # Protect data from Markdown's padding trim, including each side of a break.
        text = re.sub(r"(?m)^ +| {2,}| $|[^\S \n]", whitespace, text)
        return re.sub(r"([\\`*_\[\]|~])", r"\\\1", text).replace("\n", "<br>")

    width = len(rows[0])
    lines = [[escape(cell) for cell in row] for row in rows]
    if no_header:
        lines.insert(0, [f"Column {i + 1}" for i in range(width)])
    lines.insert(1, ["---"] * width)
    return "\n".join("| " + " | ".join(row) + " |" for row in lines)


def formula_xml(rows, name, sheet, area, mode):
    address = absolute(area.left, area.top)
    if area.width != 1 or area.height != 1:
        address += ":" + absolute(area.right, area.bottom)
    root = ET.Element("표범위", 통합문서=name, 시트=sheet, 주소=address,
                      행수=str(area.height), 열수=str(area.width), 형식버전="2",
                      계산모드=mode, 계산상태="unavailable", 계산결과상태="freshness_unverified",
                      값기준="저장된셀값", 표시정보상태="미포함", 병합정보상태="미포함")
    for index, row in enumerate(rows, 1):
        line = ET.SubElement(root, "행", 인덱스=str(index))
        for col, cell in enumerate(row, area.left):
            item = ET.SubElement(line, "셀", 주소=absolute(col, area.top + index - 1),
                                 값종류=cell.kind)
            if cell.value is not None:
                item.set("값", cell.value)
            if cell.formula:
                item.attrib.update(수식=cell.formula, 저장결과="없음" if cell.missing else "있음",
                                   참조상태="일부", 참조누락이유="selection_only", 참조포함범위수="0")
    ET.indent(root, space="  ")
    result = ET.tostring(root, encoding="unicode")
    # Also reject invalid XML characters in a local filename.
    ET.fromstring(result)
    return result


def convert(args):
    ext = Path(args.input).suffix.lower()
    area = area_for(args.range) if args.range is not None else None
    if args.page is not None and args.format != "sheets":
        raise ExportError("Use --page only with sheets.")
    if args.format in ("sheets", "headers"):
        if ext not in (".xlsx", ".xlsm") or args.delimiter or args.no_header or args.output is not None:
            raise ExportError("Discovery requires an Excel file and writes JSON to stdout.")
        if args.format == "sheets" and (args.sheet is not None or area):
            raise ExportError("Use sheets without --sheet or --range.")
        if args.format == "headers" and not args.sheet:
            raise ExportError("Use headers with --sheet.")
        return json.dumps(excel(read_input(args.input), args, area), ensure_ascii=False)
    if args.format == "xml" and args.no_header:
        raise ExportError("--no-header applies only to Markdown.")
    if ext in (".xlsx", ".xlsm"):
        if not args.sheet or not area or args.delimiter:
            raise ExportError("Excel requires --sheet and --range. Omit --delimiter.")
        rows, mode = excel(read_input(args.input), args, area)
        count = sum(bool(c.formula) for row in rows for c in row)
        missing = sum(c.missing for row in rows for c in row)
        if count:
            print(f"Saved results only. Freshness unverified. {missing} of {count} formulas "
                  "have no cached result.", file=sys.stderr)
        if args.format == "xml":
            if not count:
                print("No formulas in this selection.", file=sys.stderr)
            return formula_xml(rows, Path(args.input).name, args.sheet, area, mode)
    else:
        if args.format == "xml" or args.sheet or (args.input != "-" and ext not in (".csv", ".tsv")):
            raise ExportError("Use .xlsx or .xlsm, or Markdown from .csv, .tsv or stdin (-).")
        dialect = args.delimiter or {".csv": "csv", ".tsv": "quoted-tsv"}.get(ext, "tsv")
        rows = delimited(read_input(args.input), dialect, area)
        if sum(len(c.value or "") for row in rows for c in row) > MAX_CHARS:
            raise ExportError("Selection exceeds 5 million characters.")
    return markdown(rows, args.no_header)


def main():
    parser = argparse.ArgumentParser(description=__doc__, allow_abbrev=False)
    parser.add_argument("format", choices=("sheets", "headers", "markdown", "xml"))
    parser.add_argument("input", help="Workbook, UTF-8 CSV/TSV, or - for pasted text")
    parser.add_argument("--sheet", help="Exact worksheet name")
    parser.add_argument("--range", help="A1 rectangle within the table, required for Excel export")
    parser.add_argument("--page", type=int, help="Worksheet list page, starting at 1")
    parser.add_argument("--no-header", action="store_true", help="Add numbered column names")
    parser.add_argument("--delimiter", choices=("csv", "tsv", "quoted-tsv"),
                        help="tsv preserves literal quotes (stdin default). CSV and TSV files use quoting by default.")
    parser.add_argument("--output", type=Path, help="New .md or .xml file, otherwise stdout")
    args = parser.parse_args()
    try:
        # Third-party parsing errors and warnings may include private cell contents.
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            data = (convert(args) + "\n").encode("utf-8")
        if len(data) > MAX_OUTPUT:
            raise ExportError("Output exceeds 10 MB. Select a smaller range.")
        if args.output:
            suffix = ".md" if args.format == "markdown" else ".xml"
            if args.output.suffix.lower() != suffix:
                raise ExportError(f"Choose a new {suffix} file.")
            with args.output.open("xb") as stream:
                stream.write(data)
        else:
            sys.stdout.buffer.write(data)
    except ExportError as error:
        parser.error(str(error))
    except FileExistsError:
        parser.error("Output already exists. Choose a new filename.")
    except csv.Error:
        parser.error("Check the delimiter, quoting and CSV field size.")
    except OSError:
        parser.error("Could not read the source or write the destination.")
    except Exception:  # noqa: BLE001 - workbook errors may quote private cell text.
        parser.error("Unable to read the spreadsheet. Check the file format and selection.")


if __name__ == "__main__":
    main()


# MIT License
#
# Copyright (c) 2026 Tabledown contributors
#
# Permission is hereby granted, free of charge, to any person obtaining a copy
# of this software and associated documentation files (the "Software"), to deal
# in the Software without restriction, including without limitation the rights
# to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
# copies of the Software, and to permit persons to whom the Software is
# furnished to do so, subject to the following conditions:
#
# The above copyright notice and this permission notice shall be included in all
# copies or substantial portions of the Software.
#
# THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
# IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
# FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
# AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
# LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
# OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
# SOFTWARE.

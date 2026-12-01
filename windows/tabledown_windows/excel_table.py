"""Read Excel's displayed text and complete merges from a stable selection."""
from __future__ import annotations

from dataclasses import dataclass

from tablemark.converter.formula_export import MAX_SNAPSHOT_READS, MAX_VALUE_CHARACTERS
from tablemark.excel_formula import ExcelFormulaError, _Rect, _rectangle_bounds
from tablemark.excel_table import ExcelTableSelection, excel_table_selection_to_xml
from . import excel_formula as com


@dataclass(frozen=True)
class ExcelTableResult(com.ReadResult[ExcelTableSelection]):
    """Displayed table or a content-free failure code."""


def read_selected_excel_table(*, is_cancelled=None) -> ExcelTableResult:
    return com.read_with_com(ExcelTableResult, _read_table, is_cancelled)


def read_stable_selected_excel_table(*, max_reads=MAX_SNAPSHOT_READS, is_cancelled=None) -> ExcelTableResult:
    return com.stable_read(read_selected_excel_table, ExcelTableResult, max_reads, is_cancelled=is_cancelled)


def _read_table(client, is_cancelled):
    def check_cancelled():
        if is_cancelled is not None and is_cancelled():
            raise com.ReadFailure("clipboard_changed")

    check_cancelled()
    excel, selection = com.active_range(client, empty_area_error=com.MULTIPLE_AREAS)
    identity = com._selection_identity(selection)
    book, sheet, address, count, _, rows, columns, row, column = identity
    com.require(count <= com.MAX_SELECTION_CELLS, com.TOO_LARGE)
    com.require(min(rows, columns) >= 1 and rows * columns == count, com.SELECTION_NOT_RANGE)
    raw_values = com._read_bulk_values(selection, rows, columns, MAX_VALUE_CHARACTERS)
    # Excel returns Null for mixed formats or merges. A uniform unmerged range
    # needs only one Text read, even at the 10,000-cell limit.
    uniform = selection.Text
    has_merges = selection.MergeCells not in (False, 0)
    cells = iter(selection.Cells) if uniform is None or has_merges else None
    rect = _Rect(row, column, row + rows - 1, column + columns - 1)
    values, merges, covered = [], {}, set()
    remaining = MAX_VALUE_CHARACTERS
    for index, (_, kind) in enumerate(raw_values):
        if index % 32 == 0:
            check_cancelled()
        cell = next(cells) if cells is not None else None
        down, across = divmod(index, columns)
        if has_merges and (row + down, column + across) not in covered:
            merge = str(cell.MergeArea.Address)
            bounds = _rectangle_bounds(merge)
            if bounds.row_count * bounds.column_count > 1:
                com.require(rect.contains(bounds), "partial_merge")
                merges[merge] = bounds
                covered.update(bounds.coordinates())
        value = None
        if kind != "blank":
            value = uniform if uniform is not None else cell.Text
            com.require(isinstance(value, str), com.COM_FAILURE)
            if kind != "text" and value and not value.strip("#"):
                raise com.ReadFailure("display_overflow")
            remaining -= len(value)
            com.require(remaining >= 0, com.TOO_MUCH_TEXT)
        values.append(value)
    check_cancelled()
    com.require(com._selection_identity(excel.Selection) == identity, com.SELECTION_CHANGED)
    return ExcelTableSelection(book, sheet, address, rows, columns, tuple(values),
                               tuple(sorted(merges, key=merges.__getitem__)))


def selection_to_xml(selection: ExcelTableSelection, *, fill_blanks: bool) -> str:
    xml = excel_table_selection_to_xml(selection, fill_blanks=fill_blanks)
    if xml is None:
        raise ExcelFormulaError("no_table")
    return xml

"""Read the visible Excel instance through COM on the calling worker thread."""
from __future__ import annotations

import ctypes
from contextlib import suppress
from ctypes import wintypes
from dataclasses import dataclass
from datetime import date
from decimal import Decimal
from functools import partial
from itertools import chain
from typing import Generic, TypeVar

from tablemark.converter.formula_export import (
    MAX_FORMULA_CHARACTERS, MAX_REFERENCE_CELLS, MAX_REFERENCE_RANGES, MAX_SNAPSHOT_READS,
    MAX_VALUE_CHARACTERS, ExcelFormulaReference, ExcelFormulaSelection, ExcelReferenceCell,
    ExcelSelectionCell, _column_name, normalize_excel_number_text,
)
from tablemark.converter.flow_context import MAX_LABEL, point
from tablemark.converter.live_flow import MAX_CHARS, MAX_NODES, CalendarValue, ChangedDuringRead, Reading, enrich

from tablemark.excel_formula import (
    EXCEL_NOT_RUNNING, MULTIPLE_AREAS, NO_FORMULAS, SELECTION_CHANGED, TOO_MUCH_TEXT,
    MAX_SELECTION_CELLS, ExcelFormulaError, _record_issue, _with_references, iter_reference_targets,
)

MAX_REFERENCE_RANGE_CELLS = 2_048
FLOW_LABEL_LIMITS = (48_000, 256)
FLOW_LABEL_BATCH = 1_024
XL_CELL_TYPE_FORMULAS = -4123
XL_CALCULATION_AUTOMATIC, XL_CALCULATION_MANUAL, XL_CALCULATION_SEMIAUTOMATIC = -4105, -4135, 2
XL_CALCULATION_STATE_DONE, XL_CALCULATION_STATE_CALCULATING, XL_CALCULATION_STATE_PENDING = 0, 1, 2

SUCCESS = "success"
SELECTION_NOT_RANGE = "selection_not_range"
TOO_LARGE = "too_large"
COM_FAILURE = "com_failure"
MULTIPLE_INSTANCES = "multiple_instances"
_ERROR_TEXT = {
    2000: "#NULL!", 2007: "#DIV/0!", 2015: "#VALUE!", 2023: "#REF!", 2029: "#NAME?",
    2036: "#NUM!", 2042: "#N/A", 2043: "#GETTING_DATA", 2045: "#SPILL!",
}

Snapshot = TypeVar("Snapshot")


@dataclass(frozen=True)
class ReadResult(Generic[Snapshot]):
    code: str
    selection: Snapshot | None = None

    @property
    def ok(self) -> bool:
        return self.code == SUCCESS and self.selection is not None


@dataclass(frozen=True)
class ExcelFormulaResult(ReadResult[ExcelFormulaSelection]):
    """Formula snapshot or a content-free failure code."""


class ReadFailure(Exception):
    """Only known status codes may cross the COM boundary."""


def require(condition, code):
    if not condition:
        raise ReadFailure(code)


def check_cancelled(is_cancelled):
    if is_cancelled is not None and is_cancelled():
        raise ReadFailure("clipboard_changed")


def _load_com_modules():
    import pythoncom
    from . import excel_dispatch
    return pythoncom, excel_dispatch


def read_with_com(result_type, reader, *args):
    try:
        pythoncom, client = _load_com_modules()
        pythoncom.CoInitialize()
        try:
            return result_type(SUCCESS, reader(client, *args))
        finally:
            with suppress(Exception):
                pythoncom.CoUninitialize()
    except (ReadFailure, ExcelFormulaError) as failure:
        return result_type(str(failure))
    except Exception:
        return result_type(COM_FAILURE)


def stable_read(reader, result_type, max_reads, **options):
    if max_reads < 2:
        raise ValueError("max_reads must be at least 2")
    previous = None
    for _ in range(max_reads):
        result = reader(**options)
        if result.code == SELECTION_CHANGED:
            previous = None
        elif not result.ok or result.selection == previous:
            return result
        else:
            previous = result.selection
    return result_type(SELECTION_CHANGED)


def read_selected_excel_formulas(*, max_cells=MAX_SELECTION_CELLS,
                                max_formula_characters=MAX_FORMULA_CHARACTERS,
                                max_value_characters=MAX_VALUE_CHARACTERS, include_flow=False,
                                is_cancelled=None) -> ExcelFormulaResult:
    return read_with_com(ExcelFormulaResult, _read_formulas, max_cells, max_formula_characters,
                         max_value_characters, include_flow, is_cancelled)


def read_stable_selected_excel_formulas(*, max_cells=MAX_SELECTION_CELLS,
                                       max_formula_characters=MAX_FORMULA_CHARACTERS,
                                       max_value_characters=MAX_VALUE_CHARACTERS,
                                       max_reads=MAX_SNAPSHOT_READS, include_flow=False,
                                       is_cancelled=None) -> ExcelFormulaResult:
    """Trace once with in-read checks. Other formula exports require matching snapshots."""
    options = dict(max_cells=max_cells, max_formula_characters=max_formula_characters,
                   max_value_characters=max_value_characters)
    if is_cancelled is not None:
        options["is_cancelled"] = is_cancelled
    if include_flow:
        return read_selected_excel_formulas(include_flow=True, **options)
    return stable_read(read_selected_excel_formulas, ExcelFormulaResult, max_reads, **options)


def active_range(client, *, empty_area_error=SELECTION_NOT_RANGE):
    pids = _visible_excel_process_ids()
    require(pids, EXCEL_NOT_RUNNING)
    require(len(pids) == 1, MULTIPLE_INSTANCES)
    try:
        excel = client.GetActiveObject("Excel.Application")
    except Exception:
        raise ReadFailure(EXCEL_NOT_RUNNING) from None
    require(_window_process_id(excel.Hwnd) in pids, MULTIPLE_INSTANCES)
    selection = excel.Selection
    try:
        areas = int(selection.Areas.Count)
    except Exception:
        raise ReadFailure(SELECTION_NOT_RANGE) from None
    require(areas == 1, empty_area_error if areas < 1 else MULTIPLE_AREAS)
    return excel, selection


def _range_count(collection):
    try:
        return int(collection.CountLarge)
    except (AttributeError, TypeError, ValueError):
        return int(collection.Count)


def _selection_identity(selection, *, names=None, count=None, areas=None):
    if names is None:
        worksheet = selection.Worksheet
        names = str(worksheet.Parent.Name), str(worksheet.Name)
    return (*names, str(selection.Address),
            _range_count(selection) if count is None else count,
            int(selection.Areas.Count) if areas is None else areas,
            _range_count(selection.Rows), _range_count(selection.Columns),
            int(selection.Row), int(selection.Column))


def _read_formulas(client, max_cells, max_formula_characters, max_value_characters, include_flow=False,
                   is_cancelled=None):
    check_cancelled(is_cancelled)
    excel, selection = active_range(client)
    check_cancelled(is_cancelled)
    count = _range_count(selection)
    require(count <= max_cells, TOO_LARGE)
    # SpecialCells can search the entire used range when invoked on one cell.
    if count == 1:
        has_formula = selection.HasFormula
        if has_formula in (False, 0):
            raise ReadFailure(NO_FORMULAS)
        require(has_formula in (True, -1), COM_FAILURE)
    worksheet = selection.Worksheet
    workbook = worksheet.Parent
    identity = _selection_identity(selection, names=(str(workbook.Name), str(worksheet.Name)), count=count, areas=1)
    book, sheet, address, _, _, rows, columns, row, column = identity
    require(min(rows, columns, row, column) >= 1 and rows * columns == count, COM_FAILURE)
    formulas = {}
    for location, cell in _formula_cells(excel, selection, count, is_cancelled=is_cancelled):
        notations = []
        for modern, name in (("Formula2", "Formula"), ("Formula2R1C1", "FormulaR1C1")):
            text = _formula_value(cell, modern, name)
            require(text is not None or name == "FormulaR1C1", COM_FAILURE)
            _require_formula(cell)
            max_formula_characters -= len(text or "")
            require(max_formula_characters >= 0, TOO_MUCH_TEXT)
            notations.append(text)
        require(location not in formulas, SELECTION_CHANGED)
        formulas[location] = notations
    require(formulas, NO_FORMULAS)
    initial_addresses = sorted(formulas)
    cells = []
    check_cancelled(is_cancelled)
    values = _read_bulk_values(selection, rows, columns, max_value_characters)
    check_cancelled(is_cancelled)
    for location, text, kind in _addressed_values(values, row, column, columns):
        a1, r1c1 = formulas.pop(location, (None, None))
        cells.append(ExcelSelectionCell(location, text, a1, r1c1, value_kind=kind))
    require(not formulas, SELECTION_CHANGED)  # Every formula must be inside the selection.
    snapshot = ExcelFormulaSelection(book, sheet, address, rows, columns, tuple(cells),
                                     _calculation_mode(excel), _calculation_state(excel))
    # COM objects and current values never survive this explicit export.
    inputs = {} if include_flow else None
    snapshot = _enrich_formula_references(workbook, snapshot, max_value_characters=max_value_characters,
                                          fail_on_change=include_flow, inputs=inputs, is_cancelled=is_cancelled)
    if include_flow:
        try:
            snapshot = enrich(snapshot, partial(_fetch_flow, workbook, inputs=inputs, is_cancelled=is_cancelled),
                              read_formats=partial(_flow_formats, workbook, is_cancelled=is_cancelled),
                              label_area_cells=FLOW_LABEL_BATCH, label_limits=FLOW_LABEL_LIMITS)
        except ChangedDuringRead:
            raise ReadFailure(SELECTION_CHANGED) from None
    check_cancelled(is_cancelled)
    current = excel.Selection
    require(_selection_identity(current) == identity, SELECTION_CHANGED)
    topology = _formula_cells(excel, current, count, recheck=True, is_cancelled=is_cancelled)
    require(sorted(location for location, _ in topology) == initial_addresses, SELECTION_CHANGED)
    check_cancelled(is_cancelled)
    return snapshot


def _member(member, key):
    return member(key) if callable(member) else member[key]


def _formula_cells(excel, selection, count, *, recheck=False, is_cancelled=None):
    if count == 1:
        if recheck:
            _require_formula(selection)
        scope = selection
    else:
        try:
            candidates = selection.SpecialCells(XL_CELL_TYPE_FORMULAS)
        except Exception:
            raise ReadFailure(COM_FAILURE if recheck else NO_FORMULAS) from None
        scope = None if candidates is None else excel.Intersect(candidates, selection)
        require(scope is not None, SELECTION_CHANGED if recheck else NO_FORMULAS)
    # Range.Cells alone would enumerate only the first discontiguous area.
    areas = scope.Areas
    for index in range(1, int(areas.Count) + 1):
        check_cancelled(is_cancelled)
        cells = _member(areas.Item, index).Cells
        for offset in range(1, _range_count(cells) + 1):
            if offset % 32 == 0:
                check_cancelled(is_cancelled)
            cell = _member(cells.Item, offset)
            if recheck:
                _require_formula(cell)
            address = str(cell.Address)
            _require_formula(cell)
            yield address, cell


def _require_formula(cell):
    with suppress(Exception):
        if cell.HasFormula in (True, -1):
            return
    raise ReadFailure(SELECTION_CHANGED)


def _formula_value(cell, *properties):
    for name in properties:
        try:
            value = getattr(cell, name)
        except Exception:
            continue
        if value is not None and (text := str(value)):
            return text
    return None


def _read_bulk_values(selection, rows, columns, limit):
    matrix = selection.Value2
    if rows * columns == 1:
        matrix = ((matrix,),)
    require(isinstance(matrix, (tuple, list)) and len(matrix) == rows, SELECTION_CHANGED)
    require(all(isinstance(row, (tuple, list)) and len(row) == columns for row in matrix), SELECTION_CHANGED)
    values = []
    for raw in chain.from_iterable(matrix):
        text, kind = _typed_value(raw)
        limit -= len(text or "")
        require(limit >= 0, TOO_MUCH_TEXT)
        values.append((text, kind))
    return values


def _typed_value(value):
    if value is None:
        return None, "blank"
    if type(value) is bool:
        return str(value), "boolean"
    if type(value) is int:
        if value & 0xFFFF0000 == 0x800A0000:
            return _ERROR_TEXT.get(value & 0xFFFF, "#ERROR"), "error"
        return str(value), "number"
    if type(value) is float or isinstance(value, Decimal):
        return normalize_excel_number_text(str(value)), "number"
    return str(value), "text"


def _value_to_text(value):
    return _typed_value(value)[0]


def _absolute_address(row, column):
    require(min(row, column) >= 1, SELECTION_CHANGED)
    return f"${_column_name(column)}${row}"


def _addressed_values(values, row, column, columns):
    for index, (text, kind) in enumerate(values):
        down, across = divmod(index, columns)
        yield _absolute_address(row + down, column + across), text, kind


def _calculation_property(name, labels, excel):
    try:
        return labels.get(int(getattr(excel, name)), "unknown")
    except Exception:
        return "unknown"


_calculation_mode = partial(_calculation_property, "Calculation", {
    XL_CALCULATION_AUTOMATIC: "automatic", XL_CALCULATION_MANUAL: "manual", XL_CALCULATION_SEMIAUTOMATIC: "semiautomatic",
})
_calculation_state = partial(_calculation_property, "CalculationState", {
    XL_CALCULATION_STATE_DONE: "done", XL_CALCULATION_STATE_CALCULATING: "calculating", XL_CALCULATION_STATE_PENDING: "pending",
})


def _read_reference(workbook, target, limit, inputs=None):
    rows, columns = target.row_count, target.column_count
    sheet = _member(workbook.Worksheets.Item, target.sheet)
    region = _member(sheet.Range, target.address)
    if (_range_count(region) != rows * columns or _range_count(region.Rows) != rows
            or _range_count(region.Columns) != columns or str(region.Address) != target.address):
        raise ReadFailure(SELECTION_CHANGED)
    values = _read_bulk_values(region, rows, columns, limit)
    addressed = _addressed_values(values, int(region.Row), int(region.Column), columns)
    cells = tuple(ExcelReferenceCell(*cell) for cell in addressed)
    if inputs is not None and len(cells) <= MAX_NODES:
        # Save only the exact direct ranges. The graph decides whether a range
        # is eligible before we request any formulas outside the selection.
        inputs[target.sheet.casefold(), target.address] = (sheet, region, values)
    return ExcelFormulaReference(target.sheet, target.address, cells)


def _flow_formats(workbook, areas, *, is_cancelled=None):
    """Only traced numbers are eligible. Mixed ranges have no single NumberFormat."""
    result = {}
    for area in areas:
        check_cancelled(is_cancelled)
        try:
            sheet = _member(workbook.Worksheets.Item, area.sheet)
            region = _member(sheet.Range, area.address)
            require(str(region.Address) == area.address and _range_count(region) == area.size,
                    SELECTION_CHANGED)
            shared = region.NumberFormat
            for index, key in enumerate(area.keys()):
                if index % 32 == 0:
                    check_cancelled(is_cancelled)
                code = shared
                if not isinstance(code, str):
                    location = _absolute_address(*point(key[1]))
                    cell = _member(sheet.Range, location)
                    require(str(cell.Address) == location, SELECTION_CHANGED)
                    code = cell.NumberFormat
                if isinstance(code, str) and 0 < len(code) <= 512:
                    result[key] = code if "%" in code else "General"
        except ReadFailure as exc:
            if str(exc) in (SELECTION_CHANGED, "clipboard_changed"):
                raise
        except Exception:
            # A format read failure must not cause a guessed currency label.
            continue
    return result


def _block_formulas(region, flag, rows, cols):
    """Return formulas for a uniform block. Mixed/text lookalikes need cell checks."""
    if flag in (False, 0):
        return (None,) * (rows * cols)
    if flag not in (True, -1):
        return None
    for name in ("Formula2", "Formula"):
        try:
            matrix = getattr(region, name)
        except Exception:
            continue
        if rows * cols == 1:
            matrix = ((matrix,),)
        if not isinstance(matrix, (tuple, list)) or len(matrix) != rows or not all(
                isinstance(row, (tuple, list)) and len(row) == cols for row in matrix):
            continue
        formulas = tuple(chain.from_iterable(matrix))
        if all(isinstance(f, str) and f.startswith("=") for f in formulas):
            _require_formula(region)
            return formulas
    return None


def _fetch_flow(workbook, areas, *, labels, inputs=None, is_cancelled=None):
    result = {}
    for area in areas:
        check_cancelled(is_cancelled)
        try:
            rows, cols = area.bottom - area.top + 1, area.right - area.left + 1
            source = None if labels or inputs is None else inputs.get((area.sheet.casefold(), area.address))
            if source is not None:
                sheet, region, data = source
                try:
                    flag = region.HasFormula
                except Exception:
                    # A reader without block metadata still gets the independent
                    # overlap check in enrich, including conflicting values.
                    source = None
            if source is None:
                sheet = _member(workbook.Worksheets.Item, area.sheet)
                region = _member(sheet.Range, area.address)
                flag = None if labels else getattr(region, "HasFormula", None)
            require(str(region.Address) == area.address and _range_count(region) == area.size
                    and _range_count(region.Rows) == rows and _range_count(region.Columns) == cols,
                    SELECTION_CHANGED)
            if source is None:
                data = _read_bulk_values(region, rows, cols, MAX_CHARS)
            formulas = None if labels else _block_formulas(region, flag, rows, cols)
            hidden = not labels and getattr(sheet, "Visible", -1) in (0, 2)
            dates = {}
            if labels and any(k == "number" for _, k in data):
                # Value can preserve Excel dates. Never use its currency
                # rounding or formatting for the calculation amounts.
                typed = getattr(region, "Value", None)
                if area.size == 1:
                    typed = ((typed,),)
                if isinstance(typed, (tuple, list)) and len(typed) == rows and all(
                    isinstance(row, (list, tuple)) and len(row) == cols for row in typed
                ):
                    dates = {i: d.strftime("%Y-%m-%d") for i, d in enumerate(chain.from_iterable(typed))
                             if isinstance(d, date)}
            staged = {}
            for i, (key, (value, kind)) in enumerate(zip(area.keys(), data)):
                if i % 32 == 0:
                    check_cancelled(is_cancelled)
                if labels:
                    if kind == "blank":
                        staged[key] = None
                    elif kind == "number" and i in dates:
                        staged[key] = CalendarValue(dates[i], value)
                    else:
                        staged[key] = value if kind == "text" and 0 < len(value) <= MAX_LABEL else False
                    continue
                if formulas is not None:
                    staged[key] = Reading(value, kind, formulas[i], hidden=hidden)
                    continue
                location = _absolute_address(area.top + i // cols, area.left + i % cols)
                cell = region if area.size == 1 else _member(sheet.Range, location)
                require(str(cell.Address) == location, SELECTION_CHANGED)
                flag = cell.HasFormula
                require(flag in (False, 0, True, -1), COM_FAILURE)
                formula = None
                if flag:
                    formula = _formula_value(cell, "Formula2", "Formula")
                    require(formula, COM_FAILURE)
                    _require_formula(cell)
                staged[key] = Reading(value, kind, formula, hidden=hidden)
            result.update(staged)
        except ReadFailure as exc:
            if str(exc) in (SELECTION_CHANGED, "clipboard_changed"):
                raise
        except Exception:
            # A missing worksheet or inaccessible range becomes an explicit gap.
            continue
    return result


def _enrich_formula_references(workbook, selection, *, max_value_characters, fail_on_change=False, inputs=None,
                               is_cancelled=None):
    order, issues, references = {}, {}, {}
    remaining = max_value_characters - sum(len(c.value or "") for c in selection.cells)
    targets = iter_reference_targets(selection, order, issues, max_ranges=MAX_REFERENCE_RANGES,
                                     max_range_cells=MAX_REFERENCE_RANGE_CELLS, max_cells=MAX_REFERENCE_CELLS)
    for target, owners, issue in targets:
        check_cancelled(is_cancelled)
        if issue is None:
            try:
                reference = _read_reference(workbook, target, max_value_characters, inputs)
                used = sum(len(c.value or "") for c in reference.cells)
                if used <= remaining:
                    references[target] = reference
                    remaining -= used
                    continue
                issue = "value_size_limit"
            except ReadFailure as exc:
                if fail_on_change and str(exc) == SELECTION_CHANGED:
                    raise
                issue = "value_size_limit" if str(exc) == TOO_MUCH_TEXT else "read_failed"
            except Exception:
                issue = "read_failed"
        _record_issue(issues, owners, issue)
    return _with_references(selection, order, references, {}, issues)


def _load_user32():
    return getattr(getattr(ctypes, "windll", None), "user32", None)


def _excel_window(user32, handle):
    name = ctypes.create_unicode_buffer(256)
    if user32.GetClassNameW(handle, name, len(name)) <= 0:
        return None
    return name.value.upper() == "XLMAIN"


def _visible_excel_process_ids(user32=None):
    user32 = _load_user32() if user32 is None else user32
    if user32 is None:
        return set()
    pids = set()
    callback = getattr(ctypes, "WINFUNCTYPE", ctypes.CFUNCTYPE)

    @callback(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    def visit(hwnd, _lparam):
        try:
            handle = ctypes.c_void_p(int(hwnd))
            if user32.IsWindowVisible(handle) and _excel_window(user32, handle):
                pid = _window_process_id(hwnd, user32, allow_zero=True)
                if pid:
                    pids.add(pid)
            return True
        except Exception:  # ctypes callbacks cannot propagate Python exceptions.
            return False  # EnumWindows then returns zero.

    if not user32.EnumWindows(visit, 0):
        raise OSError("Unable to enumerate Excel windows")
    return pids


def _window_process_id(hwnd, user32=None, *, allow_zero=False):
    user32 = _load_user32() if user32 is None else user32
    pid = ctypes.c_ulong()
    handle = ctypes.c_void_p(int(hwnd))
    if user32 is None or not user32.GetWindowThreadProcessId(handle, ctypes.byref(pid)) or (not pid.value and not allow_zero):
        raise OSError("Unable to identify Excel window process")
    return pid.value


def excel_window_is_foreground(user32=None) -> bool | None:
    user32 = _load_user32() if user32 is None else user32
    try:
        foreground = user32.GetForegroundWindow()
        if not foreground:
            return False
        root = user32.GetAncestor(ctypes.c_void_p(int(foreground)), 3) or foreground  # GA_ROOTOWNER
        return _excel_window(user32, ctypes.c_void_p(int(root)))
    except Exception:
        return None

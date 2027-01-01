"""Read stable Excel formula snapshots through bounded, synchronous Apple Events."""
from __future__ import annotations

from dataclasses import dataclass, replace
from itertools import product
from textwrap import indent
import re
import sys
from typing import Callable, NamedTuple, Protocol

# Windows also imports the snapshot model.
if sys.platform == "darwin":
    from AppKit import NSRunningApplication, NSWorkspace
    from Foundation import NSAppleScript

from .converter.formula_export import (
    MAX_FORMULA_CHARACTERS, MAX_REFERENCE_CELLS, MAX_REFERENCE_RANGES, MAX_SNAPSHOT_READS,
    MAX_VALUE_CHARACTERS, ExcelFormulaReference, ExcelFormulaSelection, ExcelReferenceCell, ExcelSelectionCell,
    FormulaReferenceTarget, _absolute_range_address, _column_name, _parse_cell_reference,
    analyze_formula_references, normalize_excel_number_text,
)


EXCEL_BUNDLE_ID = "com.microsoft.Excel"
MAX_SELECTION_CELLS = 10_000
MAX_FORMULA_RECTANGLES = 64
# Limit one native range read and the work done between cancellation checks.
MAX_FORMULA_CHUNK_CELLS = 2_048
MAX_REFERENCE_BATCH_RANGES = 16
MAX_REFERENCE_BATCH_CELLS = MAX_FORMULA_CHUNK_CELLS
MAX_FORMULA_READ_BATCH_WORK_CELLS = MAX_FORMULA_CHUNK_CELLS
MAX_FORMULA_READ_BATCH_CHUNKS = 16
MAX_PARALLEL_FLOW_READS = 4
MASK_RESULT_STATUS = "ok_mask_v2"
AREA_RESULT_STATUS = "ok_areas_v2"
REFERENCE_RESULT_STATUS = "ok_references_v1"

EXCEL_NOT_RUNNING = "excel_not_running"
EXCEL_UNREACHABLE = "excel_unreachable"
CONNECTION_FAILED = "connection_failed"
NO_SELECTION = "no_selection"
MULTIPLE_AREAS = "multiple_areas"
TOO_MANY_CELLS = "too_many_cells"
TOO_FRAGMENTED = "too_fragmented"
TOO_MUCH_TEXT = "too_much_text"
NO_FORMULAS = "no_formulas"
SELECTION_CHANGED = "selection_changed"
AUTOMATION_DENIED = "automation_denied"
AUTOMATION_TIMEOUT = "automation_timeout"
EXECUTION_FAILED = "execution_failed"
INVALID_RESPONSE = "invalid_response"
PARTIAL_MERGE = "partial_merge"
DISPLAY_OVERFLOW = "display_overflow"
CANCELLED = "cancelled"
CLIPBOARD_CHANGED = "clipboard_changed"
CANCELLATION_ERROR_CODES = frozenset({CANCELLED, CLIPBOARD_CHANGED})

KNOWN_ERROR_CODES = frozenset({
    EXCEL_NOT_RUNNING, EXCEL_UNREACHABLE, NO_SELECTION, MULTIPLE_AREAS, TOO_MANY_CELLS, TOO_FRAGMENTED,
    TOO_MUCH_TEXT, NO_FORMULAS, SELECTION_CHANGED, AUTOMATION_DENIED, AUTOMATION_TIMEOUT, EXECUTION_FAILED,
    INVALID_RESPONSE, PARTIAL_MERGE, DISPLAY_OVERFLOW, CONNECTION_FAILED, *CANCELLATION_ERROR_CODES,
})


class ExcelFormulaError(RuntimeError):
    """A content-free failure safe to log and map to localized UI text."""

    def __init__(self, code: str):
        self.code = code if code in KNOWN_ERROR_CODES else EXECUTION_FAILED
        super().__init__(self.code)


class _CancellationCheckError(ExcelFormulaError):
    """A failed cancellation check must never degrade to partial references."""


def _check_cancellation(check_cancelled: Callable[[], None] | None) -> None:
    if check_cancelled is None:
        return
    try:
        check_cancelled()
    except ExcelFormulaError as exc:
        if exc.code in CANCELLATION_ERROR_CODES:
            raise
        raise _CancellationCheckError(EXECUTION_FAILED) from None
    except Exception:
        raise _CancellationCheckError(EXECUTION_FAILED) from None


class ExcelFormulaExecutor(Protocol):
    """Small dependency boundary used by unit tests and the native executor."""

    def is_excel_running(self) -> bool: ...

    def run(self, source: str | tuple) -> object: ...


_TELL = f'tell application id "{EXCEL_BUNDLE_ID}"'
_A1 = "row absolute true column absolute true reference style A1"
# The sandbox can see Excel in NSWorkspace but receive procNotFound on
# Apple events. Propagate that error even inside a selection or reference guard.
_AUTOMATION_CODES = {-1743: AUTOMATION_DENIED, -1712: AUTOMATION_TIMEOUT, -600: EXCEL_UNREACHABLE}
_AUTOMATION_ERROR = (
    "if " + " or ".join(f"errorNumber is {number}" for number in _AUTOMATION_CODES)
    + " then error number errorNumber"
)


def _script(handlers, body, preamble=""):
    """Apply Excel's dictionary to handlers; run the main read against the bundle ID."""
    return (f'{preamble}\nusing terms from application "Microsoft Excel"\n{handlers}\n    {_TELL}\n'
            + indent(body.strip(), "        ") + "\n    end tell\nend using terms from")


def _failure(code):
    return f'return {{"error", "{code}"}}'


def _guard(commands, on_error):
    return ("try\n" + indent(commands, "    ") + "\non error number errorNumber\n"
            + indent(_AUTOMATION_ERROR + "\n" + on_error, "    ") + "\nend try")


def _selection_header(*, table=False):
    identity = f"""set workbookName to name of active workbook as text
set sheetName to name of active sheet as text
set selectionAddress to get address selectedRange {_A1}"""
    probe = "set selectedRange to selection\nset selectedAreas to get areas of selectedRange"
    if table:
        # The single area is a pinned object. One external address includes
        # the book, sheet and coordinates, even for an unsaved workbook.
        probe = "set selectedAreas to get areas of selection"
        identity = f"set selectionIdentity to get address selectedRange {_A1} external true"
    bounds = f"if (count of selectedAreas) is not 1 then {_failure(MULTIPLE_AREAS)}\n"
    if table:
        bounds += "set selectedRange to contents of item 1 of selectedAreas\n"
    bounds += f"""set selectedRowCount to count of rows of selectedRange
set selectedColumnCount to count of columns of selectedRange
if selectedRowCount > {MAX_SELECTION_CELLS} or selectedColumnCount > {MAX_SELECTION_CELLS} then {_failure(TOO_MANY_CELLS)}
set selectedCellCount to selectedRowCount * selectedColumnCount
if selectedCellCount > {MAX_SELECTION_CELLS} then {_failure(TOO_MANY_CELLS)}"""
    # Only cap the initial handshake. Large selected ranges and formula batches
    # retain their existing read limits. A timeout says nothing about selection.
    probe = "with timeout of 15 seconds\n" + indent(probe, "    ") + "\nend timeout"
    return (_guard(probe + "\n" + bounds, _failure(NO_SELECTION))
            + "\n" + _guard(identity, _failure(EXECUTION_FAILED)))


_FLATTEN_ITEMS_HANDLER = '''on appendFlattenedItems(rawItem, itemsOut)
    if (class of rawItem) is list then
        repeat with childItemRef in rawItem
            my appendFlattenedItems(contents of childItemRef, itemsOut)
        end repeat
    else
        set end of itemsOut to rawItem
    end if
end appendFlattenedItems

on flatItems(rawValues)
    set itemsOut to {}
    my appendFlattenedItems(rawValues, itemsOut)
    return itemsOut
end flatItems'''


_JOIN_HANDLER = """on joinTexts(itemsIn, joinDelimiter)
    set savedDelimiters to AppleScript's text item delimiters
    try
        set AppleScript's text item delimiters to joinDelimiter
        set joined to itemsIn as text
    on error number errCode
        set AppleScript's text item delimiters to savedDelimiters
        error number errCode
    end try
    set AppleScript's text item delimiters to savedDelimiters
    return joined
end joinTexts"""


_FORMULA_MASK_HELPERS = f'''{_FLATTEN_ITEMS_HANDLER}
on bitMaskText(rawMask)
    set bits to ""
    repeat with flagRef in my flatItems(rawMask)
        set flagValue to contents of flagRef
        if class of flagValue is not boolean then error number -2700
        if flagValue then
            set bits to bits & "1"
        else
            set bits to bits & "0"
        end if
    end repeat
    return bits
end bitMaskText

on compactFormulaMask(targetRange, targetRowCount, targetColumnCount)
    set bits to ""
    {_TELL}
        try
            if (get has formula of targetRange) is true then
                repeat (targetRowCount * targetColumnCount) times
                    set bits to bits & "1"
                end repeat
                return bits
            end if
        on error number errorNumber
            {_AUTOMATION_ERROR}
        end try
        -- Excel reduces arrays over 255 cells to scalars. Tile in row-major order.
        set rowStep to 1
        if targetColumnCount <= 255 then set rowStep to 255 div targetColumnCount
        repeat with r from 0 to (targetRowCount - 1) by rowStep
            set tileRows to rowStep
            if r + tileRows > targetRowCount then set tileRows to targetRowCount - r
            repeat with c from 0 to (targetColumnCount - 1) by 255
                set tileCols to targetColumnCount - c
                if tileCols > 255 then set tileCols to 255
                set originCell to get offset targetRange row offset r column offset c
                set tile to get resize originCell row size tileRows column size tileCols
                set addr to get address tile {_A1}
                set tileBits to my bitMaskText(evaluate name ("ISFORMULA(" & addr & ")"))
                if length of tileBits is not (tileRows * tileCols) then error number -2700
                set bits to bits & tileBits
            end repeat
        end repeat
    end tell
    return bits
end compactFormulaMask

on formulaMask(selectedRange, targetRowCount, targetColumnCount)
    try
        return my compactFormulaMask(selectedRange, targetRowCount, targetColumnCount)
    on error number errorNumber
        {_AUTOMATION_ERROR}
        {_TELL} to set flags to get has formula of every cell of selectedRange
        return my bitMaskText(flags)
    end try
end formulaMask'''

_CALCULATION_MODE = f'''try
    -- A compiled script may stringify an Excel enumeration as an opaque code.
    set calculationMode to calculation
    if calculationMode is calculation automatic then
        set calculationMode to "automatic"
    else if calculationMode is calculation manual then
        set calculationMode to "manual"
    else if calculationMode is calculation semiautomatic then
        set calculationMode to "semiautomatic"
    else
        set calculationMode to "unknown"
    end if
on error number errorNumber
    {_AUTOMATION_ERROR}
    set calculationMode to "unknown"
end try'''

_MASK_BODY = _selection_header() + f'''
{_guard("set bits to my formulaMask(selectedRange, selectedRowCount, selectedColumnCount)", _failure(EXECUTION_FAILED))}
if length of bits is not selectedCellCount then {_failure(EXECUTION_FAILED)}
if bits does not contain "1" then {_failure(NO_FORMULAS)}
{_CALCULATION_MODE}'''
_MASK_RESULT = f'{{"{MASK_RESULT_STATUS}", workbookName, sheetName, selectionAddress, selectedRowCount as text, selectedColumnCount as text, bits, calculationMode}}'
EXCEL_MASK_SCRIPT = _script(_FORMULA_MASK_HELPERS, _MASK_BODY + "\nreturn " + _MASK_RESULT)
EXCEL_FORMULA_SCRIPT = EXCEL_MASK_SCRIPT


_AE_LIST_DESCRIPTOR_TYPE = int.from_bytes(b"list", "big")


def _descriptor_to_python(descriptor):
    """Convert a nested Apple Event list into strings/lists only."""
    item_count = int(descriptor.numberOfItems())
    if item_count:
        return [
            _descriptor_to_python(descriptor.descriptorAtIndex_(index))
            for index in range(1, item_count + 1)
        ]
    # An empty list has no stringValue, just like a missing descriptor.
    if int(descriptor.descriptorType()) == _AE_LIST_DESCRIPTOR_TYPE:
        return []
    value = descriptor.stringValue()
    if value is None:
        raise ExcelFormulaError(INVALID_RESPONSE)
    return str(value)


def _error_number(error_info) -> int | None:
    """Read only the numeric AppleScript error; messages may contain user data."""
    try:
        return int(error_info.get("NSAppleScriptErrorNumber") or error_info.get("OSAScriptErrorNumberKey"))
    except (AttributeError, TypeError, ValueError):
        return None


def excel_is_frontmost() -> bool | None:
    """Read public workspace state without requesting Automation permission."""
    try:
        application = NSWorkspace.sharedWorkspace().frontmostApplication()
        return application is not None and application.bundleIdentifier() == EXCEL_BUNDLE_ID
    except Exception:  # noqa: BLE001 - an unreadable state must not break the action
        return None


class NSAppleScriptExecutor:
    """Native executor backed by ``NSAppleScript`` and running-app lookup."""

    supports_indexed_requests = True
    _built_in_reader = None

    @classmethod
    def prepare_builtin(cls):
        """Load the fixed formula reader on the main thread, without contacting Excel."""
        if cls._built_in_reader is None:
            from .excel_reader import bundled_reader
            cls._built_in_reader = bundled_reader()

    def run_indexed(self, request):
        # Never load a personal script or interpolate workbook data into code.
        from .excel_attachment import _event
        from .excel_reader import bundled_reader, reader_source

        if request[0] == "table":
            # This read can run on a worker. Its script belongs to that thread alone.
            script = bundled_reader()
            if script is None:
                from .excel_table import EXCEL_TABLE_SCRIPT
                return self.run(EXCEL_TABLE_SCRIPT)
        else:
            NSAppleScriptExecutor.prepare_builtin()
            script = NSAppleScriptExecutor._built_in_reader
            if script is None:
                script = NSAppleScript.alloc().initWithSource_(reader_source())
                ok, error = script.compileAndReturnError_(None)
                if not ok or error is not None:
                    raise ExcelFormulaError(_AUTOMATION_CODES.get(_error_number(error), EXECUTION_FAILED))
                NSAppleScriptExecutor._built_in_reader = script
        result, error = script.executeAppleEvent_error_(_event(request), None)
        if error is not None:
            raise ExcelFormulaError(_AUTOMATION_CODES.get(_error_number(error), EXECUTION_FAILED))
        _require(result is not None)
        payload = _descriptor_to_python(result)
        _raise_error_payload(payload)
        return payload

    def is_excel_running(self) -> bool:
        if NSRunningApplication.runningApplicationsWithBundleIdentifier_(EXCEL_BUNDLE_ID):
            return True
        # Bundle lookup occasionally misses a live process during hotkey activation.
        return any(
            application.bundleIdentifier() == EXCEL_BUNDLE_ID
            and not application.isTerminated()
            for application in NSWorkspace.sharedWorkspace().runningApplications()
        )

    def run(self, source: str) -> object:
        script = NSAppleScript.alloc().initWithSource_(source)
        descriptor, error_info = script.executeAndReturnError_(None)
        if error_info is not None:
            raise ExcelFormulaError(_AUTOMATION_CODES.get(_error_number(error_info), EXECUTION_FAILED))
        if descriptor is None:
            raise ExcelFormulaError(INVALID_RESPONSE)
        return _descriptor_to_python(descriptor)


def _excel_executor():
    """Pin the user's chosen input for the entire copy, including both samples."""
    direct = NSAppleScriptExecutor()
    if sys.platform == "darwin":
        from .excel_attachment import configured_reader
        return configured_reader(direct)
    return direct


def _require(condition, code=INVALID_RESPONSE):
    if not condition:
        raise ExcelFormulaError(code)


def _sequence(value, size=None):
    _require(isinstance(value, (tuple, list)) and (size is None or len(value) == size))
    return value


def _raise_error_payload(payload):
    _require(_sequence(payload))
    if payload[0] == "error":
        _require(len(payload) == 2 and isinstance(payload[1], str))
        raise ExcelFormulaError(payload[1])


def _response(payload, status, *sizes):
    _raise_error_payload(payload)
    _require(len(payload) in sizes and payload[0] == status)
    return payload


def _positive_int(value):
    _require(isinstance(value, str) and value.isascii() and value.isdigit())
    parsed = int(value)
    _require(parsed > 0)
    return parsed


def _cell_address(row, column):
    return f"${_column_name(column)}${row}"


def _absolute_address(start_row, start_column, end_row, end_column):
    _require(1 <= start_column <= 16_384 and 1 <= end_column <= 16_384)
    return _absolute_range_address(start_row, start_column, end_row, end_column)


class _Rect(NamedTuple):
    start_row: int
    start_column: int
    end_row: int
    end_column: int

    @property
    def address(self):
        return _absolute_address(*self)

    @property
    def row_count(self):
        return self.end_row - self.start_row + 1

    @property
    def column_count(self):
        return self.end_column - self.start_column + 1

    def coordinates(self):
        return product(range(self.start_row, self.end_row + 1), range(self.start_column, self.end_column + 1))

    def contains(self, other):
        return (self.start_row <= other.start_row <= other.end_row <= self.end_row
                and self.start_column <= other.start_column <= other.end_column <= self.end_column)

    def tiles(self):
        width = min(self.column_count, MAX_FORMULA_CHUNK_CELLS)
        height = MAX_FORMULA_CHUNK_CELLS // width
        for row in range(self.start_row, self.end_row + 1, height):
            for col in range(self.start_column, self.end_column + 1, width):
                yield _Rect(row, col, min(row + height - 1, self.end_row), min(col + width - 1, self.end_column))


def _rectangle_bounds(address):
    _require(isinstance(address, str))
    cell = r"\$[A-Z]{1,3}\$[1-9][0-9]{0,6}"
    _require(re.fullmatch(f"{cell}(?::{cell})?", address))
    try:
        corners = [_parse_cell_reference(part) for part in address.split(":")]
    except ValueError:
        raise ExcelFormulaError(INVALID_RESPONSE) from None
    rect = _Rect(*corners[0], *corners[-1])
    _require(rect.row_count > 0 and rect.column_count > 0)
    return rect


def _sized_range(address, rows, columns):
    rect = _rectangle_bounds(address)
    _require((rect.row_count, rect.column_count) == (_positive_int(rows), _positive_int(columns)))
    return rect


def _external_address(identity):
    """Split Excel's quoted [workbook]sheet!$A$1 reference, preserving literal ! and '."""
    _require(isinstance(identity, str) and "\x00" not in identity)
    name, sep, address = identity.rpartition("!")
    _require(sep and address)
    if name.startswith("'") and name.endswith("'"):
        name = name[1:-1].replace("''", "'")
    # A workbook filename can contain brackets. Excel sheet names cannot.
    book, close, sheet = name.rpartition("]")
    _require(close and book.startswith("[") and book[1:] and sheet and "[" not in sheet)
    return book[1:], sheet, address


def _selection_range(payload):
    _require(all(isinstance(value, str) and value for value in payload[1:3]))
    rect = _sized_range(*payload[3:6])
    _require(rect.row_count * rect.column_count <= MAX_SELECTION_CELLS)
    return rect


@dataclass(frozen=True)
class _FormulaReadPlan:
    workbook: str
    sheet: str
    address: str
    row_count: int
    column_count: int
    mask: tuple[bool, ...]
    value_chunks: tuple[_Rect, ...]
    chunks: tuple[_Rect, ...]
    calculation_mode: str


@dataclass(frozen=True)
class _ReferenceRequest:
    owner_addresses: tuple[str, ...]
    target: FormulaReferenceTarget

    @property
    def owner_address(self):
        return self.owner_addresses[0]


def _formula_rectangles(bits, rect):
    """Extend identical runs of formula cells across consecutive rows."""
    active = {}
    completed = []
    for offset in range(rect.row_count + 1):
        row = rect.start_row + offset
        start = offset * rect.column_count
        runs = {(rect.start_column + m.start(), rect.start_column + m.end() - 1)
                for m in re.finditer("1+", bits[start:start + rect.column_count])}
        for left, right in active.keys() - runs:
            completed.append(_Rect(active.pop((left, right)), left, row - 1, right))
        for run in runs:
            active.setdefault(run, row)
    return sorted(completed)


def _parse_mask_result(payload):
    _response(payload, MASK_RESULT_STATUS, 7, 8)
    rect = _selection_range(payload)
    count = rect.row_count * rect.column_count
    bits = payload[6]
    if not isinstance(bits, str) or not re.fullmatch("[01]+", bits):
        flags = [bits] if isinstance(bits, str) else _sequence(bits)
        _require(len(flags) == count and all(flag in ("true", "false") for flag in flags))
        bits = "".join("1" if flag == "true" else "0" for flag in flags)
    _require(len(bits) == count)
    rectangles = _formula_rectangles(bits, rect)
    _require(rectangles, NO_FORMULAS)
    _require(len(rectangles) <= MAX_FORMULA_RECTANGLES, TOO_FRAGMENTED)
    mode = payload[7] if len(payload) == 8 else None
    if isinstance(mode, str):
        mode = mode.strip().lower().removeprefix("calculation ")
    if mode not in ("automatic", "manual", "semiautomatic"):
        mode = "unknown"
    return _FormulaReadPlan(*payload[1:4], rect.row_count, rect.column_count,
                            tuple(bit == "1" for bit in bits), tuple(rect.tiles()),
                            tuple(tile for area in rectangles for tile in area.tiles()), mode)


def _codepoint_expression(value: str) -> str:
    """Return an injection-safe AppleScript expression for arbitrary text."""
    return "string id {" + ", ".join(str(ord(character)) for character in value) + "}"


def _chunk_literal(chunk: _Rect) -> str:
    # Address is generated from validated integers, never from workbook text.
    return f'{{"{chunk.address}", "{chunk.row_count}", "{chunk.column_count}"}}'


def _formula_read_batches(plan):
    work_cells = plan.row_count * plan.column_count + 2 * sum(plan.mask)
    chunk_count = len(plan.value_chunks) + len(plan.chunks)
    if work_cells <= MAX_FORMULA_READ_BATCH_WORK_CELLS and chunk_count <= MAX_FORMULA_READ_BATCH_CHUNKS:
        return ((plan.value_chunks, plan.chunks),)
    return (*(((chunk,), ()) for chunk in plan.value_chunks), *(((), (chunk,)) for chunk in plan.chunks))


# Excel for Mac can resolve "every cell of targetRange" and a detached
# "get cell" relative to the *active* sheet, even when targetRange belongs to
# another sheet. Keep the full object specifier through each ambiguous read.
_REFERENCE_VALUE_READS = f'''on taggedReferenceValues(targetRange, expectedCellCount)
    {_TELL} to set rawValue to get value2 of targetRange
    set flatRawValues to my flatItems(rawValue)
    if (count of flatRawValues) is not expectedCellCount then error number -2700
    set flatFormulaFlags to {{}}
    set ambiguousIndexes to {{}}
    repeat with i from 1 to expectedCellCount
        set v to contents of item i of flatRawValues
        if v is missing value or ((class of v) is text and v is "") then set end of ambiguousIndexes to i
    end repeat
    -- COUNTA counts errors and formula results of "". When every occupied
    -- cell is already visible in Value2, a large sparse range needs no per-cell events.
    if (count of ambiguousIndexes) > 16 then
        try
            {_TELL}
                set fullAddress to get address targetRange {_A1} external true
                set occupiedCount to evaluate name ("COUNTA(" & fullAddress & ")")
            end tell
            if (class of occupiedCount) is integer or (class of occupiedCount) is real then
                if occupiedCount + (count of ambiguousIndexes) is expectedCellCount then set ambiguousIndexes to {{}}
            end if
        on error number errorNumber
            {_AUTOMATION_ERROR}
        end try
    end if
    if ambiguousIndexes is not {{}} then
        repeat expectedCellCount times
            set end of flatFormulaFlags to false
        end repeat
        repeat with idx in ambiguousIndexes
            set i to contents of idx
            {_TELL}
                if expectedCellCount is 1 then
                    set rawFormulaFlag to get has formula of targetRange
                else
                    set rawFormulaFlag to get has formula of cell i of targetRange
                    set item i of flatRawValues to get value2 of cell i of targetRange
                end if
            end tell
            set item i of flatFormulaFlags to rawFormulaFlag
        end repeat
    end if'''


_SELECTED_VALUE_READS = f'''on individualValues(targetRange, expectedCellCount)
    {_TELL} to set rawValues to get value2 of every cell of targetRange
    set itemsOut to my flatItems(rawValues)
    if count of itemsOut is not expectedCellCount then error number -2700
    return itemsOut
end individualValues

on taggedRangeValues(targetRange, expectedCellCount)
    {_TELL} to set rawValue to get value2 of targetRange
    set flatRawValues to my flatItems(rawValue)
    if count of flatRawValues is not expectedCellCount then set flatRawValues to my individualValues(targetRange, expectedCellCount)
    set flatFormulaFlags to {{}}
    repeat with valueRef in flatRawValues
        set v to contents of valueRef
        if v is missing value or ((class of v) is text and v is "") then
            {_TELL}
                if expectedCellCount is 1 then
                    set rawFormulaFlag to get has formula of targetRange
                else
                    set rawFormulaFlag to get has formula of every cell of targetRange
                end if
            end tell
            set flatFormulaFlags to my flatItems(rawFormulaFlag)
            if (count of flatFormulaFlags) is not expectedCellCount then error number -2700
            exit repeat
        end if
    end repeat
    -- Range Value2 can encode an error as "". Only ambiguous formula results need cell values.
    repeat with i from 1 to count of flatFormulaFlags
        set v to contents of item i of flatRawValues
        if (contents of item i of flatFormulaFlags) is true and (class of v) is text and v is "" then
            set flatRawValues to my individualValues(targetRange, expectedCellCount)
            exit repeat
        end if
    end repeat'''


def _tagged_value_handlers(*, reference):
    external = " external true" if reference else ""
    error_handler = "excelReferenceErrorText" if reference else "excelErrorText"
    value_handler = "taggedReferenceValues" if reference else "taggedRangeValues"
    reads = _REFERENCE_VALUE_READS if reference else _SELECTED_VALUE_READS
    return f'''on {error_handler}(targetRange, cellIndex)
    try
        {_TELL}
            set targetAddress to get address of cell cellIndex of targetRange {_A1}{external}
            set errorCode to (evaluate name ("ERROR.TYPE(" & targetAddress & ")")) as integer
        end tell
        if errorCode >= 1 and errorCode <= 8 then return item errorCode of {{"#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA"}}
    on error number errorNumber
        {_AUTOMATION_ERROR}
    end try
    return "#ERROR"
end {error_handler}

on errorFlagsForBlanks(targetRange, expectedCellCount)
    -- Value2 may return the same empty string for a blank and a literal
    -- error inside a block. Use the qualified Excel address on other sheets.
    {_TELL}
        set testAddress to get address targetRange {_A1}{external}
        if expectedCellCount <= 255 then
            set flags to my flatItems(evaluate name ("ISERROR(" & testAddress & ")"))
            if (count of flags) is expectedCellCount then return flags
        else
            set errorTotal to evaluate name ("SUMPRODUCT(--ISERROR(" & testAddress & "))")
            if errorTotal is 0 then return {{}}
        end if
    end tell
    -- Excel sometimes reduces an array result to one scalar. Never apply
    -- that single response to every cell.
    return missing value
end errorFlagsForBlanks

on isConstantError(targetRange, cellIndex, errorFlags)
    if errorFlags is missing value then
        {_TELL}
            set testAddress to get address of cell cellIndex of targetRange {_A1}{external}
            set errorFlag to evaluate name ("ISERROR(" & testAddress & ")")
        end tell
    else if errorFlags is {{}} then
        return false
    else
        set errorFlag to contents of item cellIndex of errorFlags
    end if
    if (class of errorFlag) is not boolean then error number -2700
    return errorFlag
end isConstantError

{reads}
    set taggedValues to {{}}
    set errorFlags to {{}}
    set checkedErrors to false
    repeat with i from 1 to expectedCellCount
        set rawValue to contents of item i of flatRawValues
        set isFormulaCell to false
        if flatFormulaFlags is not {{}} then set isFormulaCell to contents of item i of flatFormulaFlags
        if isFormulaCell is not true and isFormulaCell is not false then error number -2700
        if isFormulaCell is false and (rawValue is missing value or ((class of rawValue) is text and rawValue is "")) then
            if not checkedErrors and flatFormulaFlags is not {{}} then
                set errorFlags to my errorFlagsForBlanks(targetRange, expectedCellCount)
                set checkedErrors to true
            end if
            if my isConstantError(targetRange, i, errorFlags) then
                set end of taggedValues to {{"error", my {error_handler}(targetRange, i)}}
            else
                set end of taggedValues to {{"blank", ""}}
            end if
        else
            try
                if rawValue is missing value then error number -2700
                if (class of rawValue) is integer or (class of rawValue) is real then
                    set end of taggedValues to {{"number", rawValue}}
                else if (class of rawValue) is boolean then
                    set end of taggedValues to {{"boolean", rawValue as text}}
                else
                    set end of taggedValues to {{"text", rawValue as text}}
                end if
            on error
                set end of taggedValues to {{"error", my {error_handler}(targetRange, i)}}
            end try
        end if
    end repeat
    return taggedValues
end {value_handler}

on valueSize(taggedValues)
    set n to 0
    repeat with pair in taggedValues
        set n to n + (length of ((item 2 of pair) as text))
    end repeat
    return n
end valueSize'''


def _expected_identity(plan):
    return f'''set expectedWorkbookName to {_codepoint_expression(plan.workbook)}
set expectedSheetName to {_codepoint_expression(plan.sheet)}
set expectedSelectionAddress to "{plan.address}"'''


def _verify_selection(plan=None, *, before=False, reference=False, request=False):
    """Pin objects before the read and compare active identity again after it."""
    fail = _failure(SELECTION_CHANGED)
    if before:
        commands = """set selectedWorkbook to active workbook
set selectedSheet to active sheet
set selectedRange to selection
set currentWorkbookName to name of selectedWorkbook as text
set currentSheetName to name of selectedSheet as text"""
        target = "selectedRange"
    else:
        commands = "set currentWorkbookName to name of active workbook as text\nset currentSheetName to name of active sheet as text"
        target = "selection" if reference else "currentRange"
        if not reference:
            commands += "\nset currentRange to selection"
    if not reference:
        commands += f"\nset currentAreas to get areas of {target}\nif (count of currentAreas) is not 1 then {fail}"
    workbook, sheet, address = (("expectedWorkbookName", "expectedSheetName", "expectedSelectionAddress") if plan or request
                                else ("workbookName", "sheetName", "selectionAddress"))
    commands += f'''
set currentAddress to get address {target} {_A1}
if currentWorkbookName is not {workbook} or currentSheetName is not {sheet} or currentAddress is not {address} then {fail}'''
    if not reference:
        rows, cols = (plan.row_count, plan.column_count) if plan else ("selectedRowCount", "selectedColumnCount")
        if request:
            rows, cols = "reqRows", "reqCols"
        commands += f'''
if (count of rows of {target}) is not {rows} then {fail}
if (count of columns of {target}) is not {cols} then {fail}'''
        if request:
            commands += f"\nif (my formulaMask({target}, {rows}, {cols})) is not expectedMaskText then {fail}"
        elif plan:
            commands += f"\nif not (my formulaTopologyMatches({target}, {rows}, {cols}, expectedFormulaCount, countExpressions, expectedMaskText)) then {fail}"
    on_error = fail if plan or request else f"if readFailed then {_failure(EXECUTION_FAILED)}\n{fail}"
    return _guard(commands, on_error)


_TOPOLOGY_HANDLER = f'''on formulaTopologyMatches(targetRange, targetRowCount, targetColumnCount, expectedCount, countExpressions, expectedBits)
    try
        {_TELL}
            set addr to get address targetRange {_A1}
            set selectedCount to evaluate name ("SUMPRODUCT(--ISFORMULA(" & addr & "))")
            set plannedCount to 0
            repeat with expressionRef in countExpressions
                set plannedCount to plannedCount + (evaluate name (contents of expressionRef))
            end repeat
        end tell
        return selectedCount is expectedCount and plannedCount is expectedCount
    on error number errorNumber
        {_AUTOMATION_ERROR}
        return (my formulaMask(targetRange, targetRowCount, targetColumnCount)) is expectedBits
    end try
end formulaTopologyMatches'''


def _count_expressions(chunks):
    # Keep each expression below Excel Evaluate's legacy 255-character limit.
    groups = []
    expression = ""
    for chunk in chunks:
        term = f"SUMPRODUCT(--ISFORMULA({chunk.address}))"
        if expression and len(expression) + 1 + len(term) > 200:
            groups.append(expression)
            expression = ""
        expression = "+".join(filter(None, (expression, term)))
    return ", ".join(f'"{group}"' for group in [*groups, expression])


def _area_loop(name, chunks, commands):
    specs = (name + "Boxes" if chunks is None
             else "{" + ", ".join(_chunk_literal(chunk) for chunk in chunks) + "}")
    # Coerce the list's address to text before passing it back to Excel.
    source = f"""set {name}AreaAddress to item 1 of spec as text
set expectedRows to item 2 of spec as integer
set expectedColumns to item 3 of spec as integer
set {name}Area to range {name}AreaAddress of selectedSheet
if (count of rows of {name}Area) is not expectedRows then {_failure(SELECTION_CHANGED)}
if (count of columns of {name}Area) is not expectedColumns then {_failure(SELECTION_CHANGED)}"""
    if name == "value":
        source += "\nset taggedValues to my taggedRangeValues(valueArea, expectedRows * expectedColumns)"
    source = _guard(source, _failure(EXECUTION_FAILED if name == "value" else SELECTION_CHANGED))
    return f"set {name}AreaPayloads to {{}}\nrepeat with spec in {specs}\n" + indent(source + "\n" + commands, "    ") + "\nend repeat"


def _formula_property(variable, modern, legacy, fallback):
    return _guard(f"set {variable} to get «class {modern}» of formulaArea",
                  _guard(f"set {variable} to get {legacy} of formulaArea", fallback))


def _initial_count(count, limit):
    _require(type(count) is int and 0 <= count <= limit)
    return count


def _area_commands():
    value_read = f'''set valueCharacterCount to valueCharacterCount + (my valueSize(taggedValues))
if valueCharacterCount > {MAX_VALUE_CHARACTERS} then {_failure(TOO_MUCH_TEXT)}
set end of valueAreaPayloads to {{valueAreaAddress, expectedRows as text, expectedColumns as text, taggedValues}}'''
    get_a1 = _formula_property("a1Values", "2122", "formula", _failure(EXECUTION_FAILED))
    get_r1c1 = _formula_property("rcValues", "F2rc", "formula r1c1", 'set rcState to "missing"\nset rcValues to ""')
    formula_read = f'''{get_a1}
set rcState to "present"
{get_r1c1}
try
    set formulaCharacterCount to formulaCharacterCount + (length of (my joinTexts(a1Values, ""))) + (length of (my joinTexts(rcValues, "")))
on error
    {_failure(EXECUTION_FAILED)}
end try
if formulaCharacterCount > {MAX_FORMULA_CHARACTERS} then {_failure(TOO_MUCH_TEXT)}
set end of formulaAreaPayloads to {{formulaAreaAddress, expectedRows as text, expectedColumns as text, a1Values, rcState, rcValues}}'''
    return value_read, formula_read


def _build_formula_read_script(plan, *, value_chunks=None, formula_chunks=None, initial_value_characters=0,
                               initial_formula_characters=0, include_character_counts=False):
    fields = ", valueCharacterCount as text, formulaCharacterCount as text" if include_character_counts else ""
    value_read, formula_read = _area_commands()
    handlers = "\n".join((_FORMULA_MASK_HELPERS, _tagged_value_handlers(reference=False), _TOPOLOGY_HANDLER, _JOIN_HANDLER))
    return _script(handlers, f'''set expectedMaskText to "{"".join("1" if flag else "0" for flag in plan.mask)}"
set expectedFormulaCount to {sum(plan.mask)}
set countExpressions to {{{_count_expressions(plan.chunks)}}}
{_verify_selection(plan, before=True)}
set valueCharacterCount to {_initial_count(initial_value_characters, MAX_VALUE_CHARACTERS)}
{_area_loop("value", plan.value_chunks if value_chunks is None else value_chunks, value_read)}
set formulaCharacterCount to {_initial_count(initial_formula_characters, MAX_FORMULA_CHARACTERS)}
{_area_loop("formula", plan.chunks if formula_chunks is None else formula_chunks, formula_read)}
{_verify_selection(plan)}
return {{"{AREA_RESULT_STATUS}", expectedWorkbookName, expectedSheetName, expectedSelectionAddress, "{plan.row_count}", "{plan.column_count}", valueAreaPayloads, formulaAreaPayloads{fields}}}''', _expected_identity(plan))


def _record_issue(issues, owners, issue):
    for owner in owners:
        previous = issues.get(owner, ())
        if issue not in previous:
            issues[owner] = (*previous, issue)


def iter_reference_targets(selection, order, issues, *, max_ranges, max_range_cells, max_cells):
    """Yield each target, all its owners, and any budget issue in first-seen order.

    Fill the two per-owner maps before the first yield. Accepted targets consume
    their range/cell budgets once, including targets whose native reads fail.
    """
    owners_by_target = {}
    for cell in selection.cells:
        if cell.formula_a1 is None:
            continue
        targets, issues[cell.address] = analyze_formula_references(cell.formula_a1, selection.sheet)
        order[cell.address] = targets
        for target in targets:
            owners_by_target.setdefault(target, {})[cell.address] = None

    for target, owners in owners_by_target.items():
        size = target.row_count * target.column_count
        if max_ranges < 1:
            issue = "range_count_limit"
        elif size > max_range_cells:
            issue = "range_size_limit"
        elif size > max_cells:
            issue = "cell_count_limit"
        else:
            issue = None
            max_ranges -= 1
            max_cells -= size
        yield target, tuple(owners), issue


def _reference_read_plan(selection, order=None):
    requests, issues = [], {}
    plan = iter_reference_targets(selection, {} if order is None else order, issues,
                                  max_ranges=MAX_REFERENCE_RANGES, max_range_cells=MAX_FORMULA_CHUNK_CELLS,
                                  max_cells=MAX_REFERENCE_CELLS)
    for target, owners, issue in plan:
        if issue:
            _record_issue(issues, owners, issue)
        else:
            requests.append(_ReferenceRequest(owners, target))
    return tuple(requests), {owner: not errors for owner, errors in issues.items()}, issues


def _reference_requests(selection):
    requests, completeness, _ = _reference_read_plan(selection)
    return requests, completeness


def _reference_request_literal(request: _ReferenceRequest) -> str:
    target = request.target
    return (
        f'{{"{request.owner_address}", {_codepoint_expression(target.sheet)}, '
        f'"{target.address}", "{target.row_count}", "{target.column_count}"}}'
    )


def _reference_batches(requests):
    """Partition the already globally bounded plan without reordering targets."""
    batches: list[tuple[_ReferenceRequest, ...]] = []
    current: list[_ReferenceRequest] = []
    cells = 0
    for request in requests:
        target_cells = request.target.row_count * request.target.column_count
        _require(target_cells <= MAX_REFERENCE_BATCH_CELLS)
        if current and (len(current) >= MAX_REFERENCE_BATCH_RANGES or cells + target_cells > MAX_REFERENCE_BATCH_CELLS):
            batches.append(tuple(current))
            current = []
            cells = 0
        current.append(request)
        cells += target_cells
    if current:
        batches.append(tuple(current))
    return tuple(batches)


_REFERENCE_LOOP = f'''set referencePayloads to {{}}
repeat with spec in referenceSpecs
    set ownerAddress to item 1 of spec as text
    set sheetName to item 2 of spec as text
    set referenceAddress to item 3 of spec as text
    set expectedRows to item 4 of spec as integer
    set expectedColumns to item 5 of spec as integer
    set identityFields to {{ownerAddress, sheetName, referenceAddress}}
    try
        set referenceSheet to a reference to worksheet sheetName of selectedWorkbook
        set referenceRange to a reference to range referenceAddress of referenceSheet
        set actualAddress to get address referenceRange {_A1}
        if actualAddress is not referenceAddress then error number -2700
        set taggedValues to my taggedReferenceValues(referenceRange, expectedRows * expectedColumns)
        set candidateSize to referenceValueCharacters + (my valueSize(taggedValues))
        if candidateSize > {MAX_VALUE_CHARACTERS} then
            set end of referencePayloads to {{"too_large"}} & identityFields
        else
            set referenceValueCharacters to candidateSize
            set end of referencePayloads to {{"ok"}} & identityFields & {{expectedRows as text, expectedColumns as text, taggedValues}}
        end if
    on error number errorNumber
        {_AUTOMATION_ERROR}
        set end of referencePayloads to {{"unresolved"}} & identityFields
    end try
end repeat'''


def _build_reference_read_script(plan, requests, *, initial_reference_characters=0, include_character_count=False):
    fields = ", referenceValueCharacters as text" if include_character_count else ""
    specs = ", ".join(_reference_request_literal(request) for request in requests)
    handlers = _FLATTEN_ITEMS_HANDLER + "\n" + _tagged_value_handlers(reference=True)
    # Decode workbook-controlled strings using AppleScript's string class outside Excel terminology.
    preamble = _expected_identity(plan) + f"\nset referenceSpecs to {{{specs}}}"
    return _script(handlers, f'''{_verify_selection(plan, before=True, reference=True)}
set referenceValueCharacters to {_initial_count(initial_reference_characters, MAX_VALUE_CHARACTERS)}
{_REFERENCE_LOOP}
{_verify_selection(plan, reference=True)}
return {{"{REFERENCE_RESULT_STATUS}", expectedWorkbookName, expectedSheetName, expectedSelectionAddress, referencePayloads{fields}}}''', preamble)


def _match_identity(payload, selection):
    _require(tuple(payload[1:4]) == (selection.workbook, selection.sheet, selection.address), SELECTION_CHANGED)


def _tagged_values(raw, size):
    for pair in _sequence(raw, size):
        kind, text = _sequence(pair, 2)
        _require(isinstance(text, str))
        if kind == "blank":
            _require(text == "")
            text = None
        elif kind == "number":
            text = normalize_excel_number_text(text)
        elif kind == "value":  # Older untyped payload.
            kind = None
        else:
            _require(kind in ("text", "boolean", "error"))
        yield text, kind


def _with_references(selection, order, references, completeness, issues):
    def enrich(cell):
        if cell.formula_a1 is None:
            return cell
        targets = order.get(cell.address, ())
        return replace(cell, references=tuple(references[t] for t in targets if t in references),
                       references_complete=completeness.get(cell.address, True) and not issues.get(cell.address),
                       reference_issues=tuple(issues.get(cell.address, ())))
    return replace(selection, cells=tuple(map(enrich, selection.cells)))


def _parse_reference_result(payload, selection, requests, completeness, issues, order=None):
    _response(payload, REFERENCE_RESULT_STATUS, 5)
    _match_identity(payload, selection)
    issues = dict(issues)
    references = {}
    characters = sum(len(cell.value or "") for cell in selection.cells)
    for entry, request in zip(_sequence(payload[4], len(requests)), requests):
        target = request.target
        _require(_sequence(entry) and tuple(entry[1:4]) == (request.owner_address, target.sheet, target.address))
        if entry[0] in ("too_large", "unresolved"):
            _sequence(entry, 4)
            issue = "value_size_limit" if entry[0] == "too_large" else "read_failed"
            _record_issue(issues, request.owner_addresses, issue)
            continue
        _sequence(entry, 7)
        _require(entry[0] == "ok" and (_positive_int(entry[4]), _positive_int(entry[5])) ==
                 (target.row_count, target.column_count))
        rect = _rectangle_bounds(target.address)
        values = list(_tagged_values(entry[6], target.row_count * target.column_count))
        size = sum(len(text or "") for text, _ in values)
        if characters + size > MAX_VALUE_CHARACTERS:
            _record_issue(issues, request.owner_addresses, "value_size_limit")
            continue
        characters += size
        cells = tuple(ExcelReferenceCell(_cell_address(*point), text, kind)
                      for point, (text, kind) in zip(rect.coordinates(), values, strict=True))
        references[target] = ExcelFormulaReference(target.sheet, target.address, cells)
    if order is None:
        order = {cell.address: analyze_formula_references(cell.formula_a1, selection.sheet)[0]
                 for cell in selection.cells if cell.formula_a1 is not None}
    return _with_references(selection, order, references, completeness, issues)


def _formula_matrix(raw, rect, allow_empty):
    if isinstance(raw, str):
        raw = [raw]
    _sequence(raw)
    if len(raw) == rect.row_count and all(isinstance(row, (list, tuple)) for row in raw):
        raw = [value for row in raw for value in _sequence(row, rect.column_count)]
    _sequence(raw, rect.row_count * rect.column_count)
    _require(all(isinstance(value, str) and (allow_empty or value) for value in raw))
    return raw


def _formulas(area, rect):
    a1, state, r1c1 = area[3:]
    a1 = _formula_matrix(a1, rect, False)
    if state == "present":
        r1c1 = _formula_matrix(r1c1, rect, True)
    else:
        _require(state == "missing" and r1c1 == "")
        r1c1 = [""] * len(a1)
    return zip(a1, r1c1)


def _area_cells(areas, selection, planned, *, formulas):
    cells = {}
    expected = None if planned is None else {chunk.address for chunk in planned}
    fields = 6 if formulas else 4
    characters = 0
    limit = MAX_FORMULA_CHARACTERS if formulas else MAX_VALUE_CHARACTERS
    for area in areas:
        _sequence(area, fields)
        rect = _sized_range(*area[:3])
        _require(selection.contains(rect))
        if expected is not None:
            _require(area[0] in expected)
            expected.remove(area[0])
        values = _formulas(area, rect) if formulas else _tagged_values(area[3], rect.row_count * rect.column_count)
        for point, value in zip(rect.coordinates(), values, strict=True):
            _require(point not in cells)
            characters += len(value[0] or "") + (len(value[1]) if formulas else 0)
            _require(characters <= limit, TOO_MUCH_TEXT)
            cells[point] = value
    _require(not expected)
    return cells


def parse_excel_formula_result(payload: object, expected_plan=None) -> ExcelFormulaSelection:
    _response(payload, AREA_RESULT_STATUS, 8)
    rect = _selection_range(payload)
    plan = expected_plan
    if plan is not None:
        _match_identity(payload, plan)
        _require((rect.row_count, rect.column_count) == (plan.row_count, plan.column_count), SELECTION_CHANGED)
    value_areas, formula_areas = payload[6:]
    _require(isinstance(value_areas, (list, tuple)) and value_areas)
    _require(isinstance(formula_areas, (list, tuple)) and formula_areas, NO_FORMULAS)
    _require(max(len(value_areas), len(formula_areas)) <= MAX_SELECTION_CELLS)
    values = _area_cells(value_areas, rect, plan and plan.value_chunks, formulas=False)
    _require(len(values) == rect.row_count * rect.column_count)
    formulas = _area_cells(formula_areas, rect, plan and plan.chunks, formulas=True)
    if plan:
        _require(all(flag == (point in formulas) for flag, point in zip(plan.mask, rect.coordinates(), strict=True)))
    cells = []
    for point in rect.coordinates():
        value, kind = values[point]
        a1, r1c1 = formulas.get(point, (None, None))
        cells.append(ExcelSelectionCell(_cell_address(*point), value, a1, r1c1 or None, value_kind=kind))
    return ExcelFormulaSelection(*payload[1:4], rect.row_count, rect.column_count, tuple(cells),
                                 plan.calculation_mode if plan else "unknown", "unavailable")


def _cumulative_count(raw, previous, limit):
    _require(isinstance(raw, str) and raw.isdecimal())
    count = int(raw)
    _require(previous <= count <= limit)
    return count


def _identity(selection):
    return selection.workbook, selection.sheet, selection.address


def _read_formula_batches(run, plan):
    def read(values, formulas, totals, include_counts):
        def specs(chunks):
            return tuple((chunk.address, chunk.row_count, chunk.column_count) for chunk in chunks)

        return run(
            lambda: _build_formula_read_script(
                plan, value_chunks=values, formula_chunks=formulas,
                initial_value_characters=totals[0], initial_formula_characters=totals[1],
                include_character_counts=include_counts,
            ),
            "areas", *_identity(plan), plan.row_count, plan.column_count,
            "".join("1" if bit else "0" for bit in plan.mask),
            specs(values), specs(formulas), *totals, int(include_counts),
        )

    batches = _formula_read_batches(plan)
    if len(batches) == 1:
        return read(*batches[0], (0, 0), False)
    combined = ([], [])
    chars = (0, 0)
    for values, formulas in batches:
        payload = _response(read(values, formulas, chars, True), AREA_RESULT_STATUS, 10)
        _match_identity(payload, plan)
        _require((_positive_int(payload[4]), _positive_int(payload[5])) ==
                 (plan.row_count, plan.column_count), SELECTION_CHANGED)
        chars = (_cumulative_count(payload[8], chars[0], MAX_VALUE_CHARACTERS),
                 _cumulative_count(payload[9], chars[1], MAX_FORMULA_CHARACTERS))
        for out, raw, chunks, fields in zip(combined, payload[6:8], (values, formulas), (4, 6)):
            for area, chunk in zip(_sequence(raw, len(chunks)), chunks):
                _sequence(area, fields)
                _require(area[0] == chunk.address and _sized_range(*area[:3]) == chunk)
                out.append(area)
    return [AREA_RESULT_STATUS, plan.workbook, plan.sheet, plan.address,
            str(plan.row_count), str(plan.column_count), *combined]


def _reference_specs(batch):
    return tuple(
        (req.owner_address, req.target.sheet, req.target.address, req.target.row_count, req.target.column_count)
        for req in batch
    )


def _read_reference_batches(run, plan, requests):
    def read(batch, total, include_count):
        return run(
            lambda: _build_reference_read_script(
                plan, batch, initial_reference_characters=total, include_character_count=include_count,
            ),
            "references", *_identity(plan), _reference_specs(batch), total, int(include_count),
        )

    batches = _reference_batches(requests)
    if len(batches) == 1:
        return read(requests, 0, False)
    combined = []
    chars = 0
    for batch in batches:
        payload = _response(read(batch, chars, True), REFERENCE_RESULT_STATUS, 6)
        _match_identity(payload, plan)
        chars = _cumulative_count(payload[5], chars, MAX_VALUE_CHARACTERS)
        combined.extend(_sequence(payload[4], len(batch)))
    return [REFERENCE_RESULT_STATUS, plan.workbook, plan.sheet, plan.address, combined]


class _SnapshotReader:
    """Keep native code separate from the data-only protocol for user scripts."""

    def __init__(self, executor, check_cancelled):
        self.executor = executor
        self.check_cancelled = check_cancelled
        self.attached = getattr(executor, "uses_data_requests", False) is True
        parallel = self.attached and getattr(executor, "parallel_reads", False) is True
        self.batch_size = MAX_PARALLEL_FLOW_READS if parallel else 1

    def __call__(self, make_script, *request):
        _check_cancellation(self.check_cancelled)
        try:
            if not self.attached and getattr(self.executor, "supports_indexed_requests", False) is True:
                # Reuse the fixed, compiled native reader on the live fallback.
                # Keep areas on its specialized selection/topology check, and
                # read direct references and flow inputs independently.
                live = (request[0] in {"references", "inputs", "formats", "labels"}
                        and getattr(self.executor, "flow_cache", None) is not None)
                if live or request[:2] == ("root", "indexed") or request[0] in {"points", "table"}:
                    return self.executor.run_indexed(request)
            return self.executor.run(request if self.attached else make_script())
        finally:
            _check_cancellation(self.check_cancelled)

    def read_group(self, requests):
        # Only independent requests within one snapshot can overlap.
        _require(1 < len(requests) <= self.batch_size)
        _check_cancellation(self.check_cancelled)
        try:
            return _sequence(self.executor.run_group(requests), len(requests))
        finally:
            _check_cancellation(self.check_cancelled)


def _read_snapshot(executor, read, check_cancelled=None):
    _check_cancellation(check_cancelled)
    executor = executor or _excel_executor()
    _require(executor.is_excel_running(), EXCEL_NOT_RUNNING)
    try:
        return read(_SnapshotReader(executor, check_cancelled))
    except ExcelFormulaError:
        raise
    except Exception:
        raise ExcelFormulaError(EXECUTION_FAILED) from None


_ROOT_STATUS = "flow_root_v1"


def _root_body(*, request=False):
    # For one selected formula, the mask and the values belong to the
    # same bounded request. A larger selection still uses the tiled reader.
    only_mask = "not wantsRoot or " if request else ""
    get_a1 = _formula_property("a1Values", "2122", "formula", _failure(EXECUTION_FAILED))
    get_rc = _formula_property("rcValues", "F2rc", "formula r1c1", 'set rcState to "missing"\nset rcValues to ""')
    return _MASK_BODY + f'''
set maskResult to {_MASK_RESULT}
if {only_mask}selectedCellCount is not 1 then return maskResult
set readFailed to false
set formulaArea to selectedRange
set taggedValues to my taggedRangeValues(selectedRange, 1)
if (my valueSize(taggedValues)) > {MAX_VALUE_CHARACTERS} then {_failure(TOO_MUCH_TEXT)}
{get_a1}
set rcState to "present"
{get_rc}
if (length of (a1Values as text)) + (length of (rcValues as text)) > {MAX_FORMULA_CHARACTERS} then {_failure(TOO_MUCH_TEXT)}
if (get has formula of formulaArea) is not true then {_failure(SELECTION_CHANGED)}
{_verify_selection(reference=True)}
return {{"{_ROOT_STATUS}", maskResult, taggedValues, a1Values, rcState, rcValues}}'''


def _root_script():
    handlers = "\n".join((_FORMULA_MASK_HELPERS, _tagged_value_handlers(reference=False)))
    return _script(handlers, _root_body())


def _read_root(run, *, compact, payload=None):
    if payload is None:
        payload = run(_root_script, "root") if compact else run(lambda: EXCEL_MASK_SCRIPT, "mask")
    if not _sequence(payload) or payload[0] != _ROOT_STATUS:
        plan = _parse_mask_result(payload)
        areas = _read_formula_batches(run, plan)
    else:
        _, mask, values, a1, state, rc = _sequence(payload, 6)
        plan = _parse_mask_result(mask)
        _require(plan.row_count == plan.column_count == 1)
        shape = [plan.address, "1", "1"]
        areas = [
            AREA_RESULT_STATUS, plan.workbook, plan.sheet, *shape,
            [[*shape, values]], [[*shape, a1, state, rc]],
        ]
    return plan, parse_excel_formula_result(areas, plan)


def _first_flow_areas(selection, requests):
    """Only pair unambiguous first-level inputs with a single small reference batch."""
    from .converter.live_flow import MAX_CHARS, MAX_EDGES, MAX_NODES, MAX_REGIONS, Area, _areas

    if len(selection.cells) != 1 or len(requests) > min(MAX_REGIONS, MAX_REFERENCE_BATCH_RANGES):
        return ()
    cell = selection.cells[0]
    count = sum(req.target.row_count * req.target.column_count for req in requests)
    if count > min(16, MAX_REFERENCE_BATCH_CELLS, MAX_NODES - 1, MAX_EDGES):
        return ()
    if len(cell.value or "") + len(cell.formula_a1 or "") > MAX_CHARS:
        return ()
    names = {selection.sheet.casefold(): selection.sheet}
    root = (selection.sheet, selection.address.replace("$", ""))
    originals = set()
    points = {}
    for req in requests:
        target = req.target
        if names.setdefault(target.sheet.casefold(), target.sheet) != target.sheet:
            return ()
        area = Area(target.sheet, *_rectangle_bounds(target.address))
        originals.add(area)
        for key in area.keys():
            if key == root or key in points:
                return ()
            points[key] = None
    areas = tuple(_areas(points))
    # If coalescing would cross a reference boundary, a partial result could
    # require a new read. Keep these cases on the ordinary sequential path.
    return areas if set(areas) == originals else ()


def _keep_first_inputs(cache, areas, payload, selection):
    """Keep only accepted direct targets, in the traversal's exact batch order."""
    from .converter.live_flow import _areas
    from .excel_flow import _STATUS

    _response(payload, _STATUS, 5)
    _match_identity(payload, selection)
    rows = _sequence(payload[4], len(areas))
    by_area = {}
    for area, row in zip(areas, rows):
        _require(tuple(_sequence(row)[1:3]) == (area.sheet, area.address), SELECTION_CHANGED)
        by_area[area] = row
    accepted = tuple(_areas(
        (ref.sheet, cell.address.replace("$", ""))
        for ref in selection.cells[0].references for cell in ref.cells
    ))
    if accepted:
        # Charge even unresolved rectangles to the physical read budget.
        cache[accepted] = (areas, [*payload[:4], [by_area[area] for area in accepted]])


def _read_formulas(run, *, compact=False, flow_prefetch=None, root=None):
    # A single-cell request can carry its verified value and both formula
    # dialects. This only consolidates reads, never adds a flow to plain XML.
    plan, selection = root if root is not None else _read_root(run, compact=compact or run.attached)
    order = {}
    requests, complete, issues = _reference_read_plan(selection, order)
    if requests:
        areas = ()
        if flow_prefetch is not None and run.batch_size > 1 and all(complete.values()):
            areas = _first_flow_areas(selection, requests)
        if areas:
            # Keep the two independent Excel reads: Value2 is authoritative
            # for direct references and enrich() compares their types and values.
            inputs, payload = run.read_group((
                ("inputs", *_identity(plan), tuple((a.sheet, a.address, a.size) for a in areas)),
                ("references", *_identity(plan), _reference_specs(requests), 0, 0),
            ))
        try:
            if not areas:
                payload = _read_reference_batches(run, plan, requests)
            result = _parse_reference_result(payload, selection, requests, complete, issues, order)
        except _CancellationCheckError:
            raise
        except Exception as exc:
            if isinstance(exc, ExcelFormulaError) and (
                exc.code in (SELECTION_CHANGED, CONNECTION_FAILED) or exc.code in _AUTOMATION_CODES.values()
                or exc.code in CANCELLATION_ERROR_CODES
            ):
                raise
            for request in requests:
                _record_issue(issues, request.owner_addresses, "read_failed")
        else:
            if areas:
                _keep_first_inputs(flow_prefetch, areas, inputs, result)
            return result
    return _with_references(selection, order, {}, complete, issues)


def read_selected_excel_formulas(executor: ExcelFormulaExecutor | None = None, *, check_cancelled=None,
                                 include_flow=False) -> ExcelFormulaSelection:
    if include_flow:
        from .excel_flow import read_with_flow
        return _read_snapshot(executor, read_with_flow, check_cancelled)
    return _read_snapshot(executor, _read_formulas, check_cancelled)


def _stable_snapshot(read, max_reads, check_cancelled=None):
    """Require consecutive matching reads. A changed selection breaks the pair."""
    if max_reads < 2:
        raise ValueError("max_reads must be at least 2")
    previous = None
    for attempt in range(max_reads):
        _check_cancellation(check_cancelled)
        try:
            current = read()
        except ExcelFormulaError as exc:
            if exc.code != SELECTION_CHANGED or attempt + 1 == max_reads:
                raise
            previous = None
            continue
        _check_cancellation(check_cancelled)
        if current == previous:
            return current
        previous = current
    raise ExcelFormulaError(SELECTION_CHANGED)


def read_stable_selected_excel_formulas(executor=None, *, max_reads=MAX_SNAPSHOT_READS, check_cancelled=None,
                                        include_flow=False) -> ExcelFormulaSelection:
    executor = executor or _excel_executor()
    if include_flow:
        # One traversal. Each request checks the active selection, and
        # overlapping cells must agree within this copy. Never retry a change.
        return read_selected_excel_formulas(executor, include_flow=True, check_cancelled=check_cancelled)
    return _stable_snapshot(lambda: read_selected_excel_formulas(executor, check_cancelled=check_cancelled),
                            max_reads, check_cancelled)

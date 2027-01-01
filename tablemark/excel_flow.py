"""Read additional cells from Excel on macOS without activating referenced sheets."""

from __future__ import annotations

import re
from collections import defaultdict
from concurrent.futures import Future
from dataclasses import dataclass
from datetime import date
from threading import Thread

from . import excel_formula as native
from . import indexed_flow
from .converter import live_flow
from .converter.flow_context import MAX_LABEL
from .converter.live_flow import (
    MAX_CHARS,
    Area,
    CalendarValue,
    ChangedDuringRead,
    Reading,
    enrich,
)

_STATUS = "calculation_flow_v1"
# Group adjacent title rows in larger rectangles to reduce Excel calls.
# The per-request, total position and input budgets remain independent.
_LABEL_AREA_CELLS = 1024
_BATCH_RANGES = 16


def start_batched_read(check_cancelled, finish, *, analysis_progress=None):
    """Return to the main run loop between AppleScript calls during a long trace.

    Only the Python traversal waits for results. Excel, pasteboard checks,
    publication and menu actions always execute on the main thread.
    """
    from Foundation import NSActivityUserInitiatedAllowingIdleSystemSleep, NSOperationQueue, NSProcessInfo
    workbook_cache = indexed_flow.workbook_cache
    dispatch = NSOperationQueue.mainQueue().addOperationWithBlock_
    executor = native._excel_executor()

    class Excel:
        flow_cache = workbook_cache
        decoder = None
        supports_indexed_requests = getattr(executor, "supports_indexed_requests", False) is True
        reader_digest = getattr(executor, "digest", None)
        uses_data_requests = getattr(executor, "uses_data_requests", False) is True
        parallel_reads = getattr(executor, "parallel_reads", False) is True

        def request(self, action, request=()):
            result = Future()
            dispatch(lambda: perform(action, result))
            if request[:2] == ("root", "indexed") and not workbook_cache.books and self.decoder is None:
                # Overlap cold library setup with Excel's first reply. Keep the
                # context on this one worker. Neither file data nor previous
                # selections are used to prepare it or shared between copies.
                from . import excel_index
                import objc
                with objc.autorelease_pool():
                    try:
                        self.decoder = excel_index.prepare_decoder()
                    except Exception:
                        pass  # The ordinary validated index path handles unavailability.
            return result.result()

        def is_excel_running(self):
            return self.request(executor.is_excel_running)

        def analysis_progress(self, active):
            if analysis_progress is not None:
                self.request(lambda: analysis_progress(active))

        def run(self, source):
            return self.request(lambda: executor.run(source), source if self.uses_data_requests else ())

        def run_indexed(self, request):
            return self.request(lambda: executor.run_indexed(request), request)

        def run_group(self, requests):
            return self.request(lambda: executor.run_group(requests))

    def read():
        try:
            selection = native.read_stable_selected_excel_formulas(Excel(), include_flow=True)
        except native.ExcelFormulaError as exc:
            outcome = (None, exc.code)
        except Exception:
            outcome = (None, native.EXECUTION_FAILED)
        else:
            outcome = (selection, None)
        dispatch(lambda: publish(outcome))

    def perform(action, result):
        try:
            native._check_cancellation(check_cancelled)
            try:
                value = action()
            finally:
                native._check_cancellation(check_cancelled)
        except Exception as exc:
            result.set_exception(exc)
        else:
            result.set_result(value)

    # Each request queues exactly one main-thread action. A repeating
    # timer adds latency when the menu bar app is in the background.
    def publish(outcome):
        try:
            process.endActivity_(activity)
        finally:
            finish(*outcome)

    # The user may switch to the destination app immediately. Keep the
    # explicit read responsive while still allowing the computer to sleep.
    process = NSProcessInfo.processInfo()
    activity = process.beginActivityWithOptions_reason_(
        NSActivityUserInitiatedAllowingIdleSystemSleep, "Copying Excel formulas",
    )
    try:
        Thread(target=read, name="TabledownFormulaFlow", daemon=True).start()
    except Exception:
        process.endActivity_(activity)
        raise


def _batches(areas):
    batch, size = [], 0
    for area in areas:
        if batch and (len(batch) >= _BATCH_RANGES or size + area.size > 2048):
            yield batch
            batch, size = [], 0
        batch.append(area)
        size += area.size
    if batch:
        yield batch


def _qualified(workbook, sheet, address):
    """Two spellings of Excel's external A1 address for an open workbook."""
    name = f"[{workbook}]{sheet}"
    quoted = name.replace("'", "''")
    return f"'{quoted}'!{address}", f"{name}!{address}"


def _check_active(*, before=False):
    # Excel can return all three identifiers in one event. On versions
    # with other address conventions, check them individually instead.
    fallback = native._verify_selection(True, reference=True)
    check = native._guard(
        f"""set activeAddress to get address selection {native._A1} external true
considering case
    if activeAddress is not in expectedAddresses then
        {fallback}
    end if
end considering""",
        native._failure(native.SELECTION_CHANGED),
    )
    if before:
        check += "\nset selectedWorkbook to a reference to workbook expectedWorkbookName"
    return check


def _preamble(selection):
    names = _qualified(selection.workbook, selection.sheet, selection.address)
    joined = ", ".join(map(native._codepoint_expression, names))
    return native._expected_identity(selection) + f"\nset expectedAddresses to {{{joined}}}"


@dataclass(frozen=True)
class _FormatGroup:
    """Exact disjoint ranges on one sheet. Only a uniform format is usable."""

    parts: tuple[Area, ...]

    @property
    def sheet(self):
        return self.parts[0].sheet

    @property
    def address(self):
        return ",".join(part.address for part in self.parts)

    @property
    def size(self):
        return sum(part.size for part in self.parts)

    def keys(self):
        for part in self.parts:
            yield from part.keys()


def _format_groups(areas):
    by_sheet = defaultdict(list)
    for area in areas:
        by_sheet[area.sheet].append(area)
    for parts in by_sheet.values():
        group = []
        length = 0
        for area in parts:
            if length + len(area.address) > 255:
                yield _FormatGroup(tuple(group))
                group, length = [], 0
            group.append(area)
            length += len(area.address) + 1
        yield _FormatGroup(tuple(group))


def _context_formats(areas):
    """Avoid a second script call for mixed formats across rows and columns.

    Leave aligned runs together. For scattered amounts and rates, send
    separate rectangles in free slots of the same request. Excel can then
    report each format even when the union would have no common format.
    """
    groups = tuple(_format_groups(areas))
    if not groups:
        return ()
    spare = (-len(groups)) % _BATCH_RANGES
    result = []
    for group in groups:
        parts = group.parts
        if (1 < len(parts) <= spare + 1
                and len({(a.top, a.bottom) for a in parts}) > 1
                and len({(a.left, a.right) for a in parts}) > 1):
            result.extend(_FormatGroup((a,)) for a in parts)
            spare -= len(parts) - 1
        else:
            result.append(group)
    return tuple(result)


# Excel returns a scalar, vector or rectangular matrix. Concatenating
# whole rows avoids dispatching an AppleScript handler per header cell.
_TITLE_ROWS = """on flatItems(dataRows)
    if (class of dataRows) is not list then return {dataRows}
    set combined to {}
    repeat with rowRef in dataRows
        set combined to combined & (contents of rowRef)
    end repeat
    return combined
end flatItems"""

# Return only short text, blank or occupied. Numeric values from header
# windows must never appear as inputs or leave Excel as unrelated amounts.
_LABELS = f"""set partsList to my flatItems(get value of formulaArea)
if (count of partsList) is not expectedSize then error number -2700
set blankFlags to {{}}
set dateSerials to {{}}
set outputItems to {{}}
repeat with i from 1 to expectedSize
    set v to contents of item i of partsList
    if v is missing value or ((class of v) is text and v is "") then
        if (count of blankFlags) is 0 then
            set blankFlags to my flatItems(evaluate name ("ISBLANK(" & testAddress & ")"))
            if (count of blankFlags) is not expectedSize then error number -2700
        end if
        if (contents of item i of blankFlags) is true then
            set end of outputItems to "B"
        else
            set end of outputItems to "X"
        end if
    else if (class of v) is calendarType then
        if (count of dateSerials) is 0 then
            set dateSerials to my flatItems(get value2 of formulaArea)
            if (count of dateSerials) is not expectedSize then error number -2700
        end if
        set rawSerial to contents of item i of dateSerials
        set end of outputItems to {{"D", year of v as integer, month of v as integer, day of v as integer, rawSerial}}
    else if (class of v) is text and (length of v) ≤ {MAX_LABEL} then
        set end of outputItems to "T" & v
    else
        set end of outputItems to "X"
    end if
end repeat"""

# Mac Excel returns false for HasFormula on some mixed ranges. Read
# Formula2 as a matrix, and check ambiguous text against the individual
# cell on the original sheet. A literal "=..." must stay literal.
_INPUTS = f"""set taggedItems to my taggedReferenceValues(formulaArea, expectedSize)
{native._formula_property("a1Values", "2122", "formula", "error number -2700")}
set rawFormulas to my flatItems(a1Values)
if (count of rawFormulas) is not expectedSize then error number -2700
set outputItems to {{}}
set outputSize to my valueSize(taggedItems)
repeat with i from 1 to expectedSize
    set candidate to contents of item i of rawFormulas
    set formulaText to ""
    if (class of candidate) is text and candidate starts with "=" then
        set formulaFlag to true
        if (item 1 of item i of taggedItems) is "text" then
            set formulaFlag to get has formula of cell i of formulaArea
        end if
        if formulaFlag is true then
            set formulaText to candidate
            set outputSize to outputSize + (length of formulaText)
        else if formulaFlag is not false then
            error number -2700
        end if
    end if
    set end of outputItems to formulaText
end repeat
"""


def _scalar_spec(selection, area):
    # Only construct a direct, sheet-local reference, never a formula from
    # the workbook or an external link. The source is encoded outside tell.
    if area.size != 1 or not re.fullmatch(r"[^\x00-\x1f\[\]:?*/\\]{1,31}", area.sheet):
        return ""
    quoted = area.sheet.replace("'", "''")
    ref = native._codepoint_expression(f"'{quoted}'!{area.address}")
    names = ((area.address,) if area.sheet.casefold() == selection.sheet.casefold()
             else _qualified(selection.workbook, area.sheet, area.address))
    return ", " + ref + ", {" + ", ".join(map(native._codepoint_expression, names)) + "}"


# One call instead of resolving the range, its value, and its formula
# separately. CELL returns the sheet and workbook for an inactive sheet.
# Formula2 remains authoritative even when Excel uses localized formulas.
# Blanks, errors, text, booleans and unsupported Evaluate results all go
# through the original typed range reader.
_SCALAR = f'''set usedScalar to false
if (count of spec) is 5 then
    try
        set xRef to item 4 of spec as text
        set queryText to "CHOOSE({{1,2,3}},IF(ISBLANK(" & xRef & ")," & quote & quote & "," & xRef & "),ISFORMULA(" & xRef & "),CELL(" & quote & "address" & quote & "," & xRef & "))"
        if (length of queryText) > 255 then error number -2700
        set trio to my flatItems(evaluate name queryText)
        if (count of trio) is not 3 then error number -2700
        set scalarNumber to contents of item 1 of trio
        set hasExpression to contents of item 2 of trio
        set scalarAddress to contents of item 3 of trio
        if (class of scalarNumber) is not real and (class of scalarNumber) is not integer then error number -2700
        if (class of hasExpression) is not boolean or (class of scalarAddress) is not text then error number -2700
        if scalarAddress is not in (item 5 of spec) then {native._failure(native.SELECTION_CHANGED)}
        set usedScalar to true
    on error number errorNumber
        {native._AUTOMATION_ERROR}
    end try
end if
if usedScalar then
    set taggedItems to {{{{"number", scalarNumber}}}}
    set formulaText to ""
    if hasExpression then
        {native._formula_property("formulaText", "2122", "formula", "error number -2700")}
        if (class of formulaText) is not text or formulaText does not start with "=" then error number -2700
    end if
    set outputItems to {{formulaText}}
    set outputSize to (length of (scalarNumber as text)) + (length of formulaText)
else
    set actualAddress to get address formulaArea {native._A1}
    if actualAddress is not referenceAddress then error number -2700
    {_INPUTS}
end if
if flowSize + outputSize > {MAX_CHARS} then error number -2700
set flowSize to flowSize + outputSize
if lastSheet is not sheetName then
    set isShown to get visible of referenceSheet
    set visibilityText to "hidden"
    if isShown is sheet visible then set visibilityText to "visible"
    set lastSheet to sheetName
end if
set outputItems to {{taggedItems, outputItems, visibilityText}}'''


# Mixed-format ranges return missing value on Excel for Mac. Qualify
# individual cells with the original worksheet even when it is inactive.
# Keep custom number-format text inside Excel unless it contains '%'.
_FORMATS = """set commonFormat to get number format of formulaArea
if referenceAddress contains "," and (class of commonFormat) is not text then error number -2700
set outputItems to {}
repeat with i from 1 to expectedSize
    set formatCode to commonFormat
    if (class of formatCode) is not text then set formatCode to get number format of cell i of formulaArea
    if (class of formatCode) is not text or formatCode is "" then error number -2700
    if formatCode contains "%" then
        if (length of formatCode) > 512 then error number -2700
        set end of outputItems to formatCode
    else
        set end of outputItems to "General"
    end if
end repeat"""


def _build(selection, batch, labels, *, formats=False):
    specs = ", ".join(
        f'{{{native._codepoint_expression(area.sheet)}, "{area.address}", {area.size}'
        + ("" if labels or formats else _scalar_spec(selection, area)) + "}" for area in batch
    )
    preamble = _preamble(selection) + f"\nset flowSpecs to {{{specs}}}"
    verify_area = f"""set actualAddress to get address formulaArea {native._A1}
        if actualAddress is not referenceAddress then error number -2700"""
    if labels:
        # 'current date' dispatches a Standard Additions event. A type
        # comparison needs the class constant only, never the wall clock.
        preamble += "\nset calendarType to date"
        verify_area = f"""set testAddress to get address formulaArea {native._A1} external true
        if testAddress does not end with ("!" & referenceAddress) then error number -2700"""
    handlers = _TITLE_ROWS if labels else native._FLATTEN_ITEMS_HANDLER
    if not labels and not formats:
        handlers += "\n" + native._tagged_value_handlers(reference=True)
        verify_area = ""
    command = _FORMATS if formats else _LABELS if labels else _SCALAR
    return native._script(handlers, _flow_body(verify_area, command), preamble)


def _flow_body(verify_area, command):
    return f'''{_check_active(before=True)}
set flowSize to 0
set flowResults to {{}}
set lastSheet to missing value
repeat with spec in flowSpecs
    set sheetName to item 1 of spec as text
    set referenceAddress to item 2 of spec as text
    set expectedSize to item 3 of spec as integer
    try
        set referenceSheet to a reference to worksheet sheetName of selectedWorkbook
        set formulaArea to a reference to range referenceAddress of referenceSheet
        {verify_area}
        {command}
        set end of flowResults to {{"ok", sheetName, referenceAddress, outputItems}}
    on error number errorNumber
        {native._AUTOMATION_ERROR}
        set end of flowResults to {{"missing", sheetName, referenceAddress}}
    end try
end repeat
{_check_active()}
return {{"{_STATUS}", expectedWorkbookName, expectedSheetName, expectedSelectionAddress, flowResults}}'''


def _parse(payload, selection, batch, labels, *, formats=False):
    native._response(payload, _STATUS, 5)
    native._match_identity(payload, selection)
    result = {}
    for area, raw in zip(batch, native._sequence(payload[4], len(batch))):
        native._require(len(native._sequence(raw)) in (3, 4))
        status, sheet, addr = raw[:3]
        native._require((sheet, addr) == (area.sheet, area.address), native.SELECTION_CHANGED)
        if status == "missing" and len(raw) == 3:
            continue
        native._require(status == "ok" and len(raw) == 4)
        if formats:
            for key, code in zip(area.keys(), native._sequence(raw[3], area.size)):
                native._require(isinstance(code, str) and 0 < len(code) <= 512)
                result[key] = code
        elif labels:
            for key, token in zip(area.keys(), native._sequence(raw[3], area.size)):
                if isinstance(token, (list, tuple)):
                    tag, year, month, day, serial = native._sequence(token, 5)
                    native._require(tag == "D" and isinstance(serial, str))
                    iso = date(int(year), int(month), int(day)).isoformat()
                    result[key] = CalendarValue(iso, native.normalize_excel_number_text(serial))
                    continue
                native._require(
                    isinstance(token, str)
                    and (token in ("B", "X") or token.startswith("T") and 1 < len(token) <= MAX_LABEL + 1)
                )
                result[key] = None if token == "B" else False if token == "X" else token[1:]
        else:
            entries, formulas, visibility = native._sequence(raw[3], 3)
            native._require(visibility in ("visible", "hidden"))
            values = native._tagged_values(entries, area.size)
            for key, (value, kind), formula in zip(
                area.keys(), values, native._sequence(formulas, area.size)
            ):
                native._require(kind is not None and isinstance(formula, str))
                result[key] = Reading(value, kind, formula or None, hidden=visibility == "hidden")
    return result


def _label_batches(areas):
    """Pack whole, disjoint rectangles without reading the gaps between them."""
    original = tuple(_batches(areas))
    if len(original) < 2:
        return original
    packed = []
    for area in sorted(areas, key=lambda a: -a.size):
        for batch in packed:
            if len(batch) < _BATCH_RANGES and sum(a.size for a in batch) + area.size <= 2048:
                batch.append(area)
                break
        else:
            packed.append([area])
    return tuple(packed) if len(packed) < len(original) else original


def _context_batches(headings, extra, format_count, parallelism):
    """Use spare slots in an existing Excel call before opening another."""
    primary = _label_batches(headings)
    if extra:
        combined = _label_batches(headings + extra)
        groups = (format_count + len(primary) + parallelism - 1) // parallelism
        if format_count + len(combined) <= groups * parallelism:
            return combined, True
    return primary, False


def read_with_flow(run):
    first = {}
    root = None
    cache = getattr(run.executor, "flow_cache", None)
    from .indexed_flow import FlowCache, read_indexed
    if isinstance(cache, FlowCache):
        result, root = read_indexed(run, cache)
        if result is not None:
            return result
    selection = native._read_formulas(run, compact=True, flow_prefetch=first, root=root)

    def read(jobs):
        for start in range(0, len(jobs), run.batch_size):
            group = jobs[start:start + run.batch_size]
            commands = tuple(
                (operation, *native._identity(selection),
                 tuple((area.sheet, area.address, area.size) for area in batch))
                for operation, batch in group
            )
            if len(group) > 1:
                payloads = run.read_group(commands)
            else:
                op, batch = group[0]
                payloads = [run(lambda: _build(selection, batch, op == "labels", formats=op == "formats"),
                                *commands[0])]
            for (op, batch), payload in zip(group, payloads):
                yield op, _parse(payload, selection, batch, op == "labels", formats=op == "formats")

    def collect(operation, areas):
        result = {}
        for _, values in read([(operation, b) for b in _batches(areas)]):
            result.update(values)
        return result

    # The first parallel request can contain targets that later failed
    # direct-reference validation. Count these against the physical limits
    # and never request their inputs again, even through another formula.
    requested = set()
    regions = 0
    roots = sum(bool(cell.formula_a1) for cell in selection.cells)

    def fetch(areas, *, labels=False):
        nonlocal regions
        if labels:
            return collect("labels", areas)
        if areas in first:
            actual, payload = first.pop(areas)
            requested.update(k for area in actual for k in area.keys())
            regions += len(actual)
            return _parse(payload, selection, areas, False)
        if not requested:
            return collect("inputs", areas)

        todo = tuple(live_flow._areas(k for area in areas for k in area.keys() if k not in requested))
        regions += len(todo)
        requested.update(k for area in todo for k in area.keys())
        if regions > live_flow.MAX_REGIONS or roots + len(requested) > live_flow.MAX_NODES:
            raise ChangedDuringRead
        return collect("inputs", todo)

    def fill_mixed(groups, result):
        # A disjoint range does not support positional cell indexing.
        # If the format varies (or the union is unsupported), inspect
        # its original rectangles, never the intervening cells.
        mixed = [
            part for group in groups
            if len(group.parts) > 1 and next(group.keys()) not in result
            for part in group.parts
        ]
        if mixed:
            result.update(collect("formats", mixed))
        return result

    def formats(areas):
        groups = tuple(_format_groups(areas))
        return fill_mixed(groups, collect("formats", groups))

    def context(numbers, headings, extra):
        groups = _context_formats(numbers)
        jobs = [("formats", batch) for batch in _batches(groups)]
        batches, prefetched = _context_batches(headings, extra, len(jobs), run.batch_size)
        jobs.extend(("labels", batch) for batch in batches)
        responses = {"formats": {}, "labels": {}}
        for op, values in read(jobs):
            responses[op].update(values)
        return fill_mixed(groups, responses["formats"]), responses["labels"], prefetched

    try:
        return enrich(
            selection, fetch,
            read_formats=formats,
            read_context=context if run.batch_size > 1 else None,
            label_area_cells=_LABEL_AREA_CELLS,
            label_limits=(48_000, 256),
        )
    except ChangedDuringRead:
        raise native.ExcelFormulaError(native.SELECTION_CHANGED) from None

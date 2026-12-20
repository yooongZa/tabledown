"""Read displayed Excel values and preserve the merge geometry of the selection."""
from __future__ import annotations

from dataclasses import dataclass
from html import escape
import re

from .converter.clipboard import markdown_paste_block
from .converter.formula_export import MAX_SNAPSHOT_READS, MAX_VALUE_CHARACTERS, MAX_XML_BYTES
from .converter.html_to_md import forward_fill_key_columns, html_table_to_markdown
from .converter.table_xml import TableXmlMetadata, TableXmlTitle, TableXmlTooLargeError, model_to_xml
from .excel_formula import (
    DISPLAY_OVERFLOW, EXECUTION_FAILED, MAX_SELECTION_CELLS, PARTIAL_MERGE, TOO_MUCH_TEXT,
    ExcelFormulaExecutor as ExcelTableExecutor, _A1, _FLATTEN_ITEMS_HANDLER, _JOIN_HANDLER, _TELL,
    _cell_address, _failure, _guard, _read_snapshot, _rectangle_bounds, _require, _response, _script,
    _selection_header, _selection_range, _sequence, _stable_snapshot, _verify_selection,
)

TABLE_RESULT_STATUS = "ok_table_v1"
_VALUE_DELIMITER = "\ue000"
_VALUE_ESCAPE = "\ue001"
MAX_TABLE_SELECTION_CELLS = MAX_SELECTION_CELLS
MAX_HASH_LITERAL_FALLBACK_CELLS = 32


@dataclass(frozen=True)
class ExcelTableSelection:
    workbook: str
    sheet: str
    address: str
    row_count: int
    column_count: int
    values: tuple[str | None, ...]
    merge_areas: tuple[str, ...]


_TABLE_HANDLERS = f'''{_FLATTEN_ITEMS_HANDLER}
{_JOIN_HANDLER}

on replaceText(sourceText, oldText, newText)
    if sourceText does not contain oldText then return sourceText
    set savedDelimiters to AppleScript's text item delimiters
    try
        set AppleScript's text item delimiters to oldText
        set pieces to text items of sourceText
    on error number errCode
        set AppleScript's text item delimiters to savedDelimiters
        error number errCode
    end try
    set AppleScript's text item delimiters to savedDelimiters
    return my joinTexts(pieces, newText)
end replaceText

on joinValueTexts(valueTexts)
    set encoded to {{}}
    repeat with itemRef in valueTexts
        set v to my replaceText(contents of itemRef, "{_VALUE_ESCAPE}", "{_VALUE_ESCAPE}e")
        set end of encoded to my replaceText(v, "{_VALUE_DELIMITER}", "{_VALUE_ESCAPE}d")
    end repeat
    return my joinTexts(encoded, "{_VALUE_DELIMITER}")
end joinValueTexts

on isAllHashes(candidate)
    if candidate is "" then return false
    repeat with ch in characters of candidate
        if contents of ch is not "#" then return false
    end repeat
    return true
end isAllHashes

on taggedRangeValues(targetRange, expectedCount)
    {_TELL} to set displayed to get string value of targetRange
    set valuesIn to my flatItems(displayed)
    if count of valuesIn is not expectedCount then error number -2700
    set valueKinds to ""
    set valueTexts to {{}}
    set hashCandidateIndexes to {{}}
    repeat with i from 1 to expectedCount
        set v to contents of item i of valuesIn
        if v is missing value then error number -2700
        set v to v as text
        set end of valueTexts to v
        if v is "" then
            set valueKinds to valueKinds & "b"
        else
            set valueKinds to valueKinds & "v"
            if my isAllHashes(v) then set end of hashCandidateIndexes to i
        end if
    end repeat
    if hashCandidateIndexes is not {{}} then
        set rawBatch to {{}}
        try
            {_TELL} to set rawValues to get value of targetRange
            set rawBatch to my flatItems(rawValues)
        end try
        set completeBatch to ((count of rawBatch) is expectedCount)
        if not completeBatch then
            if (count of hashCandidateIndexes) > {MAX_HASH_LITERAL_FALLBACK_CELLS} then return {{false, "", {{}}}}
        end if
        repeat with indexRef in hashCandidateIndexes
            set i to contents of indexRef
            if completeBatch then
                set rawHash to contents of item i of rawBatch
            else
                try
                    {_TELL} to set rawHash to get value of cell i of targetRange
                on error
                    return {{false, "", {{}}}}
                end try
            end if
            if class of rawHash is not text or rawHash is not (contents of item i of valueTexts) then return {{false, "", {{}}}}
        end repeat
    end if
    return {{true, valueKinds, valueTexts}}
end taggedRangeValues'''

_TABLE_READ = f'''set compactValues to my taggedRangeValues(selectedRange, selectedCellCount)
if item 1 of compactValues is false then {_failure(DISPLAY_OVERFLOW)}
set valueKinds to item 2 of compactValues
set valueTexts to item 3 of compactValues
set totalSize to 0
repeat with itemRef in valueTexts
    set totalSize to totalSize + (length of (contents of itemRef))
end repeat
if totalSize > {MAX_VALUE_CHARACTERS} then {_failure(TOO_MUCH_TEXT)}
set valueBlob to my joinValueTexts(valueTexts)
-- A mixed range reports merge cells = false. Read all merge addresses in two events.
set rawMergeAreas to get merge area of every cell of selectedRange
set rawMergeAddresses to get address of every item of rawMergeAreas {_A1}
if count of rawMergeAddresses is not selectedCellCount then error number -2700
set mergedAddresses to {{}}
repeat with addrRef in rawMergeAddresses
    set addr to contents of addrRef
    if class of addr is not text then error number -2700
    if addr contains ":" then set end of mergedAddresses to addr
end repeat'''

EXCEL_TABLE_SCRIPT = _script(_TABLE_HANDLERS, f'''{_selection_header(table=True)}
set readFailed to false
{_guard(_TABLE_READ, "set readFailed to true")}
{_verify_selection()}
if readFailed then {_failure(EXECUTION_FAILED)}
return {{"{TABLE_RESULT_STATUS}", workbookName, sheetName, selectionAddress, selectedRowCount as text, selectedColumnCount as text, valueKinds, valueBlob, mergedAddresses}}''')


def _merged_cells(rect, addresses):
    """Index each occupied position by its merge, with overlap and boundary checks."""
    occupied = {}
    for address in addresses:
        merge = _rectangle_bounds(address)
        _require(rect.contains(merge), PARTIAL_MERGE)
        for point in merge.coordinates():
            _require(point not in occupied)
            occupied[point] = merge
    return occupied


def parse_excel_table_result(payload: object) -> ExcelTableSelection:
    _response(payload, TABLE_RESULT_STATUS, 9)
    rect = _selection_range(payload)
    count = rect.row_count * rect.column_count
    kinds, blob, raw_merges = payload[6:]
    _require(isinstance(kinds, str) and len(kinds) == count and set(kinds) <= {"b", "v"})
    _require(isinstance(blob, str))
    texts = _decode_value_blob(blob, count)
    _require(all(kind != "b" or text == "" for kind, text in zip(kinds, texts)))
    _require(sum(map(len, texts)) <= MAX_VALUE_CHARACTERS, TOO_MUCH_TEXT)
    values = tuple(text if kind == "v" else None for kind, text in zip(kinds, texts))
    # Excel repeats each merge address for every cell it covers.
    _require(all(isinstance(address, str) for address in _sequence(raw_merges)))
    merges = {}
    for address in dict.fromkeys(raw_merges):
        bounds = _rectangle_bounds(address)
        if bounds.row_count * bounds.column_count > 1:
            merges[address] = bounds
    _merged_cells(rect, merges)
    return ExcelTableSelection(*payload[1:4], rect.row_count, rect.column_count, values,
                               tuple(sorted(merges, key=merges.get)))


def _decode_value_blob(blob, expected_count):
    texts = blob.split(_VALUE_DELIMITER, expected_count)
    _require(len(texts) == expected_count)
    if _VALUE_ESCAPE in blob:
        for index, text in enumerate(texts):
            _require(not re.search(_VALUE_ESCAPE + "(?![ed])", text))
            texts[index] = text.replace(_VALUE_ESCAPE + "d", _VALUE_DELIMITER).replace(_VALUE_ESCAPE + "e", _VALUE_ESCAPE)
    return texts


def read_selected_excel_table(executor: ExcelTableExecutor | None = None) -> ExcelTableSelection:
    return _read_snapshot(executor, lambda run: parse_excel_table_result(run(EXCEL_TABLE_SCRIPT)))


def read_stable_selected_excel_table(executor=None, *, max_reads=MAX_SNAPSHOT_READS) -> ExcelTableSelection:
    return _stable_snapshot(lambda: read_selected_excel_table(executor), max_reads)


class _Layout:
    """Render HTML and infer XML headers from the same physical Excel cells."""

    def __init__(self, selection):
        self.selection = selection
        self.rect = _rectangle_bounds(selection.address)
        _require((self.rect.row_count, self.rect.column_count) == (selection.row_count, selection.column_count))
        _require(len(selection.values) == selection.row_count * selection.column_count)
        self.merges = _merged_cells(self.rect, selection.merge_areas)

    def value(self, row, col):
        index = (row - self.rect.start_row) * self.rect.column_count + col - self.rect.start_column
        return self.selection.values[index] or ""

    def titles(self):
        row = self.rect.start_row
        titles = []
        while self.rect.column_count > 1 and row <= self.rect.end_row:
            merge = self.merges.get((row, self.rect.start_column))
            if not merge or merge.column_count != self.rect.column_count:
                break
            titles.append(TableXmlTitle(merge.address, self.value(row, merge.start_column)))
            row = merge.end_row + 1
        if row > self.rect.end_row:  # Keep the whole table if every row looks like a title.
            return [], self.rect.start_row
        return titles, row


def excel_table_selection_to_markdown(
    selection: ExcelTableSelection, *, fill_blanks: bool, html_fragment: bool = False,
    max_bytes: int = MAX_XML_BYTES,
) -> tuple[str, str]:
    """Prepare text and Excel HTML within the combined clipboard budget."""
    table = excel_table_selection_to_html(selection)
    markdown = markdown_paste_block(html_table_to_markdown(
        table, fill_merged_headers=fill_blanks, preserve_layout=True,
    ))
    prefix = '<html><head><meta charset="utf-8"><style>td{white-space:pre-wrap}</style></head><body>'
    suffix = '</body></html>'
    # Windows CF_HTML adds its own document and fragment boundaries.
    if html_fragment:
        prefix = suffix = ""
    text_bytes = len(markdown.encode("utf-8"))
    budget = max_bytes - text_bytes - len(prefix) - len(suffix)
    html = prefix + excel_table_selection_to_html(
        selection, for_excel_paste=True, fragment_markers=not html_fragment, max_output_bytes=budget,
    ) + suffix
    if text_bytes + len(html.encode("utf-8")) > max_bytes:
        raise TableXmlTooLargeError("output_too_large")
    return markdown, html


def excel_table_selection_to_html(
    selection: ExcelTableSelection, *, for_excel_paste: bool = False,
    max_output_bytes: int | None = None, fragment_markers: bool = True,
) -> str:
    """Reserve UTF-8 output bytes before escaping or expanding Office whitespace."""
    remaining_bytes = max_output_bytes

    def reserve(byte_count: int) -> None:
        nonlocal remaining_bytes
        if remaining_bytes is not None:
            if byte_count > remaining_bytes:
                raise TableXmlTooLargeError("table_html_output_too_large")
            remaining_bytes -= byte_count

    # Excel uses inner fragment boundaries to retain merged cells.
    inner_fragment = for_excel_paste and fragment_markers
    table_prefix = "<table><!--StartFragment-->" if inner_fragment else "<table>"
    table_suffix = "<!--EndFragment--></table>" if inner_fragment else "</table>"
    reserve(len(table_prefix) + len(table_suffix))
    space_markup = '<!--[if mso]><span style="mso-spacerun:yes">{}</span><![endif]--><!--[if !mso]><!--><span>{}</span><!--<![endif]-->'
    space_overhead = len(space_markup.format("", ""))
    line_break = '<br style="mso-data-placement:same-cell">' if for_excel_paste else "<br>"
    layout = _Layout(selection)
    rect = layout.rect
    html_rows = []
    for row in range(rect.start_row, rect.end_row + 1):
        reserve(len("<tr></tr>"))
        cells = []
        for col in range(rect.start_column, rect.end_column + 1):
            merge = layout.merges.get((row, col))
            attributes = ""
            if merge:
                if (row, col) != (merge.start_row, merge.start_column):
                    continue
                if merge.row_count > 1:
                    attributes += f' rowspan="{merge.row_count}"'
                if merge.column_count > 1:
                    attributes += f' colspan="{merge.column_count}"'
            reserve(len(f"<td{attributes}></td>"))
            text = layout.value(row, col)
            text = text.replace("\r\n", "\n").replace("\r", "\n")
            if remaining_bytes is not None:
                reserve(len(text.encode("utf-8")) + 4 * text.count("&") + 3 * (text.count("<") + text.count(">"))
                        + (len(line_break) - 1) * text.count("\n"))
                if for_excel_paste:
                    for match in re.finditer(r" +", text):
                        reserve(space_overhead + 6 * len(match[0]))
            escaped = escape(text, quote=False)
            if for_excel_paste:
                # Only Excel sees the spacerun. Other HTML readers get literal spaces.
                escaped = re.sub(r" +", lambda m: space_markup.format("&#160;" * len(m[0]), m[0]), escaped)
            escaped = escaped.replace("\n", line_break)
            cells.append(f"<td{attributes}>{escaped}</td>")
        html_rows.append("<tr>" + "".join(cells) + "</tr>")
    return table_prefix + "".join(html_rows) + table_suffix


def excel_table_selection_to_model_with_sources(selection: ExcelTableSelection):
    layout = _Layout(selection)
    rect = layout.rect
    _, first = layout.titles()
    rows, sources = [], []
    for row in range(first, rect.end_row + 1):
        values, addresses = [], []
        for col in range(rect.start_column, rect.end_column + 1):
            merge = layout.merges.get((row, col))
            point = (merge.start_row, merge.start_column) if merge else (row, col)
            values.append(layout.value(*point))
            addresses.append(_cell_address(*point))
        rows.append(values)
        sources.append(addresses)
    # Excel has no header tags. Leading horizontal groups plus their leaf row
    # form the header, unless that would consume every data row.
    grouped = {m.start_row for m in layout.merges.values() if m.column_count > 1}
    leaf = next((row for row in range(first, rect.end_row + 1) if row not in grouped), rect.end_row)
    headers = leaf - first + 1 if leaf < rect.end_row else 1
    return rows[:headers], rows[headers:], sources[headers:]


def excel_table_selection_to_model(selection: ExcelTableSelection):
    return excel_table_selection_to_model_with_sources(selection)[:2]


def excel_table_selection_xml_metadata(selection, header_levels, *, blank_fill_enabled=False, blank_fill_cells=()):
    layout = _Layout(selection)
    titles, first = layout.titles()
    rect = layout.rect
    _require(0 < len(header_levels) <= rect.end_row - first + 1 and rect.address == selection.address)
    for address in blank_fill_cells:
        fill = _rectangle_bounds(address)
        _require(rect.contains(fill) and fill.row_count == fill.column_count == 1)
    return TableXmlMetadata(workbook=selection.workbook, sheet=selection.sheet, address=selection.address,
                            row_count=rect.row_count, column_count=rect.column_count, header_row_count=len(header_levels),
                            merge_areas=selection.merge_areas, title_rows=tuple(titles),
                            blank_fill_enabled=blank_fill_enabled, blank_fill_cells=blank_fill_cells)


def excel_table_selection_to_xml(selection: ExcelTableSelection, *, fill_blanks: bool) -> str | None:
    """Serialize a selection with its source addresses. Header-only ranges have no body."""
    headers, original_rows, sources = excel_table_selection_to_model_with_sources(selection)
    if not original_rows:
        return None
    rows = original_rows
    filled = ()
    if fill_blanks:
        rows = forward_fill_key_columns([headers[-1], *[row.copy() for row in original_rows]])[1:]
        filled = tuple(dict.fromkeys(
            address
            for before, after, addresses in zip(original_rows, rows, sources, strict=True)
            for old, new, address in zip(before, after, addresses, strict=True)
            if old != new
        ))
    metadata = excel_table_selection_xml_metadata(
        selection, headers, blank_fill_enabled=fill_blanks, blank_fill_cells=filled,
    )
    return model_to_xml(headers, rows, metadata=metadata)

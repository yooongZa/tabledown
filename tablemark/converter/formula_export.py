"""Serialize a selected Excel table, including values and formulas, as XML."""
from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from itertools import chain
import re

from .xml_lines import BoundedXmlLines
from .flow_context import Flow, flow_xml


MAX_FORMULA_CHARACTERS = 1_000_000
MAX_VALUE_CHARACTERS = 5_000_000
MAX_XML_BYTES = 10_000_000
MAX_REFERENCE_CELLS = 10_000
MAX_REFERENCE_RANGES = 256
MAX_SUBSTITUTED_FORMULA_CHARACTERS = 1_000_000
MAX_SNAPSHOT_READS = 3

_VALUE_KINDS = {"blank", "number", "text", "boolean", "error"}


class FormulaXmlTooLargeError(ValueError):
    """The core formula XML still exceeded the established 10 MB limit."""


class _SubstitutionCharacterLimit(RuntimeError):
    """A valid derived substitution exceeded its dedicated character budget."""


@dataclass(frozen=True)
class ExcelReferenceCell:
    """One current value read from a formula's direct static A1 reference."""

    address: str
    value: str | None
    value_kind: str | None = None


@dataclass(frozen=True)
class ExcelFormulaReference:
    """One same-workbook A1 range explicitly referenced by a formula."""

    sheet: str
    address: str
    cells: tuple[ExcelReferenceCell, ...]


@dataclass(frozen=True)
class ExcelSelectionCell:
    """None represents a truly blank cell. Empty text is a distinct result."""

    address: str
    value: str | None
    formula_a1: str | None = None
    formula_r1c1: str | None = None
    references: tuple[ExcelFormulaReference, ...] = ()
    references_complete: bool = True
    value_kind: str | None = None
    reference_issues: tuple[str, ...] = ()


@dataclass(frozen=True)
class ExcelFormulaSelection:
    """Every cell in one rectangular Excel worksheet selection, row-major."""

    workbook: str
    sheet: str
    address: str
    row_count: int
    column_count: int
    cells: tuple[ExcelSelectionCell, ...]
    calculation_mode: str | None = None
    calculation_state: str | None = None
    flow: Flow | None = None


@dataclass(frozen=True)
class FormulaReferenceTarget:
    """A normalized same-workbook range found in one A1-style formula."""

    sheet: str
    address: str
    row_count: int
    column_count: int


@dataclass(frozen=True)
class _FormulaReferenceOccurrence:
    """One source occurrence and its normalized same-workbook target."""

    start: int
    end: int
    target: FormulaReferenceTarget


_INCOMPLETE = {"calculating", "pending"}


def formula_copy_notice_key(selection: ExcelFormulaSelection) -> str | None:
    incomplete = selection.calculation_state in _INCOMPLETE
    if any(not cell.references_complete for cell in selection.cells):
        return "partial_references_and_calculation" if incomplete else "partial_references"
    if selection.flow and (selection.flow.issues or selection.flow.cycles
                           or any(step.issues for step in selection.flow.steps)):
        return "partial_flow_and_calculation" if incomplete else "partial_flow"
    return "calculation_incomplete" if incomplete else None


def formula_selection_to_xml(selection: ExcelFormulaSelection) -> str:
    return _export_formula_xml(selection, share=False)


def formula_selection_to_ai_xml(selection: ExcelFormulaSelection) -> str:
    return _export_formula_xml(selection, share=True)


def _export_formula_xml(selection, *, share):
    references = _validate_formula_selection(selection)
    shared = references if share else None
    try:
        return _render_formula_xml(selection, shared, substitutions=True)
    except FormulaXmlTooLargeError:
        pass
    # Original formulas and results take precedence over derived substitutions.
    return _render_formula_xml(selection, shared, substitutions=False)


def _key(reference):
    return reference.sheet, reference.address


def _has_formula(cell):
    return cell.formula_a1 is not None or cell.formula_r1c1 is not None


def _validate_formula_selection(selection):
    if type(selection.row_count) is not int or type(selection.column_count) is not int:
        raise ValueError("행수와 열수는 정수여야 합니다")
    if min(selection.row_count, selection.column_count) < 1:
        raise ValueError("행수와 열수는 1 이상이어야 합니다")
    cells = selection.cells
    if len(cells) != selection.row_count * selection.column_count:
        raise ValueError("선택 범위의 행수·열수와 셀 수가 일치하지 않습니다")
    if not any(map(_has_formula, cells)):
        raise ValueError("수식 셀이 없습니다")
    if any(cell.value is None and _has_formula(cell) for cell in cells):
        raise ValueError("수식 셀의 현재 결과가 없습니다")
    if sum(len(c.formula_a1 or "") + len(c.formula_r1c1 or "") for c in cells) > MAX_FORMULA_CHARACTERS:
        raise ValueError("수식 내용이 너무 큽니다")
    references = {}
    for cell in cells:
        for ref in cell.references:
            existing = references.setdefault(_key(ref), ref)
            if existing != ref:
                raise ValueError("같은 수식 참조 범위의 값이 일치하지 않습니다")
    if len(references) > MAX_REFERENCE_RANGES:
        raise ValueError("수식 참조 범위가 너무 많습니다")
    if sum(len(ref.cells) for ref in references.values()) > MAX_REFERENCE_CELLS:
        raise ValueError("수식 참조 셀이 너무 많습니다")
    referenced_cells = chain.from_iterable(ref.cells for ref in references.values())
    if sum(len(c.value or "") for c in chain(cells, referenced_cells)) > MAX_VALUE_CHARACTERS:
        raise ValueError("표 값 내용이 너무 큽니다")

    def check_cell(cell, invalid_kind, *formulas):
        validate_xml_text(cell.address)
        _check_fields(cell.value, *formulas)
        if cell.value_kind is not None and cell.value_kind not in _VALUE_KINDS:
            raise ValueError(invalid_kind)

    for value in (selection.workbook, selection.sheet, selection.address):
        validate_xml_text(value)
    _check_fields(selection.calculation_mode, selection.calculation_state)
    for cell in cells:
        check_cell(cell, "셀 값 종류가 올바르지 않습니다", cell.formula_a1, cell.formula_r1c1)
        for issue in cell.reference_issues:
            if not isinstance(issue, str):
                raise ValueError("수식 참조 누락 사유가 올바르지 않습니다")
            validate_xml_text(issue)
    for ref in references.values():
        validate_xml_text(ref.sheet)
        validate_xml_text(ref.address)
        for cell in ref.cells:
            check_cell(cell, "참조 셀 값 종류가 올바르지 않습니다")
    return references


def _check_fields(*values):
    for value in values:
        if value is not None:
            validate_xml_text(value)


def _value_attributes(cell):
    return {"주소": cell.address, "값": cell.value, "값종류": cell.value_kind}


def _write_reference(lines, depth, ref, ref_id=None):
    attrs = {"시트": ref.sheet, "주소": ref.address, "id": ref_id}
    lines.element(depth, "참조범위", attrs, opening=bool(ref.cells))
    if ref.cells:
        for cell in ref.cells:
            lines.element(depth + 1, "참조셀", _value_attributes(cell))
        lines.close(depth, "참조범위")


def _render_formula_xml(selection, shared, substitutions):
    lines = BoundedXmlLines(MAX_XML_BYTES, FormulaXmlTooLargeError, fixed_quotes=True)
    state = selection.calculation_state
    result_status = {"calculating": "calculation_incomplete", "pending": "calculation_incomplete",
                     "done": "snapshot_stable"}.get(state, "freshness_unverified")
    lines.element(0, "표범위", {
        "통합문서": selection.workbook, "시트": selection.sheet, "주소": selection.address,
        "행수": str(selection.row_count), "열수": str(selection.column_count),
        "형식버전": "1" if shared is not None else "2", "계산모드": selection.calculation_mode or "unknown",
        "계산상태": state or "unavailable", "계산결과상태": result_status, "값기준": "Excel현재원시값",
        "표시정보상태": "미포함", "병합정보상태": "미포함", "형식": "AI간결수식" if shared is not None else None,
        "값대입수식상태": None if substitutions else "omitted_xml_size_limit",
    }, opening=True)
    ids = {}
    if shared is not None:
        _write_context(lines, selection)
        lines.element(1, "참조목록", opening=True)
        for index, (key, ref) in enumerate(shared.items(), 1):
            ids[key] = f"r{index}"
            _write_reference(lines, 2, ref, ids[key])
        lines.close(1, "참조목록")

    remaining = MAX_SUBSTITUTED_FORMULA_CHARACTERS
    width = selection.column_count
    for start in range(0, len(selection.cells), width):
        lines.element(1, "행", {"인덱스": str(start // width + 1)}, opening=True)
        for cell in selection.cells[start:start + width]:
            attrs = _value_attributes(cell)
            attrs.update(수식=cell.formula_a1, 수식R1C1=cell.formula_r1c1)
            if substitutions:
                try:
                    derived = _substitute(cell, selection.sheet, remaining)
                except _SubstitutionCharacterLimit:
                    attrs["값대입수식상태"] = "omitted_character_limit"
                else:
                    if derived is not None:
                        attrs.update(값대입수식=derived, 값대입수식동등성="보장안함")
                        remaining -= len(derived)
            if not cell.references_complete:
                issues = dict.fromkeys(cell.reference_issues or ("unspecified",))
                attrs.update(참조상태="일부", 참조누락이유=",".join(issues), 참조포함범위수=str(len(cell.references)))
            lines.element(2, "셀", attrs, opening=bool(cell.references))
            if cell.references:
                for ref in cell.references:
                    if shared is None:
                        _write_reference(lines, 3, ref)
                    else:
                        lines.element(3, "참조", {"ref": ids[_key(ref)]})
                lines.close(2, "셀")
        lines.close(1, "행")
    if selection.flow is not None:
        try:
            graph = flow_xml(selection.flow, selection.workbook, "Excel현재원시값", result_status,
                             mode=selection.calculation_mode or "unknown", calc=state or "unavailable")
        except ValueError as exc:
            if str(exc) == "flow_size_limit":
                raise FormulaXmlTooLargeError("flow_size_limit") from None
            raise
        lines.append(graph)
    lines.close(0, "표범위")
    return lines.render()


def _unique_labels(cells):
    labels = set()
    for cell in cells:
        value = cell.value
        if cell.value_kind != "text" or _has_formula(cell) or not value or len(value) > 128:
            return False
        label = value.strip()
        if not label or label in labels or any(ch in value for ch in "\r\n\t"):
            return False
        if _decimal(label) is not None:
            return False
        labels.add(label)
    return True


def _selection_bounds(selection):
    bounds = selection.address.split(":")
    first_row, first_col = _parse_cell_reference(bounds[0])
    last_row = first_row + selection.row_count - 1
    last_col = first_col + selection.column_count - 1
    if len(bounds) > 2 or _parse_cell_reference(bounds[-1]) != (last_row, last_col):
        raise ValueError("ambiguous selection bounds")
    for index, cell in enumerate(selection.cells):
        row, col = divmod(index, selection.column_count)
        if _parse_cell_reference(cell.address) != (first_row + row, first_col + col):
            raise ValueError("nonrectangular cell addresses")
    return first_row, first_col, last_row, last_col


def _write_context(lines, selection):
    attrs = {"상태": "미확인", "기준": "선택범위내단순헤더"}

    def unknown(reason):
        lines.element(1, "맥락", {**attrs, "사유": reason})

    width = selection.column_count
    if min(width, selection.row_count) < 2:
        return unknown("insufficient_rows_or_columns")
    try:
        first_row, first_col, last_row, last_col = _selection_bounds(selection)
    except ValueError:
        return unknown("ambiguous_cell_addresses")
    cells = selection.cells
    if not _unique_labels(cells[:width]):
        return unknown("ambiguous_header_labels")
    if any(not _has_formula(c) and c.value_kind not in {"number", "boolean", "error"}
           for c in cells[width + 1:2 * width]):
        return unknown("ambiguous_header_depth")
    row_labels = cells[width::width]
    known_rows = _unique_labels(row_labels)
    attrs.update(상태="추정", 열제목상태="추정", 행항목상태="추정" if known_rows else "미확인")
    if not known_rows:
        attrs["행항목사유"] = "ambiguous_row_labels"
    lines.element(1, "맥락", attrs, opening=True)
    for col, cell in enumerate(cells[:width], first_col):
        address = _absolute_range_address(first_row + 1, col, last_row, col)
        lines.element(2, "열제목", {"원본셀": cell.address, "적용범위": address})
    if known_rows:
        for row, cell in enumerate(row_labels, first_row + 1):
            address = _absolute_range_address(row, first_col + 1, row, last_col)
            lines.element(2, "행항목", {"원본셀": cell.address, "적용범위": address})
    lines.close(1, "맥락")


_BAD_XML = re.compile(r"[^\x09\x0a\x0d\x20-\ud7ff\ue000-\ufffd\U00010000-\U0010ffff]")


def validate_xml_text(value: str) -> None:
    if _BAD_XML.search(value):
        raise ValueError("XML 1.0에서 허용되지 않는 문자가 있습니다")


def _decimal(value):
    try:
        return Decimal(value.strip())
    except (InvalidOperation, ValueError):
        return None


def normalize_excel_number_text(value: str) -> str:
    """Only native numeric cells use decimal expansion. Text preserves its spelling."""
    number = _decimal(value)
    return _plain_number(number) if number is not None and number.is_finite() else value


def _plain_number(number):
    if not number:
        return "0"
    plain = format(number, "f")
    return plain.rstrip("0").rstrip(".") if "." in plain else plain


_MAX_EXCEL_ROW = 1_048_576
_MAX_EXCEL_COLUMN = 16_384
_CELL_REFERENCE = r"\$?[A-Za-z]{1,3}\$?[1-9][0-9]*"
_BARE_SHEET = r"[A-Za-z_\u0080-\uffff][A-Za-z0-9_.\u0080-\uffff]*"
_QUOTED_SHEET = r"'(?:[^']|'')+'"
_SHEET = rf"(?:{_QUOTED_SHEET}|{_BARE_SHEET})"
_RANGE = rf"{_CELL_REFERENCE}(?:[ \t\r\n]*:[ \t\r\n]*{_CELL_REFERENCE})?"
_SHEET_BOUNDARY = r"(?<![A-Za-z0-9_.\]':])"
_OPTIONAL_SHEET = rf"(?:{_SHEET_BOUNDARY}{_SHEET}!)?"
_WORD_BOUNDARY = r"(?<![A-Za-z0-9_.])"
_A1_REFERENCE_PATTERN = re.compile(
    rf"(?<![\w.\\\]':])(?:(?P<sheet>{_SHEET})!)?(?P<start>{_CELL_REFERENCE})"
    rf"(?:[ \t\r\n]*:[ \t\r\n]*(?P<end>{_CELL_REFERENCE}))?(?![\w.#(])"
)
_POSSIBLE_NAME_PATTERN = re.compile(_BARE_SHEET)
_NUMERIC_LITERAL_PATTERN = re.compile(
    rf"(?i){_WORD_BOUNDARY}(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:E[+-]?[0-9]+)?(?![A-Za-z0-9_.])"
)
# The slash in #N/A/A1 separates the error from the next reference.
_ERROR_LITERAL_PATTERN = re.compile(r"(?i)#(?:N/A|DIV/0!|[A-Z][A-Z0-9_]*(?:[!?])?)")
_QUOTED_SHEET_PREFIX_PATTERN = re.compile(rf"{_QUOTED_SHEET}!")
_BROKEN_A1_REFERENCE_PATTERN = re.compile(rf"(?i)#REF!{_CELL_REFERENCE}(?:\s*:\s*{_CELL_REFERENCE})?(?![\w.#(])")
_DYNAMIC_REFERENCE_PATTERN = re.compile(r"(?i)\b(?:INDIRECT|OFFSET)\s*\(")
_CALCULATED_RANGE_PATTERN = re.compile(r":\s*(?:\(\s*)*@?[\w.]+\s*\(|\)\s*:")
# Mask 3-D references first so that Jan:Mar!B2 is never treated as a column range.
_UNSUPPORTED_RANGES = (
    (re.compile(rf"(?i){_SHEET_BOUNDARY}{_SHEET}\s*:\s*{_SHEET}!{_RANGE}(?![A-Za-z0-9_.#(])"),
     "three_dimensional_reference"),
    (re.compile(rf"(?i){_OPTIONAL_SHEET}{_WORD_BOUNDARY}(?:\$?[1-9][0-9]*\s*:\s*\$?[1-9][0-9]*|"
                r"\$?[A-Z]{1,3}\s*:\s*\$?[A-Z]{1,3})(?![A-Za-z0-9_.])"), "whole_row_or_column_reference"),
    (re.compile(rf"{_OPTIONAL_SHEET}{_WORD_BOUNDARY}{_CELL_REFERENCE}#"), "spill_reference"),
)
_LOCAL_NAME_FUNCTION_PATTERN = re.compile(rf"(?i){_WORD_BOUNDARY}(?:_xlfn\.)?(?P<function>LET|LAMBDA)\s*\(")
_LOCAL_PARAMETER_PREFIX = "_XLPM."


def extract_formula_reference_targets(
    formula_a1: str, current_sheet: str
) -> tuple[tuple[FormulaReferenceTarget, ...], bool]:
    targets, issues = analyze_formula_references(formula_a1, current_sheet)
    return targets, not issues


def analyze_formula_references(
    formula_a1: str, current_sheet: str
) -> tuple[tuple[FormulaReferenceTarget, ...], tuple[str, ...]]:
    occurrences, issues = _formula_reference_occurrences(formula_a1, current_sheet)
    return tuple(dict.fromkeys(item.target for item in occurrences)), issues


def _spaces(match):
    return " " * (match.end() - match.start())


def _mask(text, spans):
    chars = list(text)
    for start, end in spans:
        chars[start:end] = " " * (end - start)
    return "".join(chars)


def _mask_brackets(text):
    depth = 0
    chars = list(text)
    for index, char in enumerate(text):
        if char == "[":
            depth += 1
        if depth:
            chars[index] = " "
            if char == "]":
                depth -= 1
    return "".join(chars)


def _reference_target(match, formula, current_sheet):
    start = match.start()
    qualifier = formula[start:match.start("start")]
    sheet = match["sheet"]
    if sheet and sheet.startswith("'"):
        sheet = sheet[1:-1].replace("''", "'")
    sheet = sheet or current_sheet
    follows_book = start > 0 and formula[start - 1] == "]"
    if follows_book or "[" in qualifier or "]" in qualifier or any(ch in sheet for ch in "[]:"):
        raise ValueError("external_or_structured_reference")
    start = _parse_cell_reference(match["start"])
    end = _parse_cell_reference(match["end"]) if match["end"] else start
    top, bottom = sorted((start[0], end[0]))
    left, right = sorted((start[1], end[1]))
    address = _absolute_range_address(top, left, bottom, right)
    return FormulaReferenceTarget(sheet, address, bottom - top + 1, right - left + 1)


def _formula_reference_occurrences(formula, current_sheet):
    """Mask unsupported syntax in-place by position; never evaluate a formula."""
    if not formula.startswith("="):
        return (), ("invalid_formula",)
    text = re.sub(r'"[^"]*(?:"|$)', _spaces, formula)
    has_brackets = "[" in text
    if has_brackets:
        text = _mask_brackets(text)
    issues = {}
    # A quoted sheet can contain an error literal. A broken #REF!B2 is not sheet REF.
    outside_sheets = _QUOTED_SHEET_PREFIX_PATTERN.sub(_spaces, text)
    broken = [m.span() for m in _BROKEN_A1_REFERENCE_PATTERN.finditer(outside_sheets)]
    if broken:
        issues["invalid_a1_reference"] = None
    errors = (m.span() for m in _ERROR_LITERAL_PATTERN.finditer(outside_sheets))
    text = _mask(text, chain(broken, errors))
    if has_brackets:
        issues["external_or_structured_reference"] = None
    if _DYNAMIC_REFERENCE_PATTERN.search(text):
        issues["dynamic_reference"] = None
    if _CALCULATED_RANGE_PATTERN.search(text):
        issues["calculated_range_reference"] = None
    for pattern, issue in _UNSUPPORTED_RANGES:
        text, count = pattern.subn(_spaces, text)
        if count:
            issues[issue] = None

    occurrences = []
    for match in _A1_REFERENCE_PATTERN.finditer(text):
        start, end = match.span()
        try:
            target = _reference_target(match, formula, current_sheet)
        except ValueError as exc:
            issues[str(exc)] = None
            continue
        occurrences.append(_FormulaReferenceOccurrence(start, end, target))
        # A colon just outside this match has an unresolved endpoint.
        before = start - 1
        if before >= 0 and text[before] == "$":
            before -= 1
        while before >= 0 and text[before].isspace():
            before -= 1
        if (before >= 0 and text[before] == ":") or _NEXT_COLON.match(text, end):
            issues["calculated_range_reference"] = None

    unmatched = _mask(text, ((item.start, item.end) for item in occurrences))
    unmatched = _NUMERIC_LITERAL_PATTERN.sub(_spaces, unmatched)
    scopes = list(_local_name_scopes(text))
    for match in _POSSIBLE_NAME_PATTERN.finditer(unmatched):
        token = match[0].upper()
        if token in {"TRUE", "FALSE"} or _NEXT_CALL.match(unmatched, match.end()):
            continue
        key = token.removeprefix(_LOCAL_PARAMETER_PREFIX)
        if not any(start < match.start() < end and key in names for start, end, names in scopes):
            issues["defined_name_or_unsupported_syntax"] = None
            break
    return tuple(occurrences), tuple(issues)


_NEXT_COLON = re.compile(r"\s*:")
_NEXT_CALL = re.compile(r"\s*\(")
_CALL_DELIMITERS = re.compile(r"[(){},]")


def _local_name_scopes(text):
    for match in _LOCAL_NAME_FUNCTION_PATTERN.finditer(text):
        start = match.end()
        args = []
        depth = 1
        for token in _CALL_DELIMITERS.finditer(text, start):
            char = token[0]
            if char in "({":
                depth += 1
            elif char in ")}":
                depth -= 1
                if depth == 0:
                    # LET declares alternating arguments. LAMBDA declares all before its body.
                    declared = args[::2] if match["function"].upper() == "LET" else args
                    names = {arg.upper().removeprefix(_LOCAL_PARAMETER_PREFIX)
                             for arg in declared if _POSSIBLE_NAME_PATTERN.fullmatch(arg)}
                    if names:
                        yield match.end() - 1, token.start(), names
                    break
            elif depth == 1:
                args.append(text[start:token.start()].strip())
                start = token.end()


def _substitute(cell, sheet, budget):
    """Inline only complete, matching references, within the aggregate character limit."""
    formula = cell.formula_a1
    if formula is None or not cell.references_complete or not cell.references:
        return None
    occurrences, issues = _formula_reference_occurrences(formula, sheet)
    if issues or not occurrences:
        return None
    refs = {_key(ref): ref for ref in cell.references}
    if len(refs) != len(cell.references) or refs.keys() != {_key(o.target) for o in occurrences}:
        return None
    parts = []

    def add(piece):
        nonlocal budget
        if len(piece) > budget:
            raise _SubstitutionCharacterLimit
        parts.append(piece)
        budget -= len(piece)

    offset = 0
    for item in occurrences:
        target = item.target
        add(formula[offset:item.start])
        offset = item.end
        values = refs[_key(target)].cells
        if len(values) != target.row_count * target.column_count:
            return None
        if budget <= 0:
            raise _SubstitutionCharacterLimit
        array = len(values) > 1
        if array:
            add("{")
        for index, value in enumerate(values):
            if index:
                add(";" if index % target.column_count == 0 else ",")
            available = budget - int(array)  # reserve the closing brace
            if available < 0:
                raise _SubstitutionCharacterLimit
            literal = _scalar_literal(value, available)
            if literal is None:
                return None
            add(literal)
        if array:
            add("}")
    add(formula[offset:])
    return "".join(parts)


def _scalar_literal(cell, available):
    value = cell.value
    if cell.value_kind == "blank" and value is None:
        literal = "BLANK()"
    elif value is None:
        return None
    elif cell.value_kind == "number":
        number = _decimal(value)
        if number is None or not number.is_finite():
            return None
        if number and abs(number.adjusted()) > available:
            raise _SubstitutionCharacterLimit
        literal = _plain_number(number)
    elif cell.value_kind == "boolean":
        literal = {"true": "TRUE", "1": "TRUE", "-1": "TRUE", "false": "FALSE", "0": "FALSE"}.get(value.casefold())
    elif cell.value_kind == "error" and value.startswith("#"):
        literal = value
    elif cell.value_kind == "text":
        if 2 + len(value) + value.count('"') > available:
            raise _SubstitutionCharacterLimit
        literal = '"' + value.replace('"', '""') + '"'
    else:
        return None
    if literal is not None and len(literal) > available:
        raise _SubstitutionCharacterLimit
    return literal


def _parse_cell_reference(value: str) -> tuple[int, int]:
    match = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)", value)
    if match is None or len(match[2]) > 7:
        raise ValueError("invalid_a1_reference")
    column = 0
    for character in match.group(1).upper():
        column = (column * 26) + ord(character) - ord("A") + 1
    row = int(match.group(2))
    if not 1 <= row <= _MAX_EXCEL_ROW or not 1 <= column <= _MAX_EXCEL_COLUMN:
        raise ValueError("invalid_a1_reference")
    return row, column


def _column_name(number: int) -> str:
    characters = []
    while number:
        number, remainder = divmod(number - 1, 26)
        characters.append(chr(ord("A") + remainder))
    return "".join(reversed(characters))


def _absolute_range_address(
    start_row: int, start_column: int, end_row: int, end_column: int
) -> str:
    first = f"${_column_name(start_column)}${start_row}"
    last = f"${_column_name(end_column)}${end_row}"
    return first if first == last else f"{first}:{last}"

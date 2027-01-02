"""Static precedents. No eval, formula execution, external opens or clipboard access."""
from __future__ import annotations

from collections import Counter, defaultdict, deque
from dataclasses import dataclass
import re

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import TokenizerError
from openpyxl.formula.translate import Translator, TranslatorError

from source import Book, Cell, Key, address_of, bounds, expand, rect

MAX_TOKENS = 4096
MAX_RANGE = 2048
MAX_EDGES = 20000
MAX_SEEDS = 100
MAX_INDEX = 50000
MAX_SCAN = 5_000_000
_COLUMNS = re.compile(r"\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})")
_ROWS = re.compile(r"\$?([1-9][0-9]{0,6}):\$?([1-9][0-9]{0,6})")
_CANDIDATE = {"IF", "IFS", "IFERROR", "IFNA", "SWITCH", "CHOOSE", "INDEX", "MATCH",
              "XMATCH", "LOOKUP", "HLOOKUP", "VLOOKUP", "XLOOKUP", "FILTER",
              "SUMIF", "SUMIFS", "COUNTIF", "COUNTIFS", "AVERAGEIF", "AVERAGEIFS",
              "SUBTOTAL", "AGGREGATE", "SUMPRODUCT"}


def _split(text: str, default="") -> Key:
    sheet, bang, addr = text.rpartition("!")
    if not bang:
        return default, addr
    if sheet.startswith("'") and sheet.endswith("'"):
        sheet = sheet[1:-1].replace("''", "'")
    if "[" in sheet or "]" in sheet or "|" in sheet:
        raise ValueError("external_reference")
    if ":" in sheet:
        raise ValueError("three_dimensional_or_cross_sheet_range")
    if not sheet:
        raise ValueError("missing_sheet")
    return sheet, addr


def target(book: Book, value: str) -> Key:
    default = next(iter(book.sheets.values())) if len(book.sheets) == 1 else ""
    name, coord = _split(value.strip(), default)
    if not name or name.casefold() not in book.sheets:
        raise ValueError("target_requires_known_sheet")
    return book.sheets[name.casefold()], rect(coord)


def resolve(book: Book, current: str, raw: str, *, local_scope=False) -> Key:
    sheet, addr = _split(raw, current)
    if "[" in addr or "]" in addr:
        raise ValueError("structured_or_external_reference")
    if columns := _COLUMNS.fullmatch(addr):
        addr = f"{columns[1]}1:{columns[2]}1048576"
    elif rows := _ROWS.fullmatch(addr):
        addr = f"A{rows[1]}:XFD{rows[2]}"
    try:
        norm = rect(addr)
    except ValueError:
        if local_scope:
            # Do not attach an unrelated workbook name shadowed by a LET
            # variable or lambda parameter. Direct A1 references remain usable.
            raise ValueError("local_formula_scope")
        if "!" in raw:
            raise ValueError("unsupported_qualified_name")
        definition = (book.names.get((current.casefold(), addr.casefold()))
                      or book.names.get(("", addr.casefold())))
        if not definition or "!" not in definition:
            raise ValueError("unresolved_name_or_syntax")
        sheet, addr = _split(definition)
        if not re.fullmatch(r"\$[A-Za-z]{1,3}\$\d+(?::\$[A-Za-z]{1,3}\$\d+)?", addr):
            raise ValueError("nonstatic_defined_name")
        norm = rect(addr)
    return book.sheets.get(sheet.casefold(), sheet), norm


@dataclass
class Links:
    references: dict[str, Key]
    issues: list[str]
    functions: list[str]
    tokens: list


def whole_axis(raw):
    address = raw.rpartition("!")[2]
    return bool(_COLUMNS.fullmatch(address) or _ROWS.fullmatch(address))


def named_reference(token):
    return "!" not in token and not re.fullmatch(
        r"\$?[a-zA-Z]{1,3}\$?\d+(?::\$?[a-zA-Z]{1,3}\$?\d+)?", token
    )


_MODIFIERS = re.compile(
    r'''"(?:[^"]|"")*"|'(?:[^']|'')*'|\[[^]]*]|(?P<implicit>(?<![\w.])@)|(?P<spill>(?<=[0-9)])#(?=[\s,;+\-*/^&%=<>)]|$))''')


def _tokens_formula(formula, issues):
    """Adapt newer Excel operators for tokenization only. Never rewrite the evidence."""
    if "@" not in formula and "#" not in formula:
        return formula

    def repl(match):
        if match.lastgroup == "implicit":
            issues.append("implicit_intersection")
            return ""
        if match.lastgroup == "spill":
            issues.append("spill_reference")
            # Mark this operand as unsupported. Other explicit A1 references
            # in the same formula remain available, including the fallback.
            return "[]"
        return match[0]
    return _MODIFIERS.sub(repl, formula)


def links(book: Book, key: Key, cell: Cell, *, validating_flow=False) -> Links:
    refs, issues, funcs = {}, list(cell.issues), []
    formula = cell.formula
    if not formula:
        return Links(refs, issues, funcs, [])
    try:
        tokens = Tokenizer(_tokens_formula(formula, issues)).items
    except (TokenizerError, IndexError, ValueError, RecursionError):
        return Links({}, issues + ["unsupported_formula_syntax"], [], [])
    if len(tokens) > MAX_TOKENS:
        return Links({}, issues + ["token_limit"], [], [])
    local_scope = any(t.type == "FUNC" and t.subtype == "OPEN" and
                      t.value.upper().rsplit(".", 1)[-1] in {"LET(", "LAMBDA("} for t in tokens)
    for t in tokens:
        if t.type == "FUNC" and t.subtype == "OPEN":
            func = t.value[:-1].rsplit(".", 1)[-1].upper()
            funcs.append(func)
            if func in ("INDIRECT", "OFFSET"):
                issues.append("dynamic_reference")
        if t.type == "OPERAND" and t.subtype == "ERROR":
            issues.append("formula_error_literal")
        if t.type != "OPERAND" or t.subtype != "RANGE":
            continue
        token = t.value
        if token in refs:
            continue
        if ("xlsb_reconstructed_formulas" in book.notes
                and re.match(r"^'?SH33TJS(?:SRC|ERR|SAME)\d*'?!", token, re.I)
                and token.partition("!")[0].strip("'").casefold() not in book.sheets):
            issues.append("xlsb_unresolved_or_external_reference")
            continue
        try:
            ref = resolve(book, key[0], token, local_scope=local_scope)
        except ValueError as e:
            issues.append(str(e))
            continue
        if whole_axis(token):
            if book.source == "xml" and ref not in cell.slices and not validating_flow:
                issues.append("whole_row_or_column_not_exported")
                continue
            issues.append("whole_row_or_column_reference")
        if cell.exported is not None and ref not in cell.exported:
            # Do not treat an unrelated XML value as an explicitly captured edge.
            issues.append("reference_not_exported")
            continue
        refs[token] = ref
    if cell.exported and set(cell.exported) - set(refs.values()):
        issues.append("unmatched_exported_reference")
    return Links(refs, list(dict.fromkeys(issues)), list(dict.fromkeys(funcs)), tokens)


def _cell(book, key):
    if key in book.cells:
        return book.cells[key]
    if key[0].casefold() not in book.sheets:
        return Cell("unknown", issues=("missing_sheet",))
    if book.source == "xml":
        return Cell("unknown", issues=("not_in_export",))
    return Cell("blank")


def _base(book):
    return {"workbook": book.name, "input": book.source, "calculation": book.calc,
            "notes": list(book.notes), "recalculated_in_excel": False}


def overview(book: Book) -> dict:
    summary = {name: {"sheet": name, "formula_count": 0, "examples": [], "errors": 0}
               for name in book.sheets.values()}
    for key, cell in book.cells.items():
        item = summary[key[0]]
        if cell.formula:
            item["formula_count"] += 1
            if len(item["examples"]) < 5:
                item["examples"].append(address_of(key))
        if cell.kind == "error":
            item["errors"] += 1
    return {**_base(book), "sheets": list(summary.values())}


def _seeds(book, addresses, *, allow_empty=False):
    roots = []
    for text in addresses:
        sheet, area = target(book, text)
        group = [(sheet, pos) for pos in expand(area, MAX_SEEDS)]
        if not (allow_empty or any(key in book.cells for key in group)):
            raise ValueError("target_empty_or_missing: " + address_of(group[0]))
        for key in group:
            if key not in roots:
                roots.append(key)
            if len(roots) > MAX_SEEDS:
                raise ValueError("too_many_targets")
    return roots


class _SavedCells:
    """Bounded sparse precedents. Empty positions never become invented zeros."""
    def __init__(self, book):
        self.book = book
        self.cache = {}
        self.scanned = 0

    def within(self, sheet, area):
        key = sheet, area
        if key not in self.cache:
            if hasattr(self.book.cells, "ensure"):
                self.book.cells.ensure(sheet)
            self.scanned += len(self.book.cells)
            if self.scanned > MAX_SCAN:
                raise ValueError("sparse_scan_limit")
            left, top, right, bottom = bounds(area)
            found = []
            for cell in self.book.cells:
                if cell[0] != sheet:
                    continue
                col, row, _, _ = bounds(cell[1])
                if left <= col <= right and top <= row <= bottom:
                    found.append(cell)
                    if len(found) > MAX_RANGE:
                        raise ValueError("range_limit")
            self.cache[key] = found
        return self.cache[key]


def trace(book: Book, addresses, depth=16, limit=300, *, focus=False, selection=False) -> dict:
    from check import arithmetic_check
    from matches import exact_match
    roots = _seeds(book, addresses)
    if not roots or len(roots) > limit:
        raise ValueError("invalid_target_count")
    queue = deque((key, 0) for key in roots)
    seen = set(roots)
    nodes, edges, used_by = {}, defaultdict(list), defaultdict(set)
    saved = _SavedCells(book)
    filter_budget = [100_000]
    edge_limit = 2_000 if selection else MAX_EDGES
    total = 0
    while queue:
        key, level = queue.popleft()
        display = address_of(key)
        cell = _cell(book, key)
        parts = links(book, key, cell)
        issues = parts.issues
        if cell.reference_only:
            issues.append("xml_value_only")
        if cell.kind == "error":
            issues.append("excel_error")
        node = {"cell": display, "depth": level, "kind": cell.kind,
                "value": cell.value, "formula": cell.formula, "issues": issues}
        if parts.functions:
            node["functions"] = parts.functions
        if _CANDIDATE.intersection(parts.functions):
            node["selection"] = "possible_inputs_not_evaluated"
        if parts.references:
            node["references"] = []
        slices = cell.slices
        if cell.prior_match:
            node["exported_match_evidence"] = cell.prior_match
        if focus and level < depth and book.source == "workbook" and "selection" in node:
            from matches import select_verified_rows
            projection = select_verified_rows(book, parts, cell, filter_budget)
            if projection:
                slices, evidence = projection
                if slices:
                    node.update(match_evidence=evidence, selection="verified_rows_only")
                else:
                    node["arithmetic_check"] = evidence["result_check"]
        operands = {}
        for token, (sheet, area) in parts.references.items():
            group = {"token": token, "range": address_of((sheet, area))}
            node["references"].append(group)
            missing = None
            if level >= depth:
                missing = "depth_limit"
            elif sheet.casefold() not in book.sheets:
                missing = "missing_sheet"
            elif selection and whole_axis(token):
                missing = "whole_row_or_column_reference"
            elif selection and named_reference(token):
                # The desktop selection follows explicit A1 addresses only.
                missing = "unsupported_defined_name"
            else:
                try:
                    if (sheet, area) in slices:
                        group["coverage"] = ("saved_nonempty_cells_only" if whole_axis(token)
                                             else "partial_inputs_only" if "partial_input_set" in cell.issues
                                             else "filtered_inputs_only")
                        cells = slices[sheet, area]
                    elif whole_axis(token):
                        group["coverage"] = "saved_nonempty_cells_only"
                        cells = saved.within(sheet, area)
                    else:
                        cells = [(sheet, a) for a in expand(area, MAX_RANGE)]
                except ValueError as exc:
                    missing = str(exc)
                else:
                    if total + len(cells) > edge_limit:
                        missing = "edge_limit"
                    elif len(seen) + sum(x not in seen for x in cells) > limit:
                        missing = "node_limit"
            if missing:
                group["unresolved"] = missing
                issues.append(missing)
                continue
            total += len(cells)
            group["cells"] = [address_of(x) for x in cells]
            operands[token] = [_cell(book, k) for k in cells]
            for k in cells:
                if k not in seen:
                    seen.add(k)
                    queue.append((k, level + 1))
                linked = address_of(k)
                edges[display].append(linked)
                used_by[linked].add(display)
        if not slices and cell.formula and not set(issues) - {"missing_cache", "excel_error", "single_cell_array_lookup"}:
            check = arithmetic_check(parts.tokens, operands, cell)
            if check is not None:
                node["arithmetic_check"] = check
            if "selection" in node:
                evidence = exact_match(parts.tokens, operands, parts.references, cell)
                if evidence and evidence.get("result_check", {}).get("comparison") == "differs":
                    node["arithmetic_check"] = evidence["result_check"]
                elif evidence is not None:
                    node["selection"] = ("candidate_rows_for_error" if cell.kind == "error"
                                         else "exact_match_saved_values")
                    node["match_evidence"] = evidence
        if cell.prior_difference is not None and not (node.get("arithmetic_check") or node.get("match_evidence")):
            node["arithmetic_check"] = {
                "basis": "prior_xml_not_rechecked", "computed": cell.prior_difference,
                "comparison": "prior_difference_not_rechecked",
            }
            issues.append("prior_difference_not_rechecked")
        elif node.get("arithmetic_check", {}).get("comparison") == "differs" and issues:
            issues.append("saved_result_differs")
        node["issues"] = list(dict.fromkeys(issues))
        nodes[display] = node

    cycles = _cycles(edges, nodes, used_by)
    problems = Counter(issue for n in nodes.values() for issue in n["issues"])
    targets = list(map(address_of, roots))
    differences = []
    for name, node in nodes.items():
        comparison = node.get("arithmetic_check") or node.get("match_evidence", {}).get("result_check", {})
        if comparison.get("comparison") == "differs":
            differences.append({"cell": name, "saved": node["value"], "computed": comparison["computed"]})
        elif comparison.get("comparison") == "prior_difference_not_rechecked":
            differences.append({"cell": name, "saved": node["value"], "computed": comparison["computed"],
                                "basis": "prior_xml_not_rechecked"})
    return {**_base(book), "targets": targets, "pattern_exceptions": _patterns(book, roots),
            "error_paths": _error_paths(targets, nodes, edges), "differences": differences,
            "nodes": list(nodes.values()), "issues": dict(problems),
            "cycles": cycles,
            "shared_inputs": {x: sorted(parents) for x, parents in used_by.items() if len(parents) > 1}}


def _translated(book, origin, destination):
    """Compare only ordinary static A1 formulas. Never write the inferred formula."""
    cell = _cell(book, origin)
    if not cell.formula:
        return None
    parts = links(book, origin, cell)
    if not parts.references or set(parts.issues) - {"missing_cache"}:
        return None
    try:
        # Exclude defined names, even if they resolved to a static address.
        for token in parts.references:
            rect(_split(token)[1])
        return Translator(cell.formula, origin=origin[1]).translate_formula(destination[1])
    except (TranslatorError, TokenizerError, ValueError, IndexError, RecursionError):
        return None


def _patterns(book, roots):
    """A manual override may be intentional. Report a candidate, not a repair."""
    coords = {(sheet, *bounds(addr)[:2]): (sheet, addr) for sheet, addr in roots}
    found = []
    for (sheet, col, row), key in coords.items():
        cell = _cell(book, key)
        if cell.reference_only or cell.kind == "unknown" or set(cell.issues) - {"missing_cache"}:
            continue
        for dx, dy, axis in ((0, 1, "rows"), (1, 0, "columns")):
            first = coords.get((sheet, col - dx, row - dy))
            last = coords.get((sheet, col + dx, row + dy))
            if first is None or last is None:
                continue
            prediction = _translated(book, first, key)
            if not prediction or prediction == cell.formula or prediction != _translated(book, last, key):
                continue
            # Anchored references such as =Rates!$B$2 can legitimately be
            # identical in both neighbors and still expose a missing formula.
            found.append({"cell": address_of(key), "axis": axis,
                          "neighbors": [address_of(first), address_of(last)],
                          "kind": "different_formula" if cell.formula else
                                  "blank" if cell.kind == "blank" else "constant",
                          "neighbor_formula_at_cell": prediction})
    return found


def _error_paths(targets, nodes, edges):
    """Shortest same-error chains, with static edges explicitly marked as candidates."""
    paths = []
    for target in targets:
        if nodes[target]["kind"] != "error":
            continue
        error = nodes[target]["value"]
        seen = {target}
        queue = deque([[target]])
        while queue and len(paths) < 32:
            path = queue.popleft()
            origin = path[-1]
            linked = [k for k in edges[origin]
                      if nodes[k]["kind"] == "error" and nodes[k]["value"] == error]
            # A cancelled order can have the same error as a contributing
            # order. It remains in the static graph, never in this error path.
            selected = nodes[origin].get("match_evidence", {}).get("contributing_cells")
            if selected is not None:
                selected = set(selected)
                linked = [k for k in linked if k in selected]
            if not linked:
                paths.append({"error": error, "path": path, "last_observed_cell": origin,
                              "basis": "same_error_on_static_references"})
            for k in linked:
                if k not in seen:
                    seen.add(k)
                    queue.append([*path, k])
    return paths


def _cycles(edges, nodes, used_by):
    """Keep example paths, then find every cyclic cell using reverse finish order."""
    done, active, found = {}, {}, []
    for first in nodes:
        if first in done:
            continue
        stack = [(first, iter(edges[first]))]
        active[first] = 0
        while stack:
            origin, children = stack[-1]
            child = next(children, None)
            if child is None:
                stack.pop()
                done[origin] = None
                del active[origin]
                continue
            if child in active:
                if len(found) < 16:
                    found.append([item[0] for item in stack[active[child]:]] + [child])
            elif child not in done:
                active[child] = len(stack)
                stack.append((child, iter(edges[child])))
    if not found:
        return found

    # A branch can re-enter a finished sibling in the same cycle. Back-edge
    # paths alone miss that branch. Only mark strongly connected components.
    seen = set()
    for first in reversed(done):
        if first in seen:
            continue
        component = [first]
        seen.add(first)
        for child in component:
            for parent in used_by.get(child, ()):
                if parent not in seen:
                    component.append(parent)
                    seen.add(parent)
        if len(component) == 1 and first not in edges[first]:
            continue
        for name in component:
            node = nodes[name]
            if "cycle" not in node["issues"]:
                node["issues"].append("cycle")
            node.pop("arithmetic_check", None)
            node.pop("exported_match_evidence", None)
            if "selection" in node:
                node.pop("match_evidence", None)
                node["selection"] = "possible_inputs_not_evaluated"
    return found


def impact(book: Book, addresses, depth=16, limit=300):
    """Index static rectangles without expanding ranges like A1:XFD1048576."""
    roots = _seeds(book, addresses, allow_empty=book.source == "workbook")
    if not roots or len(roots) > limit:
        raise ValueError("invalid_target_count")
    incoming, warnings = defaultdict(list), Counter()
    count = 0
    for key, cell in book.cells.items():
        if not cell.formula:
            continue
        parts = links(book, key, cell)
        warnings.update(parts.issues)
        for sheet, span in set(parts.references.values()):
            count += 1
            if count > MAX_INDEX:
                raise ValueError("impact_index_limit")
            incoming[sheet].append((bounds(span), key))
    queue = deque((key, 0) for key in roots)
    seen = set(roots)
    out = []
    queries = 0
    while queue:
        key, level = queue.popleft()
        col, row, _, _ = bounds(key[1])
        for (l, t, r, b), parent in incoming[key[0]]:
            queries += 1
            if queries > MAX_SCAN:
                warnings["impact_scan_limit"] += 1
                queue.clear()
                break
            if parent in seen or not (l <= col <= r and t <= row <= b):
                continue
            if level >= depth or len(seen) >= limit:
                warnings["impact_limit"] += 1
                continue
            seen.add(parent)
            out.append({"cell": address_of(parent), "via": address_of(key),
                        "distance": level + 1, "formula": book.cells[parent].formula})
            queue.append((parent, level + 1))
    return {**_base(book), "sources": list(map(address_of, roots)), "possible_dependents": out,
            "scope": "static_only_one_shortest_path_per_cell", "issues": dict(warnings)}

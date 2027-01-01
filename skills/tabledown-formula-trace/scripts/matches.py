"""Explain a narrow subset of exact lookups and conditional aggregates.

Keep the complete static graph. Never infer a match for approximate lookups,
wildcards, mixed types, missing keys, nested calculations or a missing cache.
"""
from __future__ import annotations

from decimal import Decimal, DecimalException, localcontext
import re

from check import _num, _one, compare_number
from source import Cell, address_of, bounds, expand

FILTER_FUNCTIONS = frozenset({
    "SUMIF", "SUMIFS", "COUNTIF", "COUNTIFS", "VLOOKUP", "XLOOKUP", "INDEX"
})


def _require(ok):
    if not ok:
        raise ValueError


def _call(tokens):
    """Split a single call on top-level argument separators only."""
    _require(tokens[0].type == "FUNC" and tokens[0].subtype == "OPEN")
    _require(tokens[-1].type == "FUNC" and tokens[-1].subtype == "CLOSE")
    level = 0
    args = [[]]
    for t in tokens[1:-1]:
        level += (t.subtype == "OPEN") - (t.subtype == "CLOSE")
        _require(level >= 0)
        if not level and t.type == "SEP" and t.subtype == "ARG":
            args.append([])
        else:
            args[-1].append(t)
    _require(level == 0)
    return tokens[0].value[:-1].upper().removeprefix("_XLFN."), args


def _scalar(tokens, inputs):
    t = _one(tokens)
    _require(t.type == "OPERAND")
    if t.subtype == "NUMBER":
        return Cell("number", t.value)
    if t.subtype == "TEXT":
        return Cell("text", t.value[1:-1].replace('""', '"'))
    _require(t.subtype == "RANGE")
    return _one(inputs[t.value])


def _literal(tokens, choices):
    t = _one(tokens)
    return t.type == "OPERAND" and t.subtype in ("NUMBER", "LOGICAL") and t.value.upper() in choices


def _key(cell):
    if cell.kind == "number":
        return "number", _num(cell.value)
    _require(cell.kind == "text")
    text = cell.value
    # Exclude Excel criteria operators, wildcard syntax, locale-sensitive
    # numbers/dates and whitespace normalization. Never fold distinct codes.
    _require(0 < len(text) <= 255 and text == text.strip())
    _require(not any(c in text for c in "<>=*?~") and not re.fullmatch(r"[\d.,+/: -]+", text))
    _require(text.upper() not in ("TRUE", "FALSE"))
    return "text", text


def _compare(needle, candidate):
    kind, wanted = _key(needle)
    actual_kind, actual = _key(candidate)
    _require(actual_kind == kind)
    if kind == "text" and actual != wanted:
        _require(actual.casefold() != wanted.casefold())
    return actual == wanted


def _explain(tokens, inputs, ranges, cell, *, projected=None):
    offsets = None

    def grid(arg, *, column=True, v_index=None):
        nonlocal offsets
        token = _one(arg)
        _require(token.type == "OPERAND" and token.subtype == "RANGE")
        sheet, span = ranges[token.value]
        l, top, r, bottom = bounds(span)
        _require(not column or l == r)
        values = inputs[token.value]
        if projected is not None:
            # Check the surviving keys and amounts at their real offsets.
            # No absent row is treated as a blank or a known non-match.
            keys, searched = projected
            _require(bottom - top + 1 == searched)
            positions = keys[sheet, span]
            columns = [l]
            if v_index is not None:
                _require(1 <= v_index <= r - l + 1)
                if v_index != 1:
                    columns.append(l + v_index - 1)
            rc = [(b[1] - top, b[0]) for _, pos in positions for b in [bounds(pos)]]
            if offsets is None:
                offsets = sorted(set(i for i, _ in rc))
            _require(rc == [(i, c) for i in offsets for c in columns])
            return list(zip(map(address_of, positions), values, strict=True)), len(columns)
        coords = [address_of((sheet, pos)) for pos in expand(span, len(values))]
        return list(zip(coords, values, strict=True)), r - l + 1

    def vector(arg):
        return grid(arg)[0]

    name, args = _call(tokens)
    lookup = name in ("XLOOKUP", "VLOOKUP", "INDEX")
    if name == "XLOOKUP":
        _require(3 <= len(args) <= 6)
        _require(len(args) < 5 or not args[4] or _literal(args[4], {"0"}))
        _require(len(args) < 6 or not args[5] or _literal(args[5], {"1"}))
        criteria = [(vector(args[1]), _scalar(args[0], inputs))]
        results = vector(args[2])
    elif name == "VLOOKUP":
        _require(len(args) == 4 and _literal(args[3], {"FALSE", "0"}))
        index = _one(args[2])
        _require(index.subtype == "NUMBER" and index.value.isdigit())
        region, width = grid(args[1], column=False, v_index=int(index.value))
        col = int(index.value) if projected is None else width
        _require(1 <= col <= width)
        criteria = [(region[::width], _scalar(args[0], inputs))]
        results = region[col - 1::width]
    elif name == "INDEX":
        _require(len(args) == 2)
        fn, match = _call(args[1])
        _require(fn == "MATCH" and len(match) == 3 and _literal(match[2], {"0"}))
        criteria = [(vector(match[1]), _scalar(match[0], inputs))]
        results = vector(args[0])
        name = "INDEX/MATCH"
    elif name in ("SUMIF", "SUMIFS", "COUNTIF", "COUNTIFS"):
        if name == "SUMIF":
            _require(len(args) in (2, 3))
            results = vector(args[-1] if len(args) == 3 else args[0])
            args = args[:2]
        elif name == "SUMIFS":
            results = vector(args[0])
            args = args[1:]
        else:
            _require(name != "COUNTIF" or len(args) == 2)
            results = None
        _require(2 <= len(args) <= 32 and len(args) % 2 == 0)
        criteria = [(vector(x), _scalar(y, inputs)) for x, y in zip(args[::2], args[1::2])]
    else:
        return None

    n = len(criteria[0][0])
    _require(results is None or len(results) == n)
    _require(all(len(column) == n for column, _ in criteria))
    matched = []
    for i in range(n):
        if all(_compare(needle, column[i][1]) for column, needle in criteria):
            matched.append(i)
    info = {"function": name, "basis": "exact_match_saved_values", "searched": n,
            "match_count": len(matched), "criteria": [c.value for _, c in criteria]}
    chosen = matched[:1] if lookup else matched
    info["matched_keys"] = [[column[i][0] for column, _ in criteria] for i in chosen]
    if results is not None:
        info["contributing_cells"] = [results[i][0] for i in chosen]
    if lookup and not chosen:
        info["status"] = "no_exact_match"
        return info
    if lookup and len(matched) > 1:
        info["status"] = "first_of_multiple_matches"
    if results is None:
        value = Decimal(len(chosen))
    else:
        if not all(results[i][1].kind == "number" for i in chosen):
            return info
        value = sum((_num(results[i][1].value) for i in chosen), Decimal(0))
    if cell.kind in ("number", "uncached"):
        info["result_check"] = compare_number(value, cell)
    return info


def exact_match(tokens, inputs, ranges, cell):
    if len(tokens) > 256:
        return None
    try:
        with localcontext() as ctx:
            ctx.prec, ctx.Emax, ctx.Emin = 34, 308, -308
            return _explain([t for t in tokens if t.type != "WHITE-SPACE"], inputs, ranges, cell)
    except (IndexError, KeyError, TypeError, ValueError, DecimalException):
        return None


def consistent_subset(book, parts, cell, slices, prior):
    """Check a filtered graph internally, without attesting to the excluded rows."""
    try:
        _require(len(parts.tokens) <= 256 and cell.kind == "number")
        ranges = parts.references
        positions = {k: sorted(v, key=lambda x: bounds(x[1])[1::-1]) for k, v in slices.items()}
        inputs = {t: [book.cells[p] for p in positions[ref]] for t, ref in ranges.items()}
        with localcontext() as ctx:
            ctx.prec, ctx.Emax, ctx.Emin = 34, 308, -308
            check = _explain([t for t in parts.tokens if t.type != "WHITE-SPACE"],
                             inputs, ranges, cell, projected=(positions, prior["searched"]))
        _require(check and check.get("result_check", {}).get("comparison") == "agrees")
        _require(check["searched"] == check["match_count"] > 0)
        lookup = check["function"] in ("XLOOKUP", "INDEX/MATCH", "VLOOKUP")
        _require(check["match_count"] == (1 if lookup else prior["match_count"]))
        multiple = lookup and prior["match_count"] > 1
        _require(prior.get("status") == ("first_of_multiple_matches" if multiple else None))
        ids = check.get("contributing_cells") or [k for row in check["matched_keys"] for k in row]
        return set(ids) == set(prior["contributing_cells"])
    except (IndexError, KeyError, TypeError, ValueError, DecimalException):
        return False


def select_verified_rows(book, parts, cell, budget):
    """Keep only relevant keys and amounts when an exact match reproduces the saved number.

    Use only for XML. The JSON audit keeps every candidate. Bound the local work
    separately from the number of cells handed to an AI. Never fold whole axes,
    an incomplete result, or a partial match into a smaller apparent total.
    """
    if cell.kind != "number" or set(parts.issues) - {"single_cell_array_lookup"}:
        return None
    if not parts.functions or parts.functions[0] not in FILTER_FUNCTIONS:
        return None
    cost = 0
    for sheet, span in parts.references.values():
        if sheet.casefold() not in book.sheets:
            return None
        left, top, right, bottom = bounds(span)
        cost += (right - left + 1) * (bottom - top + 1)
    if cost < 32 or cost > budget[0]:
        return None
    budget[0] -= cost
    inputs, cells, keep = {}, {}, set()
    for token, ref in parts.references.items():
        sheet, span = ref
        keys = [(sheet, pos) for pos in expand(span, cost)]
        vals = [book.cells.get(k) for k in keys]
        if any(v is None or v.issues or v.kind not in ("text", "number") for v in vals):
            return None
        cells[ref] = keys
        inputs[token] = vals
        if len(keys) == 1:
            keep.add(address_of(keys[0]))
    evidence = exact_match(parts.tokens, inputs, parts.references, cell)
    if evidence and evidence.get("result_check", {}).get("comparison") == "differs":
        # The workbook check is useful even when we cannot show every row.
        # A stale result must never produce a list of verified contributors.
        return {}, {"result_check": evidence["result_check"]}
    if not evidence or evidence.get("result_check", {}).get("comparison") != "agrees":
        return None
    if not evidence["match_count"]:
        return None
    keep.update(evidence.get("contributing_cells", ()))
    keep.update(k for row in evidence["matched_keys"] for k in row)
    chosen = {ref: [k for k in keys if address_of(k) in keep] for ref, keys in cells.items()}
    if len(keep) * 2 >= cost or not all(chosen.values()):
        return None
    prior = {**evidence, "contributing_cells": evidence.get("contributing_cells") or
             [k for row in evidence["matched_keys"] for k in row]}
    if not consistent_subset(book, parts, cell, chosen, prior):
        return None
    return chosen, evidence

"""Explain a narrow subset of exact lookups and conditional aggregates.

Keep the complete static graph. Never infer a match for approximate lookups,
wildcards, mixed types, missing keys, nested calculations or a missing cache.
"""
from __future__ import annotations

from decimal import Decimal, DecimalException, localcontext
import re

from check import _num, _one, compare_number
from source import Cell, address_of, bounds, expand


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


def _explain(tokens, inputs, ranges, cell):
    def grid(arg, *, column=True):
        token = _one(arg)
        _require(token.type == "OPERAND" and token.subtype == "RANGE")
        sheet, span = ranges[token.value]
        l, _, r, _ = bounds(span)
        _require(not column or l == r)
        values = inputs[token.value]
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
        region, width = grid(args[1], column=False)
        index = _one(args[2])
        _require(index.subtype == "NUMBER" and index.value.isdigit() and 1 <= int(index.value) <= width)
        criteria = [(region[::width], _scalar(args[0], inputs))]
        results = region[int(index.value) - 1::width]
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

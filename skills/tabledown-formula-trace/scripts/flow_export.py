"""Build small XML evidence graphs and locate cells by their axis labels."""

from __future__ import annotations

import re
import unicodedata
from collections import defaultdict
from functools import lru_cache

from flow_context import (
    _BASIS,
    _CHANNEL,
    _CHANNEL_TITLE,
    _EN_MONTHS,
    _MONEY,
    _UNIT,
    NEAR,
    SECTION_ROWS,
    Flow,
    Label,
    Step,
    address,
    cycle_keys,
    flow_xml,
    infer_labels,
    months,
    point,
)
from graph import MAX_EDGES, _split, links, named_reference, trace, whole_axis
from matches import FILTER_FUNCTIONS
from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import TokenizerError
from openpyxl.utils.cell import quote_sheetname
from source import MAX_FORMULA, Cell, _xml_cell, address_of, bounds, rect


def _xlsb_sheet_name(name):
    """Qualify a decoded sheet name as Excel does for A1-style references."""
    # Excel accepts these punctuation and currency marks after the first
    # letter (e.g. 가격₩), but quotes names beginning with them.
    if (not re.fullmatch(r"[^\W\d][\w.·₩€]*", name)
            or name.upper() in {"TRUE", "FALSE", "R", "C", "RC"}):
        return quote_sheetname(name)
    # R/C prefixes can be parsed as relative references even with a suffix.
    prefix = re.match(r"(?:RC|R|C)([0-9]+)(?![0-9.])", name, re.I | re.ASCII)
    if prefix and 1 <= int(prefix[1]) <= 1048576:
        return quote_sheetname(name)
    # A1.B2 and A1..B2 are also range spellings. Respect workbook bounds.
    for part in re.split(r"\.+", name, maxsplit=2)[:2]:
        match = re.fullmatch(r"([A-Za-z]{1,3})([0-9]+)", part)
        if not match:
            return name
        try:
            bounds(match[1] + match[2].lstrip("0"))
        except ValueError:
            return name
    return quote_sheetname(name)


def _xlsb_formula(formula, sheets):
    """Adjust only local A1 operands in a formula rebuilt from binary tokens."""
    if not formula or "!" not in formula:
        return formula
    try:
        tokens = Tokenizer(formula)
    except (TokenizerError, IndexError):
        return formula
    if tokens.render() != formula:
        return formula
    for token in tokens.items:
        if token.subtype != "RANGE" or "!" not in token.value:
            continue
        try:
            name, address = _split(token.value)
            bounds(address)
        except ValueError:
            continue
        if sheets.get(name.casefold()) == name:
            token.value = _xlsb_sheet_name(name) + "!" + address
    rendered = tokens.render()
    return rendered if len(rendered) <= MAX_FORMULA else formula


def _key(text):
    sheet, pos = _split(text)
    return sheet, rect(pos)


def _label_reader(book):
    @lru_cache(maxsize=64000)
    def get(sheet, r, c):
        cell = book.cells.get((sheet, address(r, c)))
        if not cell:
            return None
        if cell.kind in {"text", "date_or_time"}:
            return cell.value
        # Numeric data blocks accidental carry from the preceding month.
        return False

    return get


def _caption_reader(book):
    get = _label_reader(book)

    @lru_cache(maxsize=3200)
    def captions(sheet, addr, percent):
        return infer_labels(*point(addr), lambda r, c: get(sheet, r, c), percent=percent)

    return captions


def describe_selections(book, selections):
    """Keep the workbook and bounded title lookups, never another range's graph."""
    if book.source != "workbook":
        raise ValueError("selection_requires_workbook")
    captions = _caption_reader(book)
    return [describe(book, targets, 5, 200, selection=True, captions=captions)
            for targets in selections]


def describe(book, targets, depth, limit, *, selection=False, captions=None):
    # Preserve all static inputs in selection mode, even when a lookup or
    # aggregate can be verified from a smaller subset of matching rows.
    result = trace(book, targets, depth, limit, focus=not selection, selection=selection)
    if selection and sum(len(n["value"] or "") + len(n["formula"] or "")
                         for n in result["nodes"]) > 240_000:
        raise ValueError("flow_text_limit")
    binary = "xlsb_reconstructed_formulas" in book.notes
    if captions is None:
        captions = _caption_reader(book)
    steps = []
    for node in result["nodes"]:
        key = sheet, addr = _key(node["cell"])
        percent = book.percentages.get(key, False) if node["kind"] == "number" else None
        if book.source == "xml":
            labels = book.labels.get(key, ())
        else:
            labels = captions(sheet, addr, percent)
        inputs = {}
        names = []
        scope = None
        for ref in node.get("references", []):
            if "cells" not in ref:
                continue
            inputs.update(dict.fromkeys(_key(s) for s in ref["cells"]))
            token = ref["token"]
            if ref.get("coverage") == "saved_nonempty_cells_only":
                scope = "저장된셀만"
            elif ref.get("coverage") == "filtered_inputs_only":
                scope = "일치행만"
            elif ref.get("coverage") == "partial_inputs_only":
                scope = "일부입력"
            if whole_axis(token):
                continue
            if named_reference(token):
                names.append((token, _key(ref["range"])))
        evidence = node.get("match_evidence", {})
        if scope == "일치행만" and "cycle" not in node["issues"]:
            evidence = node.get("exported_match_evidence", evidence)
        chosen = evidence.get("contributing_cells", [])
        if not chosen:
            chosen = [x for row in evidence.get("matched_keys", []) for x in row]
        issues = list(node["issues"])
        if node.get("selection") == "candidate_rows_for_error":
            chosen = []
        matched = tuple(dict.fromkeys(_key(c) for c in chosen))
        check = node.get("arithmetic_check", evidence.get("result_check", {}))
        if not set(matched).issubset(inputs) or (
            evidence and any("unresolved" in ref for ref in node.get("references", []))
        ):
            matched, evidence, check = (), {}, {}
        # A large range can be omitted before row projection, leaving only
        # the criteria. Preserve a separate stale-result check if available.
        limited_filter = (
            not selection and scope is None and inputs and not check
            and node.get("functions") and node["functions"][0] in FILTER_FUNCTIONS
            and any(ref.get("unresolved") in {"range_limit", "node_limit", "edge_limit"}
                    for ref in node.get("references", ()))
        )
        if (scope == "일치행만" and not matched) or limited_filter:
            scope = "일부입력"
            issues.append("partial_input_set")
        steps.append(
            Step(
                key,
                node["depth"],
                node["kind"],
                node["value"],
                _xlsb_formula(node["formula"], book.sheets)
                if binary and book.source == "workbook" else node["formula"],
                tuple(inputs),
                labels,
                tuple(dict.fromkeys(issues)),
                tuple(names),
                matched,
                check.get("comparison"),
                scope,
                evidence.get("searched"),
                evidence.get("match_count"),
                evidence.get("status"),
                check.get("computed")
                if check.get("comparison") in ("differs", "prior_difference_not_rechecked")
                else None,
                sheet in book.hidden,
                percent=percent is True,
            )
        )
    calc = book.calc[0] if book.calc else {}
    status = "calculation_incomplete" if "calculation_incomplete" in book.notes else "freshness_unverified"
    source = "저장된셀값" if book.source == "workbook" else "수식XML"
    flags = sorted(book.flow_flags)
    if "multiple_xml_exports_not_one_snapshot" in book.notes:
        flags.append("multiple_snapshots")
    return flow_xml(
        Flow(tuple(steps), tuple(flags), cycle_keys(steps)),
        book.name,
        source,
        status,
        mode=calc.get("mode", "unknown"),
        calc=calc.get("state", "unavailable"),
        recalc=any(c.get("recalc_requested") for c in book.calc),
        binary=binary,
    )


def _normal(text):
    return "".join(unicodedata.normalize("NFC", text).casefold().split())


# A percentage next to profit can also be growth, share or a target.
# Only expand a margin query for an independently checked profit / sales pair.
_MARGINS = {"매출이익률", "매출총이익률", "영업이익률", "당기순이익률", "순이익률"}
_OPERAND = r"\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}"
_DIVISION = re.compile(rf"=\s*\+?\s*{_OPERAND}\s*/\s*{_OPERAND}\s*")


def _margin_basis(book, key, cell, labels, metric, get):
    from check import arithmetic_check

    if (
        not cell.formula or not _DIVISION.fullmatch(cell.formula)
        or "multiple_xml_exports_not_one_snapshot" in book.notes
        or "calculation_incomplete" in book.notes
    ):
        return None
    parts = links(book, key, cell)
    if parts.issues or len(parts.references) != 2:
        return None
    numerator, denominator = parts.references.values()
    if key in (numerator, denominator) or numerator == denominator:
        return None
    if point(numerator[1])[0] != point(key[1])[0] or point(numerator[1])[1] != point(denominator[1])[1]:
        return None
    operands = {}
    inputs = []
    for token, ref in parts.references.items():
        value = book.cells.get(ref)
        if (
            not value or value.kind != "number" or value.reference_only
            or book.percentages.get(ref, False) is not False
        ):
            return None
        operands[token] = [value]
        inputs.append(
            book.labels.get(ref, ()) if book.source == "xml"
            else infer_labels(*point(ref[1]), lambda r, c: get(key[0], r, c))
        )
    check = arithmetic_check(parts.tokens, operands, cell)
    if not check or check["comparison"] != "agrees":
        return None

    def select(items, *roles):
        return {h for h in items if h.role in roles}

    profit, sales = inputs
    # Compare source addresses as well as text. Repeated month names in
    # neighbouring reports are not evidence that the sections coincide.
    axes = ("그룹", "기간", "구분")
    scales = select(profit, "단위")
    if len(scales) != 1:
        return None
    for heading in scales:
        unit = _UNIT.fullmatch(heading.text)
        if not unit or not _MONEY.fullmatch(unit[1]):
            return None
    if (
        not select(labels, "기간")
        or not select(labels, *axes) == select(profit, *axes) == select(sales, *axes)
        or scales != select(sales, "단위")
        or select(labels, "항목") != select(profit, "항목")
        or {_normal(h.text) for h in select(profit, "항목")} != {metric[:-1]}
        or {_normal(h.text) for h in select(sales, "항목")} not in ({"매출"}, {"매출액"})
    ):
        return None
    return {"numerator": numerator[1], "denominator": denominator[1]}


def search(book, sheet, query, area=None):
    """Find intersections of real label cells. Do not assign equivalence to plan and forecast."""
    title = book.sheets.get(sheet.casefold())
    if not title:
        raise ValueError("unknown_worksheet")

    def search_term(word):
        term = _normal(word)
        number = _EN_MONTHS.get(term.removesuffix("."))
        return f"{number}월" if number else term

    terms = list(dict.fromkeys(search_term(t) for t in query.split()))
    if not 1 <= len(terms) <= 8 or len(query) > 120:
        raise ValueError("use_one_to_eight_short_terms")
    raw_terms = terms
    margins = {1 << i: t for i, t in enumerate(terms) if t in _MARGINS}
    terms = [re.compile((r"(?<!\d)0?" if re.fullmatch(r"[1-9]월", t) else "") + re.escape(t)) for t in terms]
    if hasattr(book.cells, "ensure"):
        book.cells.ensure(title)
    left, top, right, bottom = bounds(area) if area else (1, 1, 16384, 1048576)
    get = _label_reader(book)
    rows, cols = defaultdict(int), defaultdict(int)
    full = (1 << len(terms)) - 1
    month_query = any(months(t) for t in raw_terms)

    def bits(value):
        norm = _normal(value)
        if month_query:
            # Search inside existing captions such as "Sales Jul" without
            # treating a free-form phrase as a period for reference checks.
            aliases = months(value)
            for word in re.findall(r"\b[a-z]{3,9}\b", value.casefold()):
                if number := _EN_MONTHS.get(word):
                    aliases.add(number)
            norm += " " + " ".join(f"{m}월" for m in aliases)
        return sum(1 << i for i, term in enumerate(terms) if term.search(norm))

    # A sheet about margins may contain the original amounts and other ratios.
    # It cannot, by itself, identify a particular profit / sales calculation.
    base = bits(title) & ~sum(margins)
    percent_mask = bits("%")
    for (name, coord), cell in book.cells.items():
        if (
            name != title
            or cell.kind not in ("text", "date_or_time")
            or not cell.value
            or len(cell.value) > 64
        ):
            continue
        mask = bits(cell.value)
        # Use exact profit headings only to shortlist possible margin cells.
        # The final match still requires the percentage and both inputs.
        if margins:
            for bit, metric in margins.items():
                if _normal(cell.value) == metric[:-1]:
                    mask |= bit
        if mask:
            r, c = point(coord)
            for i in range(SECTION_ROWS + 1):
                rows[r + i] |= mask
            for i in range(NEAR + 1):
                cols[c + i] |= mask
    matches, checked, reason = [], 0, None
    for (name, coord), cell in book.cells.items():
        if name != title or not (cell.formula or cell.kind == "number"):
            continue
        r, c = point(coord)
        if not (left <= c <= right and top <= r <= bottom):
            continue
        percent = book.percentages.get((name, coord), False) if cell.kind == "number" else None
        mask = base | (percent_mask if percent else 0)
        if book.source != "xml" and mask | rows.get(r, 0) | cols.get(c, 0) != full:
            continue
        checked += 1
        if checked > 12000:
            reason = "scan_limit"
            break
        labels = (
            book.labels.get((title, coord), ())
            if book.source == "xml"
            else infer_labels(r, c, lambda y, x: get(title, y, x), percent=percent)
        )
        # A broad sheet name must not override an explicit month or basis.
        for i, term in enumerate(raw_terms):
            if not base & (1 << i):
                continue
            if (
                months(term)
                and any(months(h.text) for h in labels)
                or _BASIS.search(term)
                and any(_BASIS.search(h.text) for h in labels)
                or _CHANNEL.search(term)
                and any(_CHANNEL.search(h.text) for h in labels)
            ):
                mask &= ~(1 << i)
        for h in labels:
            # "채널별 매출 - 외부몰" identifies the channel for this whole
            # section. Its title cannot turn every expense into a sales hit.
            group = _CHANNEL_TITLE.fullmatch(h.text) if h.role == "그룹" else None
            text = group[1] if group else h.text
            found = bits(text)
            for bit, metric in margins.items():
                if not found & bit:
                    continue
                # A change in margin is a different measure. Keep direct
                # searches for the qualifier, e.g. "매출이익률 증감".
                caption = re.sub(r"(?:[%％]|\([%％]\)|\[[%％]\])$", "", _normal(text))
                if caption != metric and caption.removeprefix(metric) not in raw_terms:
                    found &= ~bit
            mask |= found
        basis = None
        if mask != full:
            metric = margins.get(full ^ mask)
            if not metric or not percent:
                continue
            basis = _margin_basis(book, (name, coord), cell, labels, metric, get)
            if not basis:
                continue
        if len(matches) >= 24:
            reason = "match_limit"
            break
        matches.append(
            dict(
                cell=address_of((name, coord)),
                headings={h.address: h.text for h in labels},
                formula=bool(cell.formula),
            )
        )
        if percent:
            matches[-1]["display_unit"] = "%"
        if basis:
            matches[-1]["ratio_basis"] = basis
    result = dict(sheet=title, matches=matches, partial=reason is not None)
    if reason:
        result["partial_reason"] = reason
    return result


def _ids(item, key):
    return (item.get(key) or "").split()


def _single(item):
    addr = rect(item.get("주소", ""))
    if ":" in addr:
        raise ValueError("expected_single_cell")
    return addr


def _relink(book, key, cell, linked, scope, budget):
    """Validate edges using rectangle containment, never expanding an XML range."""
    if scope not in (None, "저장된셀만", "일치행만", "일부입력"):
        raise ValueError("invalid_flow_scope")
    remaining = set(linked)
    positions = [(k, *point(k[1])) for k in linked]
    allowed = []
    parts = links(book, key, cell, validating_flow=True)
    if scope in ("일치행만", "일부입력"):
        if not parts.functions or parts.functions[0] not in FILTER_FUNCTIONS:
            raise ValueError("invalid_filtered_formula")
    for token, ref in parts.references.items():
        sh, area = ref
        left, top, right, bottom = bounds(area)
        budget[0] -= 1 + len(positions)
        if budget[0] < 0:
            raise ValueError("flow_validation_limit")
        inside = [k for k, r, c in positions if k[0] == sh and top <= r <= bottom and left <= c <= right]
        whole = whole_axis(token)
        if (scope == "저장된셀만" and whole) or (scope in ("일치행만", "일부입력") and not whole and inside):
            cell.slices[ref] = tuple(inside)
        elif whole or len(inside) != (right - left + 1) * (bottom - top + 1):
            continue
        allowed.append(ref)
        remaining.difference_update(inside)
    if remaining:
        raise ValueError("unexpected_flow_edge")
    if scope == "일치행만":
        cell.issues = tuple(dict.fromkeys((*cell.issues, "filtered_export_not_rechecked")))
    if scope == "일부입력":
        cell.issues = tuple(dict.fromkeys((*cell.issues, "partial_input_set")))
    cell.exported = tuple(allowed)


def _prior_match(el, nodes, cell):
    """Preserve a filtered export's provenance without declaring a fresh verification."""
    if el.get("입력범위") != "일치행만":
        return None
    searched = int(el.get("검색행수", 0))
    matched = int(el.get("일치행수", 0))
    ids = _ids(el, "일치입력")
    heights = [bottom - top + 1 for _, area in cell.slices for _, top, _, bottom in [bounds(area)]]
    if (
        not 1 <= matched <= searched <= 100_000
        or searched not in heights
        or not ids
        or len(ids) != len(set(ids))
        or el.get("검산") not in ("agrees", "prior_agreement_not_rechecked")
        or el.get("조회상태") not in (None, "first_of_multiple_matches")
    ):
        raise ValueError("invalid_filtered_evidence")
    return {
        "basis": "prior_filtered_xml",
        "searched": searched,
        "match_count": matched,
        "contributing_cells": [address_of(nodes[i]) for i in ids],
        "status": el.get("조회상태"),
        "result_check": {"comparison": "prior_agreement_not_rechecked"},
    }


def _prior_difference(el, cell):
    from check import _num, compare_number

    if el.get("검산") not in ("differs", "prior_difference_not_rechecked"):
        return None
    text = el.get("검산값", "")
    if (
        not cell.formula
        or cell.kind != "number"
        or cell.slices
        or el.get("일치입력")
        or len(text) > 100
        or not re.fullmatch(r"-?[0-9]+(?:\.[0-9]+)?(?:[Ee][+-]?[0-9]{1,4})?", text)
        or compare_number(_num(text), cell)["comparison"] != "differs"
    ):
        raise ValueError("invalid_prior_difference")
    return text


def import_flow(root, book, *, desktop_targets=None):
    """Validate the link set. Never connect two cells just because both occur in the XML."""
    if root.get("버전") != "1" or root.get("통합문서") != book.name:
        raise ValueError("wrong_flow_version_or_book")
    if root.get("재계산요청") and book.calc:
        book.calc[-1]["recalc_requested"] = True
    if root.get("수식기준") == "XLSB토큰에서복원":
        book.notes.append("xlsb_reconstructed_formulas")
    book.flow_flags.update(filter(None, root.get("누락", "").split(",")))
    nodes, labels, captions_by_key = {}, {}, {}
    for el in root.findall("제목"):
        hid, text, role = el.get("id"), el.get("값", ""), el.get("종류", "")
        if (
            not hid
            or hid in labels
            or not text
            or len(text) > 64
            or role not in {"기간", "구분", "항목", "그룹", "단위", "열", "행"}
        ):
            raise ValueError("invalid_flow_caption")
        sh, coord = book.sheet(el.get("시트")), _single(el)
        if captions_by_key.setdefault((sh, coord), text) != text:
            raise ValueError("conflicting_flow_caption_source")
        labels[hid] = sh, Label(role, coord, text)
    keys = set()
    for el in root.findall("셀"):
        cid = el.get("id")
        key = book.sheet(el.get("시트")), _single(el)
        if not cid or cid in nodes or key in keys:
            raise ValueError("duplicate_flow_cell")
        nodes[cid] = key
        keys.add(key)
    if len(nodes) > 2000 or len(nodes) != int(root.get("셀수", -1)):
        raise ValueError("invalid_flow_count")
    roots = _ids(root, "기준")
    if (
        len(set(roots)) != len(roots)
        or len(roots) > 100
        or bool(roots) != bool(nodes)
        or any(cid not in nodes for cid in roots)
    ):
        raise ValueError("missing_flow_target")
    if desktop_targets is not None:
        omitted = not nodes and root.get("누락") in ("target_limit", "flow_text_limit")
        if not omitted and {nodes[cid] for cid in roots} != desktop_targets:
            raise ValueError("flow_target_not_in_selection")
    book.flow_roots.extend(nodes[cid] for cid in roots)
    children = {el.get("id"): _ids(el, "입력") for el in root.findall("셀")}
    if sum(map(len, children.values())) > MAX_EDGES:
        raise ValueError("edge_limit")
    reached = set()
    pending = roots.copy()
    while pending:
        cid = pending.pop()
        if cid not in reached:
            if cid not in nodes:
                raise ValueError("invalid_flow_link")
            reached.add(cid)
            pending.extend(children[cid])
    if reached != set(nodes):
        raise ValueError("orphan_flow_node")
    for el in root.findall("이름참조"):
        owner = nodes[el.get("셀")][0]
        alias = el.get("이름", "")
        if not alias or len(alias) > 255 or "!" in alias:
            raise ValueError("invalid_flow_name")
        from openpyxl.utils.cell import absolute_coordinate

        target = (
            quote_sheetname(book.sheet(el.get("시트"))) + "!" + absolute_coordinate(rect(el.get("주소", "")))
        )
        if book.names.setdefault((owner.casefold(), alias.casefold()), target) != target:
            raise ValueError("conflicting_flow_name")
    budget = [5_000_000]
    filtered = []
    for el in root.findall("셀"):
        key = nodes[el.get("id")]
        if el.get("숨긴시트") == "예":
            book.hidden.add(key[0])
        linked = [nodes[ref] for ref in _ids(el, "입력")]
        if len(linked) != len(set(linked)):
            raise ValueError("duplicate_flow_edge")
        if not set(_ids(el, "일치입력")).issubset(_ids(el, "입력")):
            raise ValueError("invalid_match")
        captions = [labels[hid] for hid in _ids(el, "제목")]
        if any(sh != key[0] for sh, _ in captions):
            raise ValueError("wrong_caption_sheet")
        if any(h.address == key[1] for _, h in captions):
            raise ValueError("self_flow_caption")
        if captions:
            value = tuple(h for _, h in captions)
            if book.labels.setdefault(key, value) != value:
                raise ValueError("conflicting_flow_labels")
        kind, value, f = el.get("값종류"), el.get("값"), el.get("수식")
        unit = el.get("표시단위")
        if unit is not None:
            if (
                unit != "%"
                or kind != "number"
                or any(h.role == "단위" and "%" not in h.text for _, h in captions)
            ):
                raise ValueError("invalid_display_unit")
            book.percentages[key] = True
        if f is not None and (len(f) > MAX_FORMULA or not f.startswith("=")):
            raise ValueError("invalid_xml_formula")
        if kind in ("unknown", "uncached") and value is None or kind == "date_or_time" and value is not None:
            cell = Cell(kind, value, f)
        else:
            cell = _xml_cell(el)
        cell.issues = tuple(dict.fromkeys(filter(None, el.get("누락", "").split(","))))
        # Formula-derived addresses must agree with the supplied graph.
        _relink(book, key, cell, linked, el.get("입력범위"), budget)
        cell.prior_match = _prior_match(el, nodes, cell)
        cell.prior_difference = _prior_difference(el, cell)
        if cell.prior_match:
            filtered.append((key, cell))
        if "xml_value_only" in cell.issues:
            cell.reference_only = True
        old = book.cells.get(key)
        if old and not old.reference_only:
            # The desktop core carries the full direct ranges. Never replace
            # those with a smaller budgeted graph or conflicting snapshot.
            if (old.formula, old.value, old.kind) != (cell.formula, cell.value, cell.kind):
                raise ValueError("conflicting_snapshots")
            continue
        book.record(key, cell)
    if filtered:
        from matches import consistent_subset

        for key, cell in filtered:
            if not consistent_subset(book, links(book, key, cell), cell, cell.slices, cell.prior_match):
                raise ValueError("invalid_filtered_evidence")
    if root.get("추적상태") == "일부":
        book.notes.append("partial_formula_flow")

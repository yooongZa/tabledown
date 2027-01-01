"""Collect a bounded graph from a single live Excel selection, without activating sheets."""

from __future__ import annotations

import unicodedata
from collections import defaultdict
from dataclasses import dataclass, replace
from typing import NamedTuple

from .flow_context import (
    LEFT,
    NEAR,
    SECTION_ROWS,
    TOP,
    Flow,
    Step,
    address,
    cycle_keys,
    infer_labels,
    month_band,
    percent_format,
    point,
)
from .formula_export import _absolute_range_address, analyze_formula_references

MAX_ROOTS = 100
MAX_NODES = 200
MAX_DEPTH = 5
MAX_REGIONS = 96
MAX_EDGES = 2000
MAX_LABEL_AREAS = 96
MAX_LABEL_CELLS = 16000
MAX_CHARS = 240000


class ChangedDuringRead(Exception):
    """Two reads of the same cell in this snapshot disagreed."""


class Area(NamedTuple):
    sheet: str
    top: int
    left: int
    bottom: int
    right: int

    @property
    def address(self):
        return _absolute_range_address(self.top, self.left, self.bottom, self.right)

    @property
    def size(self):
        return (self.bottom - self.top + 1) * (self.right - self.left + 1)

    def keys(self):
        for r in range(self.top, self.bottom + 1):
            for c in range(self.left, self.right + 1):
                yield self.sheet, address(r, c)


@dataclass(frozen=True)
class Reading:
    value: str | None
    kind: str
    formula: str | None = None
    issues: tuple[str, ...] = ()
    hidden: bool = False


class CalendarValue(NamedTuple):
    day: str
    serial: str


def _areas(points, *, max_cells=255):
    """Coalesce adjacent points only. Never silently read a gap as an input."""
    max_width = min(255, max_cells)
    sheets = defaultdict(lambda: defaultdict(set))
    for sheet, coord in points:
        r, c = point(coord)
        sheets[sheet][r].add(c)
    for sheet, occupied in sheets.items():
        active = {}
        for row in sorted(occupied):
            runs = []
            for col in sorted(occupied[row]):
                if runs and runs[-1][1] == col - 1 and col - runs[-1][0] < max_width:
                    runs[-1] = runs[-1][0], col
                else:
                    runs.append((col, col))
            current = {}
            for left, right in runs:
                prev = active.get((left, right))
                if prev and row == prev.bottom + 1 and (row - prev.top + 1) * (right - left + 1) <= max_cells:
                    current[left, right] = active.pop((left, right))._replace(bottom=row)
                else:
                    current[left, right] = Area(sheet, row, left, row, right)
            yield from active.values()
            active = current
        yield from active.values()


def _window(sheet, r, c):
    rows = sorted(set(range(1, min(TOP, r) + 1)) | set(range(max(1, r - SECTION_ROWS), r + 1)))
    cols = sorted(set(range(1, min(LEFT, c) + 1)) | set(range(max(1, c - NEAR), c + 1)) | set(month_band(r, c)))
    for y in rows:
        for x in cols:
            yield sheet, address(y, x)


def _label_plan(keys, area_cells, *, limits=None):
    """Bounds cover the title band's top and left edges and the local grouping block."""
    cell_limit, area_limit = limits or (MAX_LABEL_CELLS, MAX_LABEL_AREAS)
    by_sheet = defaultdict(list)
    for sheet, coord in keys:
        by_sheet[sheet].append(point(coord))
    wanted = {}
    # Prefer the selected cell's sheet first. Stop adding requests at the cap.
    clipped = False
    for sheet, cells in by_sheet.items():
        for r, c in cells:
            for pos in _window(sheet, r, c):
                if len(wanted) == cell_limit and pos not in wanted:
                    clipped = True
                    break
                wanted[pos] = None
            if clipped:
                break
        if clipped:
            break
    areas = list(_areas(wanted, max_cells=area_cells))
    clipped = clipped or len(areas) > area_limit
    return tuple(areas[:area_limit]), clipped


def _axis_plan(keys, areas, clipped):
    """Read the rectangles crossing target rows or columns first.

    Keep the existing disjoint rectangles. Splitting them into individual
    rows/columns would increase Excel round trips and exhaust the area cap.
    A clipped window cannot supply any titles, even if its axis looks valid.
    """
    if clipped:
        covered = {pos for area in areas for pos in area.keys()}
        usable = set()
        for sheet, coord in keys:
            window = set(_window(sheet, *point(coord)))
            if window <= covered:
                usable.update(window)
        areas = tuple(a for a in areas if any(k in usable for k in a.keys()))
        return areas, ()

    axes = defaultdict(list)
    for sheet, coord in keys:
        axes[sheet].append(point(coord))
    first, extra = [], []
    for area in areas:
        on_axis = any(area.top <= r <= area.bottom or area.left <= c <= area.right
                      for r, c in axes[area.sheet])
        (first if on_axis else extra).append(area)
    # Small tables fit a single request. A second trip would cost more
    # than including the remaining corner with the axes.
    if len(areas) <= 16 and sum(a.size for a in areas) <= 2048:
        return areas, ()
    return tuple(first), tuple(extra)


def _labels_for(keys, fetch, expected, percent=None, *, area_cells=255):
    areas, clipped = _label_plan(keys, area_cells)
    grid = fetch(areas, labels=True) if areas else {}
    return _captions(keys, grid, areas, clipped, expected, percent)


def _captions(keys, grid, areas, clipped, expected, percent, *, extra=(), fetch=None):
    issues = []
    if clipped:
        issues.append("label_window_limit")
    if any(pos not in grid for a in areas for pos in a.keys()):
        issues.append("label_read_failed")

    # A missing position in a deferred corner is unknown, never a blank.
    # Expand only for targets whose actual rules need it. A failed request
    # is not retried and must not allow inference through a private column.
    class NeedContext(Exception):
        pass

    deferred = {k for area in extra for k in area.keys()}
    cache = defaultdict(dict)

    def get(pos):
        if pos in deferred:
            raise NeedContext
        raw = grid.get(pos, False)
        return raw.day if isinstance(raw, CalendarValue) else raw

    # A failed/unread position blocks inference through the unknown area.
    def caption(key):
        r, c = point(key[1])
        if issues and any(pos not in grid and pos not in deferred for pos in _window(key[0], r, c)):
            # The missing band may contain a private column's header.
            return ()
        labels = infer_labels(
            r, c, lambda y, x: get((key[0], address(y, x))), percent=(percent or {}).get(key, False),
            text_cache=cache[key[0]],
        )
        for label in labels:
            pos = key[0], label.address
            if pos not in expected:
                continue
            text, kind = expected[pos]
            raw = grid[pos]
            if isinstance(raw, CalendarValue):
                if kind != "number" or raw.serial != text:
                    raise ChangedDuringRead
            elif kind != "text" or unicodedata.normalize("NFC", " ".join((text or "").split())) != label.text:
                raise ChangedDuringRead
        return labels

    captions = {}
    pending = []
    for key in keys:
        try:
            captions[key] = caption(key)
        except NeedContext:
            pending.append(key)
    if pending:
        needed = {pos for sheet, coord in pending for pos in _window(sheet, *point(coord)) if pos in deferred}
        remaining = tuple(a for a in extra if any(k in needed for k in a.keys()))
        grid.update(fetch(remaining, labels=True))
        failed = {k for area in remaining for k in area.keys() if k not in grid}
        if failed:
            if "label_read_failed" not in issues:
                issues.append("label_read_failed")
            # An earlier target might share this failed privacy/header band
            # even though its own rules did not need to expand into it.
            for key in captions:
                if not failed.isdisjoint(_window(key[0], *point(key[1]))):
                    captions[key] = ()
        deferred.clear()
        for key in pending:
            captions[key] = caption(key)
    return captions, tuple(issues)


def enrich(selection, fetch, *, read_formats=None, label_area_cells=255, read_context=None,
           resolve_index=None, label_limits=None):
    """Use only validated direct references, then bounded same-workbook A1 edges."""
    roots = [c for c in selection.cells if c.formula_a1]
    if len(roots) > MAX_ROOTS:
        return replace(selection, flow=Flow((), ("target_limit",)))
    names = {selection.sheet.casefold(): selection.sheet}

    def key(sheet, coord):
        return names.setdefault(sheet.casefold(), sheet), coord.replace("$", "").upper()

    # The earlier direct reference snapshot remains authoritative. Do not
    # retry failed or excluded references via this optional path.
    values = {}
    direct = {}
    selected = {key(selection.sheet, c.address): c for c in selection.cells}
    expected = {k: (c.value, c.value_kind) for k, c in selected.items()}
    for cell in roots:
        k = key(selection.sheet, cell.address)
        values[k] = Reading(cell.value, cell.value_kind or "unknown", cell.formula_a1, cell.reference_issues)
        direct[k] = {(ref.sheet.casefold(), ref.address) for ref in cell.references}
        for ref in cell.references:
            for v in ref.cells:
                p = key(ref.sheet, v.address)
                value = (v.value, v.value_kind)
                if expected.setdefault(p, value) != value:
                    raise ChangedDuringRead
    levels = {k: 0 for k in values}
    steps = []
    frontier = list(values)
    regions = edges = 0
    chars = sum(len(v.value or "") + len(v.formula or "") for v in values.values())
    if chars > MAX_CHARS:
        return replace(selection, flow=Flow((), ("flow_text_limit",)))
    for depth in range(MAX_DEPTH + 1):
        if not frontier:
            break
        pending = {}
        planned = []
        for k in frontier:
            current = values[k]
            issues = list(current.issues)
            groups = []
            if current.formula:
                targets, problems = analyze_formula_references(current.formula, k[0])
                issues.extend(problems)
                for target in targets:
                    size = target.row_count * target.column_count
                    if k in direct and (target.sheet.casefold(), target.address) not in direct[k]:
                        issues.append("direct_reference_unavailable")
                        continue
                    if size > MAX_NODES or edges + size > MAX_EDGES:
                        issues.append("flow_range_limit")
                        continue
                    r, c = point(target.address.split(":")[0])
                    area = Area(target.sheet, r, c, r + target.row_count - 1, c + target.column_count - 1)
                    points = tuple(key(sh, pos) for sh, pos in area.keys())
                    missing = [p for p in points if p not in levels]
                    if missing and depth >= MAX_DEPTH:
                        issues.append("depth_limit")
                        continue
                    if len(levels) + len(missing) > MAX_NODES:
                        issues.append("node_limit")
                        continue
                    edges += size
                    groups.append(points)
                    for p in missing:
                        pending[p] = None
                        levels[p] = depth + 1
            planned.append((k, current, groups, issues))
        requests = list(_areas(pending))
        budget = MAX_REGIONS - regions
        requests = requests[:budget]
        regions += len(requests)
        read = fetch(tuple(requests), labels=False) if requests else {}
        requested = {p for area in requests for p in area.keys()}
        failures = {}
        for p in pending:
            if p not in requested or p not in read:
                failures[p] = "read_failed" if p in requested else "flow_range_count_limit"
                continue
            val = read[p]
            if p in expected and expected[p] != (val.value, val.kind):
                raise ChangedDuringRead
            if p in selected and selected[p].formula_a1 != val.formula:
                raise ChangedDuringRead
            size = len(val.value or "") + len(val.formula or "")
            if size + chars > MAX_CHARS:
                failures[p] = "flow_text_limit"
                continue
            chars += size
            values[p] = val

        reached = {}
        for k, current, groups, issues in planned:
            inputs = {}
            for group in groups:
                bad = [p for p in group if p not in values]
                if bad:
                    issues.extend(failures.get(p, "read_failed") for p in bad)
                    continue
                inputs.update(dict.fromkeys(group))
                reached.update(dict.fromkeys(p for p in group if p in pending))
            steps.append(
                Step(
                    k,
                    depth,
                    current.kind,
                    current.value,
                    current.formula,
                    tuple(inputs),
                    issues=tuple(dict.fromkeys(issues)),
                    hidden=current.hidden,
                )
            )
        # Never include unrelated members of an incomplete range in a later level.
        for p in pending.keys() - reached.keys():
            levels.pop(p, None)
            values.pop(p, None)
        frontier = list(reached)
    # A linked caption may itself be a selected cell, a direct reference
    # or another calculation step. Do not attach stale text to a newer value.
    for k, v in values.items():
        expected[k] = v.value, v.kind
    if resolve_index is not None:
        # Traversal used structure only. Fill all amounts from a single live
        # batch *before* determining value-dependent units or inferring titles.
        selection, steps, grid, formats = resolve_index(selection, steps)
        for step in steps:
            expected[step.key] = step.value, step.kind
    # Look up formatting only for traced numbers. Header windows can be
    # thousands of cells wide and their formats must never become inputs.
    # Empty strings, booleans and errors never represent formatted amounts.
    percent = {s.key: None for s in steps if s.kind != "number"}
    missing_format = False
    keys = [s.key for s in steps]
    if resolve_index is not None:
        # The in-memory grid is available for every step. No rectangle/transfer
        # budget is needed. infer_labels still bounds each individual window.
        areas, extra, clipped = (), (), False
    else:
        areas, clipped = _label_plan(keys, label_area_cells, limits=label_limits)
        areas, extra = _axis_plan(keys, areas, clipped)
    if resolve_index is not None or read_formats is not None or read_context is not None:
        numbers = {s.key: s.value for s in steps if s.kind == "number"}
        if read_context is not None:
            formats, grid, prefetched = read_context(tuple(_areas(numbers)), areas, extra)
            if prefetched:
                areas, extra = areas + extra, ()
        elif read_formats is not None:
            formats = read_formats(tuple(_areas(numbers))) if numbers else {}
        for key, value in numbers.items():
            percent[key] = percent_format(formats.get(key), value)
            if key not in formats:
                missing_format = True
    if read_context is None and resolve_index is None:
        grid = fetch(areas, labels=True) if areas else {}
    captions, problems = _captions(keys, grid, areas, clipped, expected, percent, extra=extra, fetch=fetch)
    if missing_format:
        problems += ("number_format_unavailable",)
    annotated = tuple(replace(s, labels=captions[s.key], percent=percent.get(s.key) is True) for s in steps)
    return replace(selection, flow=Flow(annotated, problems, cycle_keys(annotated)))

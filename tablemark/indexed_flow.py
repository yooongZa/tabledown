"""Use saved workbook structure to collect all live amounts in one Excel request.

Only the explicit calculation-flow export enters here. The index is private to
this process. Never cache a finished trace or use a saved amount as a result.
"""
from __future__ import annotations

from collections import OrderedDict
from dataclasses import replace
from hashlib import sha256
import os
from pathlib import Path
import re
import stat

from . import excel_formula as excel, excel_index
from .converter import live_flow as flow


class _UseLiveReader(Exception):
    """Not eligible for batching. Continue from the original, validated root."""


def _contents(path):
    with open(path, "rb", opener=lambda p, flags: os.open(p, flags | os.O_NOFOLLOW | os.O_NONBLOCK)) as stream:
        info = os.fstat(stream.fileno())
        if not stat.S_ISREG(info.st_mode) or not 0 < info.st_size <= excel_index.MAX_FILE:
            raise _UseLiveReader
        data = stream.read(info.st_size + 1)
        if len(data) != info.st_size:
            raise flow.ChangedDuringRead
    return data


def _verify(path, fingerprint):
    try:
        if sha256(_contents(path)).digest() != fingerprint:
            raise flow.ChangedDuringRead
    except (OSError, _UseLiveReader):
        raise flow.ChangedDuringRead from None


_CACHE_CELLS = 1_500_000


class FlowCache:
    """Owned by the serialized export worker. Retain at most four workbooks."""

    def __init__(self):
        self.books = OrderedDict()
        self._plans = OrderedDict()
        self._owner = None

    @staticmethod
    def _stamp(path):
        try:
            s = path.lstat()
            if stat.S_ISREG(s.st_mode):
                return s.st_dev, s.st_ino, s.st_size, s.st_mtime_ns, s.st_ctime_ns
        except OSError:
            pass
        return None

    def offers(self, reader):
        """Only the latest file and reader can receive address-only plans."""
        if self._owner is not None:
            owner, path, digest, stamp = self._owner
            if (owner == reader and path in self.books and self.books[path][0] == digest
                    and self._stamp(path) == stamp):
                return tuple(reversed(self._plans.values()))
        self.clear_plans()
        return ()

    def clear_plans(self):
        self._owner = None
        self._plans.clear()

    def remember(self, reader, path, digest, stamp, request):
        owner = reader, path, digest, stamp
        if owner != self._owner:
            self.clear_plans()
        if stamp is None:
            return
        self._owner = owner
        key = request[2:4]
        self._plans[key] = request
        self._plans.move_to_end(key)
        # Bound the cost of passing hints even for disjoint 200-cell traces.
        while len(self._plans) > 12 or sum(
                sum(map(len, r[4])) + len(r[6]) for r in self._plans.values()) > 384:
            self._plans.popitem(last=False)

    def load(self, path, progress, *, decoder=None):
        if not path.is_absolute() or path.suffix.lower() not in (".xlsx", ".xlsb", ".xlsm"):
            raise _UseLiveReader
        try:
            data = _contents(path)
        except OSError:
            # No implicit request for additional file or directory access.
            self.books.pop(path, None)
            raise _UseLiveReader from None
        fingerprint = sha256(data).digest()
        cached = self.books.get(path)
        if cached is not None and cached[0] == fingerprint:
            self.books.move_to_end(path)
            return cached
        self.books.pop(path, None)
        progress(True)
        try:
            # Prevent two large sheets from coexisting during a rebuild.
            while self.books and (len(self.books) >= 4 or self._size() > 300_000):
                self.books.popitem(last=False)
            try:
                book = excel_index.build(data, path.suffix, decoder=decoder)
            except ValueError:
                book = None  # don't rescan an unchanged unsupported file
            _verify(path, fingerprint)
            if book:
                while self.books and self._size() + len(book["cells"]) > _CACHE_CELLS:
                    self.books.popitem(last=False)
            self.books[path] = fingerprint, book
        finally:
            progress(False)
        return fingerprint, book

    def _size(self):
        return sum(len(book["cells"]) for _, book in self.books.values() if book)


workbook_cache = FlowCache()


def _direct(request):
    """Generate only typed argument literals for the same bounded reader."""
    from .excel_reader import reader_source

    def literal(arg):
        if isinstance(arg, tuple):
            return "{" + ", ".join(map(literal, arg)) + "}"
        if type(arg) is int:
            return str(arg)
        return excel._codepoint_expression(arg)

    return reader_source() + "\nreturn my tabledownreadv1(" + literal(request) + ")"


def _request(run, *request):
    return run(lambda: _direct(request), *request)


def _parse_root(payload):
    _, full_path, identity, values, a1, rc, mode = excel._response(payload, "indexed_root_v1", 7)
    excel._require(isinstance(full_path, str) and isinstance(identity, str) and "\x00" not in full_path)
    path = Path(full_path)
    workbook, sheet, addr = excel._external_address(identity)
    excel._require(workbook == path.name, excel.SELECTION_CHANGED)
    rect = excel._rectangle_bounds(addr)
    size = rect.column_count * rect.row_count
    excel._require(1 <= size <= flow.MAX_NODES and addr == rect.address)
    excel._require(all(isinstance(a, str) for a in excel._sequence(a1, size)))
    excel._sequence(rc, size)
    bits = "".join("1" if a.startswith("=") else "0" for a in a1)
    header = [path.name, sheet, addr, str(rect.row_count), str(rect.column_count)]
    plan = excel._parse_mask_result([excel.MASK_RESULT_STATUS, *header, bits, mode])
    pairs = dict(zip(rect.coordinates(), zip(a1, rc, strict=True), strict=True))
    formulas = []
    for tile in plan.chunks:
        av, rv = zip(*(pairs[k] for k in tile.coordinates()))
        formulas.append([tile.address, str(tile.row_count), str(tile.column_count), list(av), "present", list(rv)])
    areas = [excel.AREA_RESULT_STATUS, *header, [[*header[2:], values]], formulas]
    return path, (plan, excel.parse_excel_formula_result(areas, plan))


def _term_length(sheet, addr, kind, active):
    if (not re.fullmatch(r"[A-Z]{1,3}[1-9][0-9]{0,6}", addr)
            or not re.fullmatch(r"[^\x00-\x1f\[\]:?*/\\]{1,31}", sheet)):
        raise _UseLiveReader
    flow.point(addr)
    ref = addr if active == sheet else "'" + sheet.replace("'", "''") + "'!" + addr
    if kind in ("formula", "scalar"):
        term = ref
    elif kind == "blank":
        term = f"ISBLANK({ref})"
    else:
        term = f'IF(ISBLANK({ref}),"",{ref})'
    return len(term.encode("utf-16-le")) // 2


def _chunks(wanted, active):
    # Excel limits Evaluate to 255 UTF-16 code units. Fill gaps left by
    # lengthy cross-sheet references with shorter terms, without querying
    # intervening cells. Responses are keyed by location, not graph order.
    terms = [(_term_length(s, a, k, active), (s, a, k)) for (s, a), k in wanted.items()]
    if not terms:
        raise _UseLiveReader

    def pack(entries, sequential):
        groups, lengths = [], []
        for n, spec in entries:
            for i in range(max(len(groups) - 1, 0) if sequential else 0, len(groups)):
                size = lengths[i] + n + len(str(len(groups[i]) + 1)) + 2
                if len(groups[i]) < 16 and size <= 255:
                    groups[i].append(spec)
                    lengths[i] = size
                    break
            else:
                groups.append([spec])
                lengths.append(len("CHOOSE({1},)") + n)
        return tuple(map(tuple, groups))

    groups = pack(terms, True)
    if len(groups) > 1:
        packed = pack(sorted(terms, key=lambda v: -v[0]), False)
        if len(packed) < len(groups):
            groups = packed
    if len(groups) > 16:
        raise _UseLiveReader
    return groups


def _live_chunks(wanted, active, *, compact):
    """Read the same current values. Shorten only where it saves a round trip."""
    original = _chunks(wanted, active)
    if not compact or len(original) == 1 or "number" not in wanted.values():
        return original
    short = _chunks({k: "scalar" if t == "number" else t for k, t in wanted.items()}, active)
    if len(short) >= len(original):
        return original
    # Spend any spare space on inline blank checks. A bare reference that
    # evaluates to zero must otherwise be checked by the script with COUNT.
    result = []
    for chunk in short:
        size = len("CHOOSE({},)") + 2 * (len(chunk) - 1) + (4 if len(chunk) == 1 else 0)
        size += sum(_term_length(*entry, active) + len(str(i)) for i, entry in enumerate(chunk, 1))
        parts = []
        for sheet, address, kind in chunk:
            if kind == "scalar":
                extra = (_term_length(sheet, address, "number", active)
                         - _term_length(sheet, address, kind, active))
                if size + extra <= 255:
                    kind = "number"
                    size += extra
            parts.append((sheet, address, kind))
        result.append(tuple(parts))
    return tuple(result)


class _Titles:
    """Random access to the full grid. Numeric and long text cells block titles."""

    def __init__(self, cells, current):
        self.cells = cells
        self.current = current

    def get(self, key, default=False):
        item = self.cells.get(key)
        if item is None or item[0] == "blank":
            return None
        if item[1] and item[0] in ("text", "date_or_time"):
            return self.current.get(key, default)
        return item[2] if item[2] is not None else default

    __getitem__ = get


def _trace(run, path, fingerprint, book, selected, read_values, *, compact=False):
    cells = book["cells"]
    roots = {(selected.sheet, c.address.replace("$", "")): c for c in selected.cells}
    wanted = {}

    def metadata(key):
        if key[0] not in book["sheets"]:
            raise _UseLiveReader
        return cells.get(key, ("blank", None, None, None))

    for key, c in roots.items():
        if (c.value_kind, c.formula_a1) != metadata(key)[:2] or c.value_kind != "number":
            raise _UseLiveReader

    def reading(key):
        kind, formula, _, _ = metadata(key)
        if kind not in ("number", "blank") or key[0] == selected.sheet and key[0] in book["hidden"]:
            raise _UseLiveReader
        # A numeric formula is not a blank cell. Literal inputs still need
        # an explicit blank check because Excel coerces empty references to 0.
        wanted[key] = "formula" if kind == "number" and formula else kind
        if len(wanted) > flow.MAX_NODES:
            raise _UseLiveReader
        value = roots[key].value if key in roots else None
        return flow.Reading(value, kind, formula, hidden=key[0] in book["hidden"])

    order, refs = {}, {}
    requests, complete, issues = excel._reference_read_plan(selected, order)
    for req in requests:
        target = req.target
        inputs = []
        for point in excel._rectangle_bounds(target.address).coordinates():
            addr = excel._cell_address(*point)
            v = reading((target.sheet, addr.replace("$", "")))
            inputs.append(excel.ExcelReferenceCell(addr, v.value, v.kind))
        refs[target] = excel.ExcelFormulaReference(target.sheet, target.address, tuple(inputs))
    direct = excel._with_references(selected, order, refs, complete, issues)

    def fetch(areas, *, labels):
        return {k: reading(k) for area in areas for k in area.keys()}

    resolved = False

    def resolve(selection, steps):
        nonlocal resolved
        # A saved caption produced by a formula can change on recalculation.
        # Refresh only those text candidates inside the actual title windows.
        computed = book["computed_titles"]
        text_keys = {}
        if computed:
            sheets = {k[0] for k in computed}
            for step in steps:
                sheet, address = step.key
                if sheet not in sheets:
                    continue
                for key in flow._window(sheet, *flow.point(address)):
                    if key in computed:
                        if cells[key][0] != "text" or key in roots:
                            raise _UseLiveReader
                        text_keys[key] = None
                        if len(text_keys) > 2048:
                            raise _UseLiveReader
        text_areas = tuple(flow._areas(text_keys))
        if len(text_areas) > 16:
            raise _UseLiveReader
        boxes = tuple((a.sheet, a.address, a.size) for a in text_areas)
        chunks = _live_chunks(wanted, selection.sheet, compact=compact)
        payload = read_values(("points", *excel._identity(selection), chunks, str(path), boxes))
        excel._response(payload, "indexed_values_v1", 6)
        excel._match_identity(payload, selection)
        live = {k: c.value for k, c in roots.items()}
        for chunk, items in zip(chunks, excel._sequence(payload[4], len(chunks)), strict=True):
            for (sheet, addr, kind), (value, actual) in zip(chunk, excel._tagged_values(items, len(chunk)), strict=True):
                expected = "number" if kind in ("formula", "scalar") else kind
                if actual != expected or live.setdefault((sheet, addr), value) != value:
                    raise flow.ChangedDuringRead
        for area, tokens in zip(text_areas, excel._sequence(payload[5], len(text_areas)), strict=True):
            for key, token in zip(area.keys(), excel._sequence(tokens, area.size), strict=True):
                excel._require(isinstance(token, str) and
                               (token == "X" or token.startswith("T") and 1 < len(token) <= 65))
                live[key] = token[1:] if token != "X" else False
        _verify(path, fingerprint)

        def fill(ref):
            items = tuple(replace(c, value=live[ref.sheet, c.address.replace("$", "")]) for c in ref.cells)
            return replace(ref, cells=items)

        filled = tuple(replace(c, references=tuple(map(fill, c.references))) for c in selection.cells)
        steps = [replace(s, value=live[s.key]) for s in steps]
        excel._require(sum(len(s.value or "") + len(s.formula or "") for s in steps) <= flow.MAX_CHARS,
                       excel.TOO_MUCH_TEXT)
        formats = {s.key: metadata(s.key)[3] for s in steps if metadata(s.key)[3] is not None}
        resolved = True
        return replace(selection, cells=filled), steps, _Titles(cells, live), formats

    result = flow.enrich(direct, fetch, resolve_index=resolve)
    if not resolved:  # early graph budget limit, no live batch issued
        raise _UseLiveReader
    return result


def read_indexed(run, cache):
    # Older approved scripts ignore the option and return a regular mask or
    # compact root. Consume that response once, never replay a failed request.
    reader = (run.attached, getattr(run.executor, "reader_digest", None) or getattr(run.executor, "digest", None))
    offers = cache.offers(reader)
    pending = None
    payload = _request(run, "root", "indexed", *((offers,) if offers else ()))
    version = payload[0] if excel._sequence(payload) else None
    combined = version in ("indexed_root_v2", "indexed_root_v3")
    if combined:
        _, payload, index, values = excel._response(payload, version, 4)
        if index == "0":
            excel._sequence(values, 0)
        else:
            i = excel._positive_int(index)
            excel._require(i <= len(offers))
            pending = offers[i - 1], excel._sequence(values)
        excel._response(payload, "indexed_root_v1", 7)
    else:
        cache.clear_plans()
        if payload and payload[0] == "live_root_v1":
            _, live = excel._response(payload, "live_root_v1", 2)
            return None, _parse_root(live)[1]
    if not excel._sequence(payload) or payload[0] != "indexed_root_v1":
        return None, excel._read_root(run, compact=True, payload=payload)
    path, root = _parse_root(payload)
    progress = getattr(run.executor, "analysis_progress", None)
    stamp = cache._stamp(path)
    plan = None

    def read_values(request):
        nonlocal plan
        plan = request
        if pending is None:
            return _request(run, *request)
        # The freshly built graph must require exactly the locations read by
        # Excel, including the order, types and all computed title ranges.
        if pending[0] != request:
            raise flow.ChangedDuringRead
        return pending[1]

    try:
        if pending is not None and (pending[0][5] != str(path) or cache.offers(reader) != offers):
            raise flow.ChangedDuringRead
        fingerprint, book = cache.load(path, progress or (lambda active: None),
                                       decoder=getattr(run.executor, "decoder", None))
        if pending is not None and cache.offers(reader) != offers:
            raise flow.ChangedDuringRead
        if book is not None:
            result = _trace(run, path, fingerprint, book, root[1], read_values, compact=version == "indexed_root_v3")
            if combined:
                cache.remember(reader, path, fingerprint, stamp, plan)
            return result, root
    except _UseLiveReader:
        if pending is not None:
            cache.clear_plans()
            raise excel.ExcelFormulaError(excel.SELECTION_CHANGED) from None
    except flow.ChangedDuringRead:
        cache.clear_plans()
        cache.books.pop(path, None)
        raise excel.ExcelFormulaError(excel.SELECTION_CHANGED) from None
    cache.clear_plans()
    return None, root

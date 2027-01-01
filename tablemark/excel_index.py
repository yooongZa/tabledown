"""Saved workbook metadata only. Never evaluate cell formulas or follow links."""
from __future__ import annotations

import base64
import hashlib
from io import BytesIO
import json
from pathlib import Path
import re
import sys
from zipfile import ZIP_DEFLATED, ZIP_STORED, ZipFile

from .converter.formula_export import _parse_cell_reference


_LIBRARY = "sheetjs-0.20.3.js"
_DIGEST = "cc015130aa8521e7f088f88898eba949ccdcbfb38df0bd129b44b7273c3a6f41"
MAX_FILE = 80 * 1024**2
MAX_EXPANDED = 512 * 1024**2


def _validate(data, suffix):
    if suffix not in (".xlsb", ".xlsx", ".xlsm") or not isinstance(data, bytes):
        raise ValueError("unsupported_workbook")
    if not data.startswith(b"PK\x03\x04") or len(data) > MAX_FILE:
        raise ValueError("invalid_workbook_size")
    with ZipFile(BytesIO(data)) as archive:
        entries = archive.infolist()
        if len(entries) > 8192 or sum(e.file_size for e in entries) > MAX_EXPANDED:
            raise ValueError("workbook_size_limit")
        names = {e.filename.casefold() for e in entries}
        if len(names) != len(entries):
            raise ValueError("duplicate_part")
        binary = suffix == ".xlsb"
        if ("xl/workbook.bin" in names) != binary or ("xl/workbook.xml" in names) == binary:
            raise ValueError("wrong_workbook_type")
        for e in entries:
            name = e.filename.casefold()
            if (name.startswith("/") or "\\" in name or ":" in name or ".." in name.split("/")
                    or e.filename != e.orig_filename or e.flag_bits & 1
                    or e.compress_type not in (ZIP_STORED, ZIP_DEFLATED)):
                raise ValueError("invalid_workbook_part")
            if name in {"xl/sharedstrings.xml", "xl/sharedstrings.bin"} and e.file_size > 64 * 1024**2:
                raise ValueError("shared_string_limit")
            if name in {"xl/workbook.xml", "xl/workbook.bin", "xl/styles.xml", "xl/styles.bin"} and e.file_size > 16 * 1024**2:
                raise ValueError("metadata_limit")
        if archive.testzip() is not None:
            raise ValueError("invalid_workbook_crc")


def _library():
    if getattr(sys, "frozen", False):
        from Foundation import NSBundle
        path = Path(NSBundle.mainBundle().resourcePath()) / _LIBRARY
    else:
        path = Path(__file__).resolve().parents[1] / "assets" / _LIBRARY
    source = path.read_bytes()
    if hashlib.sha256(source).hexdigest() != _DIGEST:
        raise ValueError("reader_unverified")
    return source.decode("utf-8")


def _sheet_token(name):
    # Binary formulas require the same local A1 quoting Excel would use.
    quoted = "'" + name.replace("'", "''") + "'"
    if not re.fullmatch(r"[^\W\d][\w.·₩€]*", name) or name.upper() in {"TRUE", "FALSE", "R", "C", "RC"}:
        return quoted
    prefix = re.match(r"(?:RC|R|C)([0-9]+)(?![0-9.])", name, re.I | re.ASCII)
    if prefix and 1 <= int(prefix[1]) <= 1048576:
        return quoted
    for part in name.split(".", 2)[:2]:
        try:
            _parse_cell_reference(part)
        except ValueError:
            return name
    return quoted


# Keep string constants, structured references and external names intact.
_OPERAND = re.compile(
    r'"(?:[^"]|"")*(?:"|$)|\[[^\]]*\]|'
    r"(?<![\w.\\\]':])(?P<sheet>'(?:[^']|'')+'|[\w.·₩€]+)!"
    r"(?P<addr>\$?[a-zA-Z]{1,3}\$?[1-9][0-9]{0,6})(?![\w.#(])"
)


def _xlsb_formula(formula, tokens):
    if "!" not in formula:
        return formula

    def qualify(match):
        name = match["sheet"]
        if name is None:
            return match[0]
        if name.startswith("'"):
            name = name[1:-1].replace("''", "'")
        if name not in tokens:
            return match[0]
        try:
            _parse_cell_reference(match["addr"])
        except ValueError:
            return match[0]
        return tokens[name] + "!" + match["addr"]

    return _OPERAND.sub(qualify, formula)


# Fresh JS context per workbook. The only injected object is a base64 string.
# No browser, filesystem, network, Python callbacks, or dynamic code from cells.
# A generator limits temporary JSON allocations and skips sparse array holes.
_DECODE = r"""
'use strict';
if (XLSX.version !== "0.20.3") throw Error();
// Older macOS versions use the library's own base64 decoder.
const nativeBytes = typeof Uint8Array.fromBase64 === 'function';
const book = XLSX.read(nativeBytes ? Uint8Array.fromBase64(payload) : payload, {
    type:nativeBytes ? 'array' : 'base64', dense:true, cellFormula:true,
    cellText:false, cellDates:true, cellNF:true, cellHTML:false, bookVBA:false});
payload = null;
if (!book.SheetNames.length || book.SheetNames.length > 256) throw Error();
const meta = book.SheetNames.map((s,i)=>[s,Boolean(book.Workbook?.Sheets?.[i]?.Hidden)]);
const kinds = {n:'number',s:'text',str:'text',d:'date_or_time',b:'boolean',e:'error'};
function* records(){
    let count = 0, characters = 0;
    for (let i = 0; i < meta.length; i++) {
        const sheet = book.Sheets[meta[i][0]];
        if (!sheet) throw Error();
        const rows = sheet['!data'];
        if (!rows) {
            if (Object.keys(sheet).some(k=>!k.startsWith('!'))) throw Error();
            continue;
        }
        let batch = [], size = 0;
        for (const y of Object.keys(rows)) {
            if (!(+y >= 0 && +y < 1048576)) throw Error();
            for (const x of Object.keys(rows[y])) {
                if (!(+x >= 0 && +x < 16384) || ++count > 1500000) throw Error();
                const c = rows[y][x], f = c.f ? '=' + c.f : null;
                let k = kinds[c.t], title = null, fmt = null;
                if (c.v == null || c.t === 'z') {
                    if (!f && !c.F) continue;
                    k = 'uncached';
                }
                if (!k || (f && f.length > 16384)) throw Error();
                if (k === 'text' && typeof c.v === 'string' && c.v.length && c.v.length <= 64)
                    title = c.v;
                if (k === 'date_or_time') title = c.v.toISOString().slice(0,10);
                if (k === 'number' && typeof c.z === 'string' && c.z.length && c.z.length <= 512)
                    fmt = c.z;
                const n = (f?.length||0) + (title?.length||0) + (fmt?.length||0);
                if ((characters += n) > 64000000) throw Error();
                batch.push([XLSX.utils.encode_cell({r:+y,c:+x}),k,f,title,fmt]);
                size += n;
                if (batch.length >= 4096 || size >= 262144) {
                    yield [i,batch]; batch=[]; size=0;
                }
            }
        }
        if (batch.length) yield [i,batch];
        delete book.Sheets[meta[i][0]];
    }
}
const stream = records();
JSON.stringify(meta);
"""


def _run(context, source):
    answer = context.evaluateScript_(source)
    if context.exception() is not None or answer is None:
        raise ValueError("workbook_decode_failed")
    return answer


def prepare_decoder():
    """Prepare only the verified bundled library. No workbook access here."""
    import objc

    # Only JSContext is used. Scanning every Objective-C class stalls the first copy.
    objc.loadBundle("JavaScriptCore", {}, scan_classes=False,
                    bundle_path="/System/Library/Frameworks/JavaScriptCore.framework")
    context = objc.lookUpClass("JSContext").alloc().init()
    _run(context, _library())
    return context


def _decode(data, binary, context=None):
    from Foundation import NSAutoreleasePool

    if context is None:
        context = prepare_decoder()
    context.setObject_forKeyedSubscript_(base64.b64encode(data).decode("ascii"), "payload")
    meta = json.loads(_run(context, _DECODE).toString())
    sheets = tuple(name for name, _ in meta)
    if (len(set(s.casefold() for s in sheets)) != len(sheets)
            or any(not s or len(s) > 31 or re.search(r"[\x00-\x1f\[\]:?*/\\]", s) for s in sheets)):
        raise ValueError("invalid_sheet_name")
    tokens = {s: _sheet_token(s) for s in sheets} if binary else {}
    cells, formats, computed_titles = {}, {}, set()
    while True:
        pool = NSAutoreleasePool.alloc().init()
        try:
            group = json.loads(_run(context, "JSON.stringify(stream.next().value || null)").toString())
        finally:
            del pool
        if group is None:
            break
        sheet = sheets[group[0]]
        for addr, kind, formula, title, fmt in group[1]:
            key = sheet, addr
            if key in cells:
                raise ValueError("duplicate_cell")
            if binary and formula:
                formula = _xlsb_formula(formula, tokens)
            if formula and kind in ("text", "date_or_time"):
                computed_titles.add(key)
            if fmt and len(formats) < 4096:
                fmt = formats.setdefault(fmt, fmt)
            cells[key] = (sys.intern(kind), formula, title, fmt)
    return dict(sheets=sheets, hidden={s for s, hidden in meta if hidden},
                cells=cells, computed_titles=computed_titles)


def build(data: bytes, suffix: str, *, decoder=None) -> dict:
    """Return in-memory structural hints, never a cached numeric Excel result."""
    from Foundation import NSAutoreleasePool

    pool = NSAutoreleasePool.alloc().init()
    try:
        suffix = suffix.lower()
        _validate(data, suffix)
        return _decode(data, suffix == ".xlsb", decoder)
    except Exception:
        raise ValueError("excel_index_unavailable") from None
    finally:
        del pool

#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["openpyxl>=3.1.5,<3.2", "defusedxml>=0.7.1,<1"]
# ///
"""Trace a user-supplied workbook or Tabledown XML to XML, JSON or offline HTML."""
from __future__ import annotations

import argparse
from contextlib import suppress
import json
import re
import subprocess
from pathlib import Path
import sys
from zipfile import BadZipFile
from xml.etree.ElementTree import ParseError

sys.dont_write_bytecode = True
from graph import MAX_SEEDS, impact, overview, target, trace
from source import address_of, expand, read


def save_report(path: Path, report: str, html: bool, xml=False):
    """Avoid the shell's redirection encoding and never replace an existing file."""
    kind = "xml" if xml else "html" if html else "json"
    if path.suffix.lower() != "." + kind:
        raise ValueError(f"expected_{kind}_output")
    try:
        with path.open("x", encoding="utf-8", newline="\n") as dest:
            dest.write(report + "\n")
    except FileExistsError as exc:
        raise ValueError("output_already_exists") from exc


def save_selections(directory: Path, reports: list[str]):
    """Publish validated reports in argument order, without using sheet names as paths."""
    try:
        directory.mkdir(mode=0o700)
    except FileExistsError as exc:
        raise ValueError("output_already_exists") from exc
    written = []
    try:
        for i, report in enumerate(reports, 1):
            path = directory / f"{i:02}.xml"
            with path.open("x", encoding="utf-8", newline="\n") as dest:
                written.append(path)
                dest.write(report + "\n")
    except OSError:
        for path in written:
            with suppress(OSError):
                path.unlink()
        with suppress(OSError):
            directory.rmdir()
        raise


def selection_addresses(book, selection):
    """Use the selected formulas as roots, in the same order as Excel."""
    if book.source != "workbook":
        raise ValueError("selection_requires_workbook")
    sheet, area = target(book, selection)
    addresses = []
    for coord in expand(area, 10_000):
        key = sheet, coord
        cell = book.cells.get(key)
        if cell is None:
            continue
        if cell.formula:
            if len(addresses) == MAX_SEEDS:
                raise ValueError("target_limit")
            addresses.append(address_of(key))
        elif "unknown_formula" in cell.issues or "array_or_data_table" in cell.issues:
            raise ValueError("unresolved_selection_formula")
    if not addresses:
        raise ValueError("no_formulas_in_selection")
    return addresses


def flow_result(args):
    from flow_reader import open_flow
    from flow_export import describe, describe_selections, search
    with open_flow(args.files, only_sheets=args.sheets) as book:
        if args.sheets:
            return json.dumps(dict(sheets=[s for s in book.sheets.values() if s not in book.hidden],
                                  hidden_count=len(book.hidden)), ensure_ascii=False)
        if args.find is not None:
            return json.dumps(search(book, args.sheet, args.find, args.area), ensure_ascii=False)
        if args.selection is not None:
            # Each flow is bounded at 2 MB. Even 16 separate XML reports fit
            # the existing 32 MiB aggregate input limit for related exports.
            reports = describe_selections(book, (selection_addresses(book, s) for s in args.selection))
            return reports if args.output_dir is not None else reports[0]
        addresses = args.cell or [address_of(k) for k in book.flow_roots]
        if not addresses:
            raise ValueError("xml_requires_cell")
        return describe(book, addresses, args.depth, args.limit)


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("files", type=Path, nargs="+", help="one workbook or related formula XML snapshots")
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--cell", action="append", help="follow inputs, e.g. 'Sales!D2' (repeatable)")
    mode.add_argument("--selection", action="append", help="trace a workbook rectangle with --xml, e.g. 'Sales!B2:D7' (repeat with --output-dir)")
    mode.add_argument("--impact", action="append", help="find possible dependents of a cell (repeatable)")
    mode.add_argument("--sheets", action="store_true", help="list visible worksheet names")
    mode.add_argument("--find", help="find cells by space-separated headings")
    parser.add_argument("--sheet", help="worksheet for --find")
    parser.add_argument("--range", dest="area", help="A1 search area for --find")
    parser.add_argument("--xml", action="store_true", help="trace --cell with headings, values and formulas")
    parser.add_argument("--depth", type=int)
    parser.add_argument("--limit", type=int)
    parser.add_argument("--html", action="store_true", help="print an offline, interactive --cell report instead of JSON")
    output = parser.add_mutually_exclusive_group()
    output.add_argument("--output", type=Path, help="save UTF-8 to a new .xml, .json or .html file")
    output.add_argument("--output-dir", type=Path, help="save each --selection as 01.xml, 02.xml, ... in a new directory")
    args = parser.parse_args(argv)
    if args.selection is not None:
        if not args.xml or args.depth is not None or args.limit is not None:
            parser.error("use --selection with --xml and fixed limits (5 steps, 200 cells)")
        if len(args.selection) > 16:
            parser.error("supply at most 16 selections")
        if len(args.selection) > 1 and args.output_dir is None:
            parser.error("repeated --selection requires --output-dir")
    elif args.output_dir is not None:
        parser.error("--output-dir requires --selection and --xml")
    if args.depth is None:
        args.depth = 16
    if args.limit is None:
        args.limit = 300
    if not 1 <= args.depth <= 64 or not 1 <= args.limit <= 2000:
        parser.error("--depth must be 1–64, --limit must be 1–2000")
    if args.html and not args.cell:
        parser.error("--html requires --cell")
    if args.xml and (args.html or args.impact or args.find is not None or args.sheets):
        parser.error("use --xml with --cell or a calculation XML input")
    if args.find is not None and (not args.sheet or not args.find.strip()):
        parser.error("--find requires terms and --sheet")
    if args.find is None and (args.sheet or args.area):
        parser.error("--sheet and --range apply to --find only")
    try:
        if args.xml or args.sheets or args.find is not None:
            out = flow_result(args)
            if args.output_dir is not None:
                save_selections(args.output_dir, out)
                return 0
        else:
            book = read(args.files)
            if args.cell:
                report = trace(book, args.cell, args.depth, args.limit)
            elif args.impact:
                report = impact(book, args.impact, args.depth, args.limit)
            else:
                report = overview(book)
            out = json.dumps(report, ensure_ascii=False, indent=2)
        if len(out.encode("utf-8")) > 5_000_000:
            raise ValueError("output_limit_reduce_scope")
        if args.html:
            # A cell may literally contain a closing script tag. Keep data in
            # a non-executable JSON block and render every value as plain text.
            data = out.replace("&", r"\u0026").replace("<", r"\u003c").replace(">", r"\u003e")
            template = Path(__file__).with_name("report.html").read_text(encoding="utf-8")
            out = template.replace("__TRACE_DATA__", data)
        if args.output is not None:
            save_report(args.output, out, args.html, args.xml)
            return 0
    except (ValueError, KeyError, OSError, BadZipFile, ParseError, IndexError, TypeError,
            AttributeError, ArithmeticError, RuntimeError, subprocess.SubprocessError) as exc:
        message = str(exc)[:160] if type(exc) is ValueError else type(exc).__name__
        if args.xml or args.sheets or args.find is not None:
            # Parser errors can echo private sheet contents. Return a stable
            # error code only. The JSON audit retains its address diagnostics.
            code = message.partition(":")[0]
            message = code if re.fullmatch(r"[a-z][a-z0-9_]{1,80}", code) else "invalid_workbook_or_xml"
        print(json.dumps({"error": message}, ensure_ascii=False), file=sys.stderr)
        return 2
    print(out)
    return 0


if __name__ == "__main__":
    # Redirected output on Windows can otherwise use a legacy code page, even
    # though the standalone HTML and the user's sheet names are Unicode.
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    raise SystemExit(main())

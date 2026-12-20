#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["openpyxl>=3.1.5,<3.2", "defusedxml>=0.7.1,<1"]
# ///
"""Trace a user-supplied workbook or Tabledown exports to JSON or offline HTML."""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys
from zipfile import BadZipFile
from xml.etree.ElementTree import ParseError

sys.dont_write_bytecode = True
from graph import impact, overview, trace
from source import read


def save_report(path: Path, report: str, html: bool):
    """Avoid the shell's redirection encoding and never replace an existing file."""
    kind = "html" if html else "json"
    if path.suffix.lower() != "." + kind:
        raise ValueError(f"expected_{kind}_output")
    try:
        with path.open("x", encoding="utf-8", newline="\n") as dest:
            dest.write(report + "\n")
    except FileExistsError as exc:
        raise ValueError("output_already_exists") from exc


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("files", type=Path, nargs="+", help="one .xlsx/.xlsm or related formula .xml files")
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--cell", action="append", help="follow inputs, e.g. 'Sales!D2' (repeatable)")
    mode.add_argument("--impact", action="append", help="find possible dependents of a cell (repeatable)")
    parser.add_argument("--depth", type=int, default=16)
    parser.add_argument("--limit", type=int, default=300)
    parser.add_argument("--html", action="store_true", help="print an offline, interactive --cell report instead of JSON")
    parser.add_argument("--output", type=Path, help="save UTF-8 to a new .json or .html file instead of stdout")
    args = parser.parse_args(argv)
    if not 1 <= args.depth <= 64 or not 1 <= args.limit <= 2000:
        parser.error("--depth must be 1–64, --limit must be 1–2000")
    if args.html and not args.cell:
        parser.error("--html requires --cell")
    try:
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
            save_report(args.output, out, args.html)
            return 0
    except (ValueError, KeyError, OSError, BadZipFile, ParseError, IndexError, TypeError,
            AttributeError, ArithmeticError, RuntimeError) as exc:
        message = str(exc)[:160] if type(exc) is ValueError else type(exc).__name__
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

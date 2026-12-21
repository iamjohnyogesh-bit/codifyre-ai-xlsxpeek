"""Command line entry point for xlsxpeek."""

from __future__ import annotations

import argparse
import sys
from typing import Optional, Sequence

from . import __version__
from .render import render_preview, render_sheet_list, to_delimited, to_json
from .workbook import WorkbookError, open_workbook

PROG = "xlsxpeek"


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog=PROG,
        description="Read an .xlsx workbook with the standard library: list sheets, export a sheet to CSV, TSV or JSON.",
        epilog="Example: xlsxpeek examples/sales.xlsx --list",
    )
    parser.add_argument("--version", action="version", version=f"{PROG} {__version__}")
    parser.add_argument("workbook", help="path to the .xlsx file")
    parser.add_argument("--list", action="store_true", help="list the sheets and stop")
    parser.add_argument("--sheet", default=None, help="sheet to export (default: the first one)")
    parser.add_argument("--format", choices=("csv", "tsv", "json", "preview"), default="csv",
                        help="output format (default csv)")
    parser.add_argument("--out", default=None, metavar="FILE", help="write to this file instead of stdout")
    parser.add_argument("--limit", type=int, default=0, metavar="N",
                        help="read at most N rows (default 0 = all)")
    parser.add_argument("--no-header", action="store_true",
                        help="treat the first row as data, not as column names")
    parser.add_argument("--quiet", action="store_true", help="print nothing on success")
    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(list(sys.argv[1:] if argv is None else argv))

    if args.limit < 0:
        print("error: --limit cannot be negative", file=sys.stderr)
        return 2

    try:
        workbook = open_workbook(args.workbook, limit=args.limit)
    except (WorkbookError, OSError) as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2

    try:
        if args.list:
            text = render_sheet_list(workbook)
        else:
            sheet = workbook.sheet(args.sheet) if args.sheet else workbook.first()
            header = not args.no_header
            if args.format == "json":
                text = to_json(sheet.rows, header=header)
            elif args.format == "tsv":
                text = to_delimited(sheet.rows, delimiter="\t", header=header)
            elif args.format == "preview":
                text = render_preview(sheet, limit=args.limit)
            else:
                text = to_delimited(sheet.rows, delimiter=",", header=header)
    except WorkbookError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2

    if args.out:
        try:
            with open(args.out, "w", encoding="utf-8") as handle:
                handle.write(text if text.endswith("\n") else text + "\n")
        except OSError as exc:
            print(f"error: cannot write {args.out}: {exc}", file=sys.stderr)
            return 2
        if not args.quiet:
            print(f"wrote {args.out}", file=sys.stderr)
    elif not args.quiet:
        sys.stdout.write(text if text.endswith("\n") else text + "\n")
    return 0

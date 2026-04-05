"""
cli.py — Command-line interface for excel_splitter.
"""
from __future__ import annotations
import argparse
import sys
from pathlib import Path
from excel_splitter import SplitterBuilder
from excel_splitter.logger import get_logger

log = get_logger(__name__)

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="excel_splitter", description="Split a multi-tab Excel workbook into one file per sheet.")
    p.add_argument("input", help="Path to the source .xlsx file")
    p.add_argument("output", nargs="?", default=None, help="Output folder (optional)")
    g = p.add_mutually_exclusive_group()
    g.add_argument("--include", nargs="+", metavar="SHEET")
    g.add_argument("--exclude", nargs="+", metavar="SHEET")
    g.add_argument("--regex", metavar="PATTERN")
    p.add_argument("--naming", choices=["safe", "snake", "timestamp"], default="safe")
    p.add_argument("--prefix", metavar="PREFIX")
    p.add_argument("--data-only", action="store_true")
    p.add_argument("--silent", action="store_true")
    return p

def main(argv=None):
    args = build_parser().parse_args(argv)
    log.info("CLI started | input=%s | output=%s | naming=%s", args.input, args.output, args.naming)

    builder = SplitterBuilder()

    if args.include:
        builder.include_sheets(args.include)
    elif args.exclude:
        builder.exclude_sheets(args.exclude)
    elif args.regex:
        builder.filter_by_regex(args.regex)

    if args.prefix:
        builder.prefix_names(args.prefix)
    elif args.naming == "snake":
        builder.use_snake_case_names()
    elif args.naming == "timestamp":
        builder.with_timestamp()

    if args.data_only:
        builder.data_only()
    if args.silent:
        builder.silent()

    summary = builder.build().split(args.input, args.output)
    log.info("CLI done | succeeded=%d/%d", len(summary.succeeded), summary.total)

    if summary.failed:
        log.warning("CLI | %d sheets failed", len(summary.failed))
        sys.exit(1)

if __name__ == "__main__":
    main()

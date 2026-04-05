"""
examples.py — Usage examples for excel_splitter module.
Run any example by calling the function directly.
"""

import excel_splitter
from pathlib import Path


# ── 1. Simplest possible usage ─────────────────────────────────────────

def example_default(path: str):
    """Split all sheets, safe filenames, console output."""
    summary = excel_splitter.SplitterBuilder().build().split(path)
    return summary


# ── 2. Exclude cover / scratch sheets ──────────────────────────────────

def example_exclude(path: str):
    summary = (
        excel_splitter.SplitterBuilder()
        .exclude_sheets(["Cover", "Scratch", "TOC"])
        .build()
        .split(path)
    )
    return summary


# ── 3. Only sheets whose names match a pattern ─────────────────────────

def example_regex(path: str):
    """Include only sheets named like 'Q1_2024', 'Q2_2024', etc."""
    summary = (
        excel_splitter.SplitterBuilder()
        .filter_by_regex(r"^Q\d_\d{4}$")
        .use_snake_case_names()
        .build()
        .split(path)
    )
    return summary


# ── 4. Composite filter (AND logic) ────────────────────────────────────

def example_composite_filter(path: str):
    """Include only quarterly sheets, but exclude any marked 'DRAFT'."""
    f = excel_splitter.CompositeFilter(
        excel_splitter.RegexFilter(r"^Q\d"),
        excel_splitter.ExcludeByNameFilter(["Q3_DRAFT", "Q4_DRAFT"]),
    )
    summary = (
        excel_splitter.SplitterBuilder()
        .with_filter(f)
        .build()
        .split(path)
    )
    return summary


# ── 5. Timestamped outputs for versioning ──────────────────────────────

def example_timestamped(path: str, out: str = "./archive"):
    summary = (
        excel_splitter.SplitterBuilder()
        .with_timestamp()
        .build()
        .split(path, out)
    )
    return summary


# ── 6. Prefixed filenames ───────────────────────────────────────────────

def example_prefixed(path: str):
    summary = (
        excel_splitter.SplitterBuilder()
        .prefix_names("export")
        .build()
        .split(path)
    )
    return summary


# ── 7. Silent split — no console output, inspect results in code ───────

def example_silent(path: str) -> excel_splitter.SplitSummary:
    summary = (
        excel_splitter.SplitterBuilder()
        .silent()
        .build()
        .split(path)
    )
    for r in summary.succeeded:
        print(f"Written: {r.output_file}")
    for r in summary.failed:
        print(f"FAILED [{r.sheet_name}]: {r.error}")
    return summary


# ── 8. Custom callback observer (e.g. for a progress bar / GUI) ────────

def example_with_callbacks(path: str):
    progress = []

    def on_sheet(result: excel_splitter.SplitResult):
        progress.append(result.sheet_name)
        pct = int(len(progress) / 10 * 100)   # assume ~10 sheets
        print(f"  {pct:3d}%  {result.sheet_name}")

    def on_done(summary: excel_splitter.SplitSummary):
        print(f"\nAll done: {summary.total} sheets processed.")

    summary = (
        excel_splitter.SplitterBuilder()
        .on_progress(on_sheet=on_sheet, on_finish=on_done)
        .build()
        .split(path)
    )
    return summary


# ── 9. Data-only mode (reads computed values, not formulas) ───────────

def example_data_only(path: str):
    summary = (
        excel_splitter.SplitterBuilder()
        .data_only()
        .use_snake_case_names()
        .build()
        .split(path)
    )
    return summary


# ── 10. Plug in a custom writer (e.g. CSV writer) ─────────────────────

def example_custom_writer(path: str):
    """
    Demonstrates the open/closed principle: swap the writer without
    touching any other part of the module.
    """
    import csv
    from excel_splitter.base import BaseSheetWriter
    from pathlib import Path

    class CsvSheetWriter(BaseSheetWriter):
        def write(self, source_sheet, output_path: Path) -> None:
            csv_path = output_path.with_suffix(".csv")
            with open(csv_path, "w", newline="", encoding="utf-8") as f:
                writer = csv.writer(f)
                for row in source_sheet.iter_rows(values_only=True):
                    writer.writerow(row)

    from excel_splitter.readers.openpyxl_reader import OpenpyxlReader
    from excel_splitter import ExcelSplitter, IncludeAllFilter, SafeNameStrategy, ConsoleObserver

    splitter = ExcelSplitter(
        reader=OpenpyxlReader(data_only=True),
        writer=CsvSheetWriter(),
        sheet_filter=IncludeAllFilter(),
        naming_strategy=SafeNameStrategy(),
        observer=ConsoleObserver(),
    )
    return splitter.split(path)

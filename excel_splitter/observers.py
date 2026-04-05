"""
observers.py — Concrete Observer implementations.
Design pattern: Observer.
"""
from __future__ import annotations
from pathlib import Path
from excel_splitter.base import BaseProgressObserver, SplitResult, SplitSummary
from excel_splitter.logger import get_logger

log = get_logger(__name__)

class ConsoleObserver(BaseProgressObserver):
    def on_start(self, source_file: Path, total_sheets: int) -> None:
        log.info("Starting split | file=%s | sheets=%d", source_file.name, total_sheets)
        print(f"\nSplitting '{source_file.name}' — {total_sheets} sheet(s) found")
        print("-" * 50)

    def on_sheet_complete(self, result: SplitResult) -> None:
        if result.success:
            log.info("OK | sheet=%-30s -> %s", result.sheet_name, result.output_file.name)
            print(f"  [OK]   {result.sheet_name!r:30s} → {result.output_file.name}")
        else:
            log.error("FAIL | sheet=%-30s | %s", result.sheet_name, result.error)
            print(f"  [ERR]  {result.sheet_name!r:30s}   {result.error}")

    def on_finish(self, summary: SplitSummary) -> None:
        log.info("Finished | succeeded=%d/%d | output=%s",
            len(summary.succeeded), summary.total,
            summary.results[0].output_folder if summary.results else "n/a")
        print("-" * 50)
        print(f"Done.  {len(summary.succeeded)}/{summary.total} succeeded"
              + (f"  ({len(summary.failed)} failed)" if summary.failed else ""))
        if summary.results:
            print(f"Output → {summary.results[0].output_folder}\n")


class SilentObserver(BaseProgressObserver):
    def on_start(self, source_file: Path, total_sheets: int) -> None:
        log.info("Starting split (silent) | file=%s | sheets=%d", source_file.name, total_sheets)

    def on_sheet_complete(self, result: SplitResult) -> None:
        if result.success:
            log.info("OK | sheet=%s -> %s", result.sheet_name, result.output_file.name)
        else:
            log.error("FAIL | sheet=%s | %s", result.sheet_name, result.error)

    def on_finish(self, summary: SplitSummary) -> None:
        log.info("Finished (silent) | succeeded=%d/%d", len(summary.succeeded), summary.total)


class CallbackObserver(BaseProgressObserver):
    def __init__(self, on_start=None, on_sheet_complete=None, on_finish=None):
        self._on_start = on_start or (lambda *a: None)
        self._on_sheet = on_sheet_complete or (lambda *a: None)
        self._on_finish = on_finish or (lambda *a: None)

    def on_start(self, source_file: Path, total_sheets: int) -> None:
        log.info("Starting split (callback) | file=%s | sheets=%d", source_file.name, total_sheets)
        self._on_start(source_file, total_sheets)

    def on_sheet_complete(self, result: SplitResult) -> None:
        if result.success:
            log.info("OK | sheet=%s", result.sheet_name)
        else:
            log.error("FAIL | sheet=%s | %s", result.sheet_name, result.error)
        self._on_sheet(result)

    def on_finish(self, summary: SplitSummary) -> None:
        log.info("Finished (callback) | succeeded=%d/%d", len(summary.succeeded), summary.total)
        self._on_finish(summary)

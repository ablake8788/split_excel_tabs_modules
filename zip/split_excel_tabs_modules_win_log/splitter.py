"""
splitter.py — Core ExcelSplitter orchestrator.
Design patterns: Facade, Builder, Observer, Strategy.
"""
from __future__ import annotations
from pathlib import Path
from excel_splitter.base import BaseWorkbookReader, BaseSheetWriter, BaseProgressObserver, SplitResult, SplitSummary
from excel_splitter.readers.openpyxl_reader import OpenpyxlReader
from excel_splitter.writers.openpyxl_writer import OpenpyxlSheetWriter
from excel_splitter.strategies.filters import IncludeAllFilter
from excel_splitter.strategies.naming import SafeNameStrategy
from excel_splitter.observers import ConsoleObserver
from excel_splitter.logger import get_logger

log = get_logger(__name__)

class ExcelSplitter:
    def __init__(self, reader, writer, sheet_filter, naming_strategy, observer):
        self._reader = reader
        self._writer = writer
        self._filter = sheet_filter
        self._naming = naming_strategy
        self._observer = observer

    def split(self, source_path, output_folder=None):
        source_path = Path(source_path)
        output_folder = self._resolve_output_folder(source_path, output_folder)
        output_folder.mkdir(parents=True, exist_ok=True)
        log.info("Split started | source=%s | output=%s", source_path, output_folder)
        workbook = self._reader.open(source_path)
        all_names = self._reader.get_sheet_names(workbook)
        included = [n for n in all_names if self._filter.should_include(n)]
        excluded = [n for n in all_names if n not in included]
        log.info("Sheets total=%d | included=%d | excluded=%d", len(all_names), len(included), len(excluded))
        if excluded:
            log.debug("Excluded: %s", excluded)
        self._observer.on_start(source_path, len(included))
        summary = SplitSummary(source_file=source_path)
        for sheet_name in included:
            result = self._process_sheet(workbook, sheet_name, output_folder, source_path)
            summary.results.append(result)
            self._observer.on_sheet_complete(result)
        self._reader.close(workbook)
        self._observer.on_finish(summary)
        log.info("Split done | succeeded=%d | failed=%d", len(summary.succeeded), len(summary.failed))
        for r in summary.failed:
            log.error("FAILED sheet=%s | %s", r.sheet_name, r.error)
        return summary

    def _process_sheet(self, workbook, sheet_name, output_folder, source_path):
        out_path = output_folder / self._naming.get_filename(sheet_name)
        log.debug("Processing sheet=%s -> %s", sheet_name, out_path.name)
        try:
            sheet = self._reader.get_sheet(workbook, sheet_name)
            self._writer.write(sheet, out_path)
            log.debug("Saved sheet=%s", sheet_name)
            return SplitResult(source_file=source_path, output_folder=output_folder, sheet_name=sheet_name, output_file=out_path, success=True)
        except Exception as exc:
            log.error("Sheet error | sheet=%s | %s", sheet_name, exc, exc_info=True)
            return SplitResult(source_file=source_path, output_folder=output_folder, sheet_name=sheet_name, output_file=out_path, success=False, error=str(exc))

    @staticmethod
    def _resolve_output_folder(source, folder):
        return Path(folder) if folder is not None else source.parent / source.stem


class SplitterBuilder:
    def __init__(self):
        self._reader = OpenpyxlReader()
        self._writer = OpenpyxlSheetWriter()
        self._filter = IncludeAllFilter()
        self._naming = SafeNameStrategy()
        self._observer = ConsoleObserver()

    def with_reader(self, reader):
        self._reader = reader; return self
    def data_only(self):
        self._reader = OpenpyxlReader(data_only=True); log.debug("data_only=True"); return self
    def with_writer(self, writer):
        self._writer = writer; return self
    def with_filter(self, f):
        self._filter = f; return self
    def include_sheets(self, names):
        from excel_splitter.strategies.filters import IncludeByNameFilter
        self._filter = IncludeByNameFilter(names); log.debug("include=%s", names); return self
    def exclude_sheets(self, names):
        from excel_splitter.strategies.filters import ExcludeByNameFilter
        self._filter = ExcludeByNameFilter(names); log.debug("exclude=%s", names); return self
    def filter_by_regex(self, pattern):
        from excel_splitter.strategies.filters import RegexFilter
        self._filter = RegexFilter(pattern); log.debug("regex=%s", pattern); return self
    def with_naming(self, strategy):
        self._naming = strategy; return self
    def use_snake_case_names(self):
        from excel_splitter.strategies.naming import SnakeCaseNameStrategy
        self._naming = SnakeCaseNameStrategy(); return self
    def prefix_names(self, prefix):
        from excel_splitter.strategies.naming import PrefixedNameStrategy
        self._naming = PrefixedNameStrategy(prefix); return self
    def with_timestamp(self):
        from excel_splitter.strategies.naming import TimestampedNameStrategy
        self._naming = TimestampedNameStrategy(); return self
    def with_observer(self, observer):
        self._observer = observer; return self
    def silent(self):
        from excel_splitter.observers import SilentObserver
        self._observer = SilentObserver(); return self
    def on_progress(self, on_start=None, on_sheet=None, on_finish=None):
        from excel_splitter.observers import CallbackObserver
        self._observer = CallbackObserver(on_start, on_sheet, on_finish); return self
    def build(self):
        log.debug("build | reader=%s writer=%s filter=%s naming=%s observer=%s",
            type(self._reader).__name__, type(self._writer).__name__,
            type(self._filter).__name__, type(self._naming).__name__,
            type(self._observer).__name__)
        return ExcelSplitter(self._reader, self._writer, self._filter, self._naming, self._observer)

"""
readers/openpyxl_reader.py — openpyxl-backed workbook reader.
Design pattern: Template Method.
"""
from __future__ import annotations
from pathlib import Path
from openpyxl import load_workbook
from excel_splitter.base import BaseWorkbookReader
from excel_splitter.logger import get_logger

log = get_logger(__name__)

class OpenpyxlReader(BaseWorkbookReader):
    def __init__(self, read_only: bool = False, data_only: bool = False):
        self._read_only = read_only
        self._data_only = data_only
        log.debug("OpenpyxlReader init | read_only=%s | data_only=%s", read_only, data_only)

    def open(self, path: Path):
        log.debug("Opening workbook | path=%s", path)
        wb = load_workbook(str(path), read_only=self._read_only, data_only=self._data_only)
        log.info("Workbook opened | sheets=%s", wb.sheetnames)
        return wb

    def get_sheet_names(self, workbook) -> list[str]:
        names = workbook.sheetnames
        log.debug("Sheet names: %s", names)
        return names

    def get_sheet(self, workbook, sheet_name: str):
        log.debug("Getting sheet=%s", sheet_name)
        return workbook[sheet_name]

    def close(self, workbook) -> None:
        log.debug("Closing workbook")
        workbook.close()

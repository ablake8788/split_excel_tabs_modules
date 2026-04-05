"""
readers/openpyxl_reader.py — openpyxl-backed workbook reader.
Design pattern: Template Method (implements BaseWorkbookReader).
"""

from __future__ import annotations
from pathlib import Path
from openpyxl import load_workbook
from excel_splitter.base import BaseWorkbookReader


class OpenpyxlReader(BaseWorkbookReader):
    """Reads .xlsx files using openpyxl, preserving formulas and styles."""

    def __init__(self, read_only: bool = False, data_only: bool = False):
        self._read_only = read_only
        self._data_only = data_only

    def open(self, path: Path):
        return load_workbook(
            str(path),
            read_only=self._read_only,
            data_only=self._data_only,
        )

    def get_sheet_names(self, workbook) -> list[str]:
        return workbook.sheetnames

    def get_sheet(self, workbook, sheet_name: str):
        return workbook[sheet_name]

    def close(self, workbook) -> None:
        workbook.close()

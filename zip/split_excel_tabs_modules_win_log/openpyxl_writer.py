"""
writers/openpyxl_writer.py — openpyxl sheet writer.
Design pattern: Template Method.
"""
from __future__ import annotations
from copy import copy
from pathlib import Path
import openpyxl
from excel_splitter.base import BaseSheetWriter
from excel_splitter.logger import get_logger

log = get_logger(__name__)

class OpenpyxlSheetWriter(BaseSheetWriter):
    def write(self, source_sheet, output_path: Path) -> None:
        log.debug("Writing sheet=%s to %s", source_sheet.title, output_path)
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = source_sheet.title
        self._copy_cells(source_sheet, ws)
        self._copy_dimensions(source_sheet, ws)
        self._copy_freeze_panes(source_sheet, ws)
        self._copy_merged_cells(source_sheet, ws)
        wb.save(str(output_path))
        log.debug("Saved | path=%s", output_path)

    def _copy_cells(self, src, dst) -> None:
        count = 0
        for row in src.iter_rows():
            for cell in row:
                dst_cell = dst.cell(row=cell.row, column=cell.column)
                dst_cell.value = cell.value
                if cell.has_style:
                    dst_cell.font = copy(cell.font)
                    dst_cell.border = copy(cell.border)
                    dst_cell.fill = copy(cell.fill)
                    dst_cell.number_format = cell.number_format
                    dst_cell.protection = copy(cell.protection)
                    dst_cell.alignment = copy(cell.alignment)
                count += 1
        log.debug("Copied %d cells", count)

    def _copy_dimensions(self, src, dst) -> None:
        for col, dim in src.column_dimensions.items():
            dst.column_dimensions[col].width = dim.width
            dst.column_dimensions[col].hidden = dim.hidden
        for row_num, dim in src.row_dimensions.items():
            dst.row_dimensions[row_num].height = dim.height
            dst.row_dimensions[row_num].hidden = dim.hidden

    def _copy_freeze_panes(self, src, dst) -> None:
        if src.freeze_panes:
            dst.freeze_panes = src.freeze_panes
            log.debug("Freeze panes copied: %s", src.freeze_panes)

    def _copy_merged_cells(self, src, dst) -> None:
        for merged_range in src.merged_cells.ranges:
            dst.merge_cells(str(merged_range))
        log.debug("Merged cells copied: %d ranges", len(list(src.merged_cells.ranges)))

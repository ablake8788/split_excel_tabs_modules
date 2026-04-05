"""
base.py — Abstract base classes and interfaces for the Excel Splitter module.
Design patterns: Template Method, Strategy interface definitions.
"""

from __future__ import annotations
from abc import ABC, abstractmethod
from dataclasses import dataclass, field
from pathlib import Path
from typing import Protocol, runtime_checkable


@dataclass
class SplitResult:
    """Value object representing the outcome of a split operation."""
    source_file: Path
    output_folder: Path
    sheet_name: str
    output_file: Path
    success: bool
    error: str | None = None

    @property
    def failed(self) -> bool:
        return not self.success


@dataclass
class SplitSummary:
    """Aggregate result of an entire split operation."""
    source_file: Path
    results: list[SplitResult] = field(default_factory=list)

    @property
    def succeeded(self) -> list[SplitResult]:
        return [r for r in self.results if r.success]

    @property
    def failed(self) -> list[SplitResult]:
        return [r for r in self.results if r.failed]

    @property
    def total(self) -> int:
        return len(self.results)

    def __repr__(self) -> str:
        return (
            f"SplitSummary(total={self.total}, "
            f"ok={len(self.succeeded)}, failed={len(self.failed)})"
        )


@runtime_checkable
class SheetFilter(Protocol):
    """Strategy interface: decides which sheets to include."""
    def should_include(self, sheet_name: str) -> bool: ...


@runtime_checkable
class FileNamingStrategy(Protocol):
    """Strategy interface: determines the output file name for a sheet."""
    def get_filename(self, sheet_name: str) -> str: ...


class BaseWorkbookReader(ABC):
    """Template Method base: open a workbook and enumerate sheets."""

    @abstractmethod
    def open(self, path: Path):
        """Open the workbook and return the workbook object."""

    @abstractmethod
    def get_sheet_names(self, workbook) -> list[str]:
        """Return the list of sheet names from the open workbook."""

    @abstractmethod
    def get_sheet(self, workbook, sheet_name: str):
        """Return a single sheet object by name."""

    @abstractmethod
    def close(self, workbook) -> None:
        """Release any resources held by the workbook."""


class BaseSheetWriter(ABC):
    """Template Method base: write one sheet to a new workbook file."""

    @abstractmethod
    def write(self, source_sheet, output_path: Path) -> None:
        """Copy source_sheet content and save to output_path."""


class BaseProgressObserver(ABC):
    """Observer interface: receives notifications during the split process."""

    @abstractmethod
    def on_start(self, source_file: Path, total_sheets: int) -> None: ...

    @abstractmethod
    def on_sheet_complete(self, result: SplitResult) -> None: ...

    @abstractmethod
    def on_finish(self, summary: SplitSummary) -> None: ...

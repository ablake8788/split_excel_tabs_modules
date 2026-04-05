"""
excel_splitter — Split multi-tab Excel workbooks into separate files.

Quick start::

    from excel_splitter import SplitterBuilder

    summary = SplitterBuilder().build().split("report.xlsx")

Design patterns used:
    - Facade        : ExcelSplitter hides all sub-system complexity
    - Builder       : SplitterBuilder assembles ExcelSplitter fluently
    - Strategy      : SheetFilter and FileNamingStrategy are swappable
    - Template Method: BaseWorkbookReader / BaseSheetWriter define the skeleton
    - Observer      : BaseProgressObserver decouples progress reporting
    - Composite     : CompositeFilter chains multiple filters
    - Value Object  : SplitResult / SplitSummary carry immutable results
"""

from excel_splitter.base import (
    SplitResult,
    SplitSummary,
    BaseWorkbookReader,
    BaseSheetWriter,
    BaseProgressObserver,
)
from excel_splitter.splitter import ExcelSplitter, SplitterBuilder
from excel_splitter.observers import ConsoleObserver, SilentObserver, CallbackObserver
from excel_splitter.strategies.filters import (
    IncludeAllFilter,
    IncludeByNameFilter,
    ExcludeByNameFilter,
    RegexFilter,
    CompositeFilter,
)
from excel_splitter.strategies.naming import (
    SafeNameStrategy,
    PrefixedNameStrategy,
    TimestampedNameStrategy,
    SnakeCaseNameStrategy,
)

__all__ = [
    # Core
    "ExcelSplitter",
    "SplitterBuilder",
    # Results
    "SplitResult",
    "SplitSummary",
    # Observers
    "ConsoleObserver",
    "SilentObserver",
    "CallbackObserver",
    # Filters
    "IncludeAllFilter",
    "IncludeByNameFilter",
    "ExcludeByNameFilter",
    "RegexFilter",
    "CompositeFilter",
    # Naming
    "SafeNameStrategy",
    "PrefixedNameStrategy",
    "TimestampedNameStrategy",
    "SnakeCaseNameStrategy",
    # Base classes (for extension)
    "BaseWorkbookReader",
    "BaseSheetWriter",
    "BaseProgressObserver",
]

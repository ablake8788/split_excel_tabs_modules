"""
strategies/filters.py — SheetFilter strategy implementations.
Design pattern: Strategy, Composite.
"""
from __future__ import annotations
import re
from excel_splitter.logger import get_logger

log = get_logger(__name__)

class IncludeAllFilter:
    def should_include(self, sheet_name: str) -> bool:
        return True

class ExcludeByNameFilter:
    def __init__(self, excluded: list[str]):
        self._excluded = {n.lower() for n in excluded}
        log.debug("ExcludeByNameFilter | excluded=%s", list(self._excluded))

    def should_include(self, sheet_name: str) -> bool:
        result = sheet_name.lower() not in self._excluded
        if not result:
            log.debug("Excluded sheet: %s", sheet_name)
        return result

class IncludeByNameFilter:
    def __init__(self, allowed: list[str]):
        self._allowed = {n.lower() for n in allowed}
        log.debug("IncludeByNameFilter | allowed=%s", list(self._allowed))

    def should_include(self, sheet_name: str) -> bool:
        result = sheet_name.lower() in self._allowed
        if not result:
            log.debug("Skipped sheet (not in allowlist): %s", sheet_name)
        return result

class RegexFilter:
    def __init__(self, pattern: str, flags: int = re.IGNORECASE):
        self._pattern = re.compile(pattern, flags)
        log.debug("RegexFilter | pattern=%s", pattern)

    def should_include(self, sheet_name: str) -> bool:
        result = bool(self._pattern.search(sheet_name))
        if not result:
            log.debug("Regex skipped sheet: %s", sheet_name)
        return result

class CompositeFilter:
    """Combine multiple filters with AND logic. Design pattern: Composite."""
    def __init__(self, *filters):
        self._filters = list(filters)
        log.debug("CompositeFilter | filters=%d", len(self._filters))

    def add(self, f) -> "CompositeFilter":
        self._filters.append(f)
        return self

    def should_include(self, sheet_name: str) -> bool:
        result = all(f.should_include(sheet_name) for f in self._filters)
        log.debug("CompositeFilter | sheet=%s | result=%s", sheet_name, result)
        return result

"""
strategies/naming.py — FileNamingStrategy implementations.
Design pattern: Strategy.
"""
from __future__ import annotations
import re
from datetime import datetime
from excel_splitter.logger import get_logger

log = get_logger(__name__)

class SafeNameStrategy:
    _UNSAFE = re.compile(r'[^\w\s\-]')
    def get_filename(self, sheet_name: str) -> str:
        safe = self._UNSAFE.sub('_', sheet_name).strip()
        filename = f"{safe}.xlsx"
        log.debug("SafeNameStrategy | '%s' -> '%s'", sheet_name, filename)
        return filename

class PrefixedNameStrategy:
    def __init__(self, prefix: str):
        self._prefix = prefix
        self._inner = SafeNameStrategy()
        log.debug("PrefixedNameStrategy | prefix=%s", prefix)
    def get_filename(self, sheet_name: str) -> str:
        base = self._inner.get_filename(sheet_name)
        filename = f"{self._prefix}_{base}"
        log.debug("PrefixedNameStrategy | '%s' -> '%s'", sheet_name, filename)
        return filename

class TimestampedNameStrategy:
    def __init__(self, fmt: str = "%Y%m%d_%H%M%S"):
        self._fmt = fmt
        self._inner = SafeNameStrategy()
        self._ts = datetime.now().strftime(self._fmt)
        log.debug("TimestampedNameStrategy | ts=%s", self._ts)
    def get_filename(self, sheet_name: str) -> str:
        name = self._inner.get_filename(sheet_name).replace('.xlsx', '')
        filename = f"{name}_{self._ts}.xlsx"
        log.debug("TimestampedNameStrategy | '%s' -> '%s'", sheet_name, filename)
        return filename

class SnakeCaseNameStrategy:
    def get_filename(self, sheet_name: str) -> str:
        s = re.sub(r'[\s\-]+', '_', sheet_name.strip())
        s = re.sub(r'[^\w]', '', s)
        filename = f"{s.lower()}.xlsx"
        log.debug("SnakeCaseNameStrategy | '%s' -> '%s'", sheet_name, filename)
        return filename

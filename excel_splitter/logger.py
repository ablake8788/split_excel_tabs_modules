"""
logger.py — Central logging configuration for excel_splitter.

All modules import get_logger() from here.
Log file is saved to:  logs/excel_splitter.log  (beside the project root)

Usage in any module:
    from excel_splitter.logger import get_logger
    log = get_logger(__name__)
    log.info("Something happened")
    log.warning("Something looks off")
    log.error("Something failed")
"""

import logging
import sys
from pathlib import Path
from logging.handlers import RotatingFileHandler

# Log folder sits beside the project root
LOG_DIR = Path(__file__).parent.parent / "logs"
LOG_DIR.mkdir(exist_ok=True)
LOG_FILE = LOG_DIR / "excel_splitter.log"

# Format: timestamp | level | module | message
LOG_FORMAT = "%(asctime)s | %(levelname)-8s | %(name)-40s | %(message)s"
DATE_FORMAT = "%Y-%m-%d %H:%M:%S"

_configured = False


def _configure():
    global _configured
    if _configured:
        return

    root = logging.getLogger("excel_splitter")
    root.setLevel(logging.DEBUG)

    # File handler — rotating, max 5MB, keep 3 backups
    fh = RotatingFileHandler(
        LOG_FILE,
        maxBytes=5 * 1024 * 1024,
        backupCount=3,
        encoding="utf-8",
    )
    fh.setLevel(logging.DEBUG)
    fh.setFormatter(logging.Formatter(LOG_FORMAT, datefmt=DATE_FORMAT))

    # Console handler — INFO and above only
    ch = logging.StreamHandler(sys.stdout)
    ch.setLevel(logging.INFO)
    ch.setFormatter(logging.Formatter(LOG_FORMAT, datefmt=DATE_FORMAT))

    root.addHandler(fh)
    root.addHandler(ch)
    root.propagate = False

    _configured = True


def get_logger(name: str) -> logging.Logger:
    """Return a logger scoped to the given module name."""
    _configure()
    return logging.getLogger(name)

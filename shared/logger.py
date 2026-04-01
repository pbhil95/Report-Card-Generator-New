"""
logger.py  -  Shared, thread-safe logging module for all Report Card generators.

Usage:
    from shared.logger import get_logger
    logger = get_logger('XI')          # creates/gets logger for ReportCard XI
    logger.info("Starting generation...")
    logger.warning("Roll 12: APAR ID is non-standard")
    logger.error("Something failed", exc_info=True)  # includes full traceback

Log files:
    ReportCard XI/logs/reportcard_xi.log
    ReportCard IX/logs/reportcard_ix.log
    ReportCard VI-VIII/logs/reportcard_vi_viii.log

Each file rotates at 2 MB, keeping 3 backups.
"""

from __future__ import annotations

import logging
import sys
from logging.handlers import RotatingFileHandler
from pathlib import Path

# ---------------------------------------------------------------------------
#  Constants
# ---------------------------------------------------------------------------

_LOG_FORMAT = "%(asctime)s | %(levelname)-8s | %(module)-22s | %(message)s"
_DATE_FORMAT = "%Y-%m-%d %H:%M:%S"
_MAX_BYTES = 2 * 1024 * 1024   # 2 MB
_BACKUP_COUNT = 3

# Map format name -> subdirectory name inside the repo root
_FORMAT_DIRS: dict[str, str] = {
    "XI":    "ReportCard XI",
    "IX":    "ReportCard IX",
    "VI":    "ReportCard VI-VIII",     # also accepts "VI-VIII"
    "VI-VIII": "ReportCard VI-VIII",
}

# Map format name -> log filename stem
_LOG_STEMS: dict[str, str] = {
    "XI":    "reportcard_xi",
    "IX":    "reportcard_ix",
    "VI":    "reportcard_vi_viii",
    "VI-VIII": "reportcard_vi_viii",
}

# Internal registry so get_logger() is idempotent
_loggers: dict[str, logging.Logger] = {}


# ---------------------------------------------------------------------------
#  Public API
# ---------------------------------------------------------------------------

def get_logger(format_name: str, base_dir: Path | None = None) -> logging.Logger:
    """
    Return a configured Logger for the given format (XI / IX / VI-VIII).

    Calling get_logger() multiple times with the same format_name is safe
    and always returns the same Logger instance (idempotent).

    Parameters
    ----------
    format_name : str
        One of 'XI', 'IX', 'VI', or 'VI-VIII'.
    base_dir : Path, optional
        The root directory of the format folder (e.g. path to 'ReportCard XI').
        If omitted the function tries to auto-discover it relative to this
        file's location or sys.executable (frozen mode).
    """
    key = format_name.upper()
    if key in _loggers:
        return _loggers[key]

    logger = logging.getLogger(f"reportcard.{key}")
    logger.setLevel(logging.DEBUG)

    if logger.handlers:
        # Already configured by a previous call in the same process
        _loggers[key] = logger
        return logger

    # -- Resolve log directory ------------------------------------------
    log_dir = _resolve_log_dir(key, base_dir)
    log_dir.mkdir(parents=True, exist_ok=True)

    stem = _LOG_STEMS.get(key, f"reportcard_{key.lower()}")
    log_file = log_dir / f"{stem}.log"

    formatter = logging.Formatter(fmt=_LOG_FORMAT, datefmt=_DATE_FORMAT)

    # -- Rotating file handler ------------------------------------------
    try:
        fh = RotatingFileHandler(
            log_file,
            maxBytes=_MAX_BYTES,
            backupCount=_BACKUP_COUNT,
            encoding="utf-8",
        )
        fh.setLevel(logging.DEBUG)
        fh.setFormatter(formatter)
        logger.addHandler(fh)
    except Exception as exc:
        # If file cannot be opened (permissions, locked), fall through to stream only
        print(f"[logger] WARNING: Cannot open log file {log_file}: {exc}", file=sys.stderr)

    # -- Console / stream handler (optional, mirrors existing print behaviour) --
    sh = logging.StreamHandler(sys.stdout)
    sh.setLevel(logging.DEBUG)
    sh.setFormatter(formatter)
    logger.addHandler(sh)

    # Prevent double-logging if the root logger also has handlers
    logger.propagate = False

    _loggers[key] = logger
    logger.info("=" * 60)
    logger.info(f"Application started — ReportCard {format_name}")
    logger.info(f"Log file: {log_file}")
    logger.info("=" * 60)
    return logger


def get_log_path(format_name: str, base_dir: Path | None = None) -> Path | None:
    """Return the Path of the active log file for the given format, or None."""
    key = format_name.upper()
    log_dir = _resolve_log_dir(key, base_dir)
    stem = _LOG_STEMS.get(key, f"reportcard_{key.lower()}")
    return log_dir / f"{stem}.log"


# ---------------------------------------------------------------------------
#  Internal helpers
# ---------------------------------------------------------------------------

def _resolve_log_dir(format_key: str, base_dir: Path | None) -> Path:
    """Determine where to put the logs/ folder for this format."""

    # 1. If caller supplied an explicit base_dir, use it directly
    if base_dir is not None:
        return base_dir / "logs"

    # 2. Frozen exe: logs go next to the exe
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent / "logs"

    # 3. Source run: locate this file and walk up to find the repo root,
    #    then descend into the correct format subdirectory.
    here = Path(__file__).resolve()          # …/shared/logger.py
    repo_root = here.parent.parent           # …/ (the workspace root)

    subdir = _FORMAT_DIRS.get(format_key)
    if subdir:
        candidate = repo_root / subdir / "logs"
        return candidate

    # Fallback: put logs in the repo root
    return repo_root / "logs"

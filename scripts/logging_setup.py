"""Console + file logging shared by all entry points; one log file per run."""
from __future__ import annotations

import logging
from datetime import datetime
from pathlib import Path

from scripts.config import LOG_DIR, LOG_FILE_PREFIX, LOG_FILES_TO_KEEP


def run_log_path(log_dir: Path = LOG_DIR, now: datetime | None = None) -> Path:
    stamp = (now or datetime.now()).strftime("%Y-%m-%d_%H%M%S")
    return log_dir / f"{LOG_FILE_PREFIX}{stamp}.log"


def prune_logs(log_dir: Path, keep: int) -> tuple[Path, ...]:
    """Delete all but the newest `keep` run logs; timestamped names sort chronologically."""
    logs = sorted(log_dir.glob(f"{LOG_FILE_PREFIX}*.log"))
    stale = tuple(logs[:-keep] if keep > 0 else logs)
    for path in stale:
        path.unlink()
    return stale


def configure_logging(log_dir: Path = LOG_DIR, keep: int = LOG_FILES_TO_KEEP,
                      level: int = logging.INFO) -> Path:
    log_dir.mkdir(parents=True, exist_ok=True)
    prune_logs(log_dir, keep - 1)
    log_file = run_log_path(log_dir)
    logging.basicConfig(
        level=level,
        format="%(asctime)s %(levelname)-7s %(name)s: %(message)s",
        handlers=[logging.StreamHandler(), logging.FileHandler(log_file, encoding="utf-8")],
        force=True,
    )
    return log_file

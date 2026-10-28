"""Where a run's files go: output/<date>/{debug,downloads}/ plus the final files at top level."""
from __future__ import annotations

import datetime as dt
from pathlib import Path


def run_dir(cfg, date: dt.date | None = None) -> Path:
    d = (date or dt.date.today()).strftime(cfg.output.date_format)
    p = Path(cfg.output.root) / d
    p.mkdir(parents=True, exist_ok=True)
    return p


def debug_dir(cfg, out: Path) -> Path:
    p = out / getattr(cfg.output, "debug_subdir", "debug")
    p.mkdir(parents=True, exist_ok=True)
    return p


def downloads_dir(cfg, out: Path) -> Path:
    p = out / getattr(cfg.output, "downloads_subdir", "downloads")
    p.mkdir(parents=True, exist_ok=True)
    return p

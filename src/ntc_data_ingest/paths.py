"""Where a run's files go:  output/<date>/run_NN_HHMM/{debug,downloads,reports}/ + top-level results."""
from __future__ import annotations

import datetime as dt
import re
from pathlib import Path

_RUN_RX = re.compile(r"^run_(\d+)")


def date_dir(cfg, date: dt.date | None = None) -> Path:
    d = (date or dt.date.today()).strftime(cfg.output.date_format)
    p = Path(cfg.output.root) / d
    p.mkdir(parents=True, exist_ok=True)
    return p


def _runs(day: Path) -> list[Path]:
    runs = [p for p in day.iterdir() if p.is_dir() and _RUN_RX.match(p.name)]
    return sorted(runs, key=lambda p: (int(_RUN_RX.match(p.name).group(1)), p.name))


def new_run_dir(cfg, now: dt.datetime | None = None) -> Path:
    """Create the next run folder for today, e.g. output/2026-10-28/run_03_1412."""
    now = now or dt.datetime.now()
    day = date_dir(cfg, now.date())
    existing = _runs(day)
    n = (int(_RUN_RX.match(existing[-1].name).group(1)) + 1) if existing else 1
    fmt = getattr(cfg.output, "run_dir_format", "run_{n:02d}_{time}")
    while True:
        p = day / fmt.format(n=n, time=now.strftime("%H%M"), date=now.strftime(cfg.output.date_format))
        if not p.exists():
            break
        n += 1
    p.mkdir(parents=True, exist_ok=False)
    return p


def latest_run_dir(cfg, create: bool = True) -> Path:
    """Most recent run folder of today (for single-step commands); optionally create one."""
    day = date_dir(cfg)
    existing = _runs(day)
    if existing:
        return existing[-1]
    if create:
        return new_run_dir(cfg)
    raise FileNotFoundError(f"No run folder in {day} yet")


def resolve_run_dir(cfg, explicit: str | None, create_new: bool = False) -> Path:
    """--run FOLDER if given (absolute, or relative to the project), else latest/new run of today."""
    if explicit:
        p = Path(explicit)
        if not p.is_absolute():
            p = Path(cfg._root) / p
        if not p.is_dir():
            raise FileNotFoundError(f"Run folder not found: {p}")
        return p
    return new_run_dir(cfg) if create_new else latest_run_dir(cfg)


def debug_dir(cfg, run: Path) -> Path:
    p = run / getattr(cfg.output, "debug_subdir", "debug")
    p.mkdir(parents=True, exist_ok=True)
    return p


def downloads_dir(cfg, run: Path) -> Path:
    p = run / getattr(cfg.output, "downloads_subdir", "downloads")
    p.mkdir(parents=True, exist_ok=True)
    return p


# backwards-compatible name used by older modules
def run_dir(cfg, date: dt.date | None = None) -> Path:  # pragma: no cover
    return latest_run_dir(cfg)

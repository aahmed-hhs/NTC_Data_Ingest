"""Load config.yaml (next to the project root) into a simple attribute object."""
from __future__ import annotations

import os
from pathlib import Path
from types import SimpleNamespace
from typing import Any

import yaml


def _ns(obj: Any) -> Any:
    if isinstance(obj, dict):
        return SimpleNamespace(**{k: _ns(v) for k, v in obj.items()})
    if isinstance(obj, list):
        return [_ns(v) for v in obj]
    return obj


def find_config(explicit: str | None = None) -> Path:
    if explicit:
        p = Path(explicit)
        if not p.is_file():
            raise FileNotFoundError(f"Config not found: {p}")
        return p
    # project root = two levels above src/vetting_table/config.py, or the CWD
    for candidate in (
        Path.cwd() / "config.yaml",
        Path(__file__).resolve().parents[2] / "config.yaml",
    ):
        if candidate.is_file():
            return candidate
    raise FileNotFoundError("config.yaml not found (run from the project folder or pass --config)")


def _merge(base: dict, extra: dict) -> dict:
    """Overlay extra on base, section by section."""
    for k, v in extra.items():
        if isinstance(v, dict) and isinstance(base.get(k), dict):
            _merge(base[k], v)
        else:
            base[k] = v
    return base


def load_config(explicit: str | None = None) -> SimpleNamespace:
    path = find_config(explicit)
    with open(path, "r", encoding="utf-8") as fh:
        raw = yaml.safe_load(fh) or {}
    local = path.with_name("config.local.yaml")   # secrets; ignored by Git
    if local.is_file():
        with open(local, "r", encoding="utf-8") as fh:
            _merge(raw, yaml.safe_load(fh) or {})
    cfg = _ns(raw)
    cfg._path = str(path)
    cfg._root = str(path.resolve().parent)
    # relative folder settings live inside the project folder
    for section, key in (("input", "inbox"), ("output", "root")):
        sec = getattr(cfg, section, None)
        val = getattr(sec, key, None) if sec else None
        if val and not Path(val).is_absolute():
            setattr(sec, key, str((path.resolve().parent / val).resolve()))
    # keep localhost traffic off the corporate proxy
    os.environ.setdefault("NO_PROXY", "127.0.0.1,localhost")
    os.environ.setdefault("no_proxy", "127.0.0.1,localhost")
    return cfg

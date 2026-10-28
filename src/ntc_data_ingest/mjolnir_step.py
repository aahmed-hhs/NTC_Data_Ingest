"""Steps 7-9: run Mjolnir's Portal Extractor processing directly (no browser).

Equivalent to: upload vetting table -> tick "Add NTC Derog Excel Sheet" -> upload derog
workbook + password -> "Process Portal Data" -> "Download Processed Data as Excel".
"""
from __future__ import annotations

import datetime as dt
import subprocess
import sys
from pathlib import Path

RUNNER = Path(__file__).with_name("_mjolnir_runner.py")


def _mjolnir_python(cfg) -> Path:
    root = Path(cfg.mjolnir.root)
    if not root.is_dir():
        raise FileNotFoundError(f"Mjolnir folder not found: {root} (mjolnir.root in config.yaml)")
    explicit = getattr(cfg.mjolnir, "python", None)
    candidates = [Path(explicit)] if explicit else []
    candidates += [root / ".venv" / "Scripts" / "python.exe", root / ".venv" / "bin" / "python"]
    for c in candidates:
        if c.is_file():
            return c
    raise FileNotFoundError(
        "Mjolnir's Python was not found. Expected " + " or ".join(str(c) for c in candidates)
        + " (set mjolnir.python in config.yaml)")


def output_name(cfg) -> str:
    """Same naming as the app: processed_portal_data_MM-DD-YYYY_HHMM.xlsx (configurable)."""
    pattern = getattr(cfg.mjolnir, "output_name", "processed_portal_data_{stamp}.xlsx")
    return pattern.format(stamp=dt.datetime.now().strftime("%m-%d-%Y_%H%M"),
                          date=dt.date.today().strftime(cfg.output.date_format))


def process_with_mjolnir(cfg, table_path: Path, derog_path: Path | None, derog_password: str | None,
                         out_dir: Path, log=print) -> Path:
    root = Path(cfg.mjolnir.root)
    py = _mjolnir_python(cfg)
    mode = cfg.mjolnir.mode
    target = out_dir / output_name(cfg)

    cmd = [str(py), str(RUNNER), "--table", str(table_path), "--mode", mode, "--out", str(target)]
    if derog_path is not None:
        cmd += ["--derog", str(derog_path)]
        if derog_password:
            cmd += ["--password", derog_password]

    log(f"Mjolnir mode   : {mode}")
    log(f"Running Mjolnir Portal Extractor processing with {py} ...")
    proc = subprocess.run(cmd, cwd=str(root), capture_output=True, text=True,
                          encoding="utf-8", errors="replace")
    # Streamlit prints warnings when its functions are used outside an app; keep the useful lines.
    interesting = [ln for ln in (proc.stdout + "\n" + proc.stderr).splitlines()
                   if ln.strip() and not ln.startswith(("Warning: to view", "  Streamlit", "  streamlit run"))
                   and "to view this Streamlit app" not in ln]
    for ln in interesting[-15:]:
        log("  | " + ln)
    if proc.returncode != 0 or not target.is_file():
        raise RuntimeError(f"Mjolnir processing failed (exit code {proc.returncode}); see lines above.")
    return target

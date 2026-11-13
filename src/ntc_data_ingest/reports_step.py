"""Step 12: generate the DS and SVP Word reports with Mjolnir's Report Generator for the cases
added to the tracker in this run.

Mjolnir reads the tracker with pandas. The tracker we save holds live formulas (AGE, TENDER AGE
FLAG, AGE OUT FLAG) without cached results, so for the report run we feed Mjolnir a copy in which
those cells, for the new rows only, contain the computed values (same logic as the formulas).
"""
from __future__ import annotations

import datetime as dt
import glob
import subprocess
from pathlib import Path

import openpyxl

from .mjolnir_step import _mjolnir_python
from .paths import debug_dir

RUNNER = Path(__file__).with_name("_mjolnir_reports.py")


# ----------------------------------------------------------------------------- formula equivalents
def _years_between(dob: dt.date, today: dt.date) -> int:
    y = today.year - dob.year
    if (today.month, today.day) < (dob.month, dob.day):
        y -= 1
    return y


def _add_years(d: dt.date, n: int) -> dt.date:
    try:
        return d.replace(year=d.year + n)
    except ValueError:  # 29 Feb
        return d.replace(year=d.year + n, day=28)


def _months_between(a: dt.date, b: dt.date) -> int:
    """Whole months from a to b (DATEDIF ..., "M")."""
    m = (b.year - a.year) * 12 + (b.month - a.month)
    if b.day < a.day:
        m -= 1
    return max(m, 0)


def flag_values(dob, today: dt.date | None = None) -> tuple:
    """(AGE, TENDER AGE FLAG, AGE OUT FLAG) exactly as the tracker's formulas compute them."""
    today = today or dt.date.today()
    if isinstance(dob, dt.datetime):
        dob = dob.date()
    if not isinstance(dob, dt.date):
        return None, None, None
    age = _years_between(dob, today)
    tender = "Tender Age" if age <= 10 else "N/A"
    eighteenth = _add_years(dob, 18)
    if today >= eighteenth:
        age_out = "Over 18"
    elif _months_between(today, eighteenth) <= 6:
        age_out = "Aging Out Within 6 Months"
    else:
        age_out = "N/A"
    return age, tender, age_out


def _norm_key(s) -> str:
    """The normalisation Mjolnir applies to column names and type-config keys."""
    s = str(s).casefold()
    for ch in ("#", " ", "(", ")", "-"):
        s = s.replace(ch, "")
    return s


_TYPE_KEYS = {"Pending ORR Appointments": "col_types_pending_orr",
              "Release Requests": "col_types_release_requests"}


def _numeric_columns(cfg, sheet: str) -> set[str]:
    """Normalised names of the columns Mjolnir casts to a numeric type (Int64, float, ...) for
    this sheet. Mjolnir applies those casts with a strict astype(), so one stray text cell in
    such a column aborts the whole report run."""
    import yaml
    path = Path(cfg.mjolnir.root) / "config" / "col_types_config.yaml"
    key = _TYPE_KEYS.get(sheet)
    if not key or not path.is_file():
        return set()
    types = (yaml.safe_load(path.read_text(encoding="utf-8")) or {}).get(key) or {}
    return {_norm_key(k) for k, v in types.items() if str(v).lower().startswith(("int", "float"))}


def _is_blankish(v) -> bool:
    """Text that looks empty: '', spaces, non-breaking spaces (\\xa0), zero-width characters."""
    return isinstance(v, str) and v.replace("\u200b", "").replace("\ufeff", "").strip() == ""


def _clean_numeric_columns(ws, cfg, sheet: str, log) -> None:
    """In the report-input copy only: blank-looking text in numeric columns becomes a truly empty
    cell (pasted rows often carry a non-breaking space in every empty cell). Real non-numeric
    text is reported clearly instead of crashing Mjolnir with a bare pandas traceback."""
    wanted = _numeric_columns(cfg, sheet)
    cols = {c.column: str(c.value).strip() for c in ws[1] if c.value is not None and _norm_key(c.value) in wanted}
    if not cols:
        return
    cleaned = {c: [] for c in cols}
    bad = {c: [] for c in cols}
    for (r, c), cell in ws._cells.items():
        if r == 1 or c not in cols:
            continue
        v = cell.value
        if not isinstance(v, str) or v.startswith("="):   # numbers, dates, formulas: leave alone
            continue
        if _is_blankish(v):
            cell.value = None
            cleaned[c].append(r)
            continue
        try:
            float(v.replace(",", ""))
        except ValueError:
            bad[c].append((r, v))
    for c, rows in cleaned.items():
        if rows:
            rows.sort()
            log(f"  report input: cleared {len(rows)} blank-looking cell(s) in '{cols[c]}' "
                f"(rows {rows[0]}-{rows[-1]}; the tracker itself is unchanged)")
    problems = [(cols[c], sorted(b)) for c, b in bad.items() if b]
    if problems:
        lines = []
        for name, b in problems:
            shown = ", ".join(f"row {r}: {v!r}" for r, v in b[:5])
            lines.append(f"  - '{name}': {shown}" + (f" (+{len(b) - 5} more)" if len(b) > 5 else ""))
        raise RuntimeError("The tracker has text where Mjolnir's Report Generator needs a number:\n"
                           + "\n".join(lines)
                           + "\n  Correct or clear those cells in the tracker (SharePoint), then run again.")


def build_report_input(cfg, tracker_path: Path, sheet: str, new_rows: list[int], out_path: Path, log) -> Path:
    """Copy of the updated tracker with computed values in the new rows' formula columns."""
    log("Preparing report input (formula values for the new rows)...")
    wb = openpyxl.load_workbook(tracker_path)
    ws = wb[sheet]
    _clean_numeric_columns(ws, cfg, sheet, log)
    hdr = {" ".join(str(c.value).split()).upper(): c.column for c in ws[1] if c.value is not None}
    dob_c, age_c, tender_c, ageout_c = (hdr.get(k) for k in ("UAC DOB", "AGE", "TENDER AGE FLAG", "AGE OUT FLAG"))
    for r in new_rows:
        age, tender, age_out = flag_values(ws.cell(r, dob_c).value if dob_c else None)
        if age_c and age is not None:
            ws.cell(r, age_c).value = age
        if tender_c and tender is not None:
            ws.cell(r, tender_c).value = tender
        if ageout_c and age_out is not None:
            ws.cell(r, ageout_c).value = age_out
    wb.save(out_path)
    return out_path


# ----------------------------------------------------------------------------- runs
def _find_template(cfg, run) -> Path:
    tdir = getattr(cfg.reports, "templates_dir", None) or str(Path(cfg.mjolnir.root) / "Templates")
    pattern = getattr(run, "template", None) or getattr(run, "template_pattern")
    p = Path(pattern)
    if p.is_absolute() and p.is_file():
        return p
    cands = sorted(glob.glob(str(Path(tdir) / pattern)), key=lambda x: Path(x).stat().st_mtime)
    if not cands:
        raise FileNotFoundError(f"No template matching {pattern!r} in {tdir}")
    return Path(cands[-1])


def generate_reports(cfg, tracker_path: Path, new_rows: list[int], tracking_numbers: list[str],
                     out_dir: Path, log=print) -> list[Path]:
    rp = cfg.reports
    sheet = getattr(rp, "sheet", "Pending ORR Appointments")
    py = _mjolnir_python(cfg)
    root = Path(cfg.mjolnir.root)

    stamp = dt.datetime.now().strftime("%H%M%S")
    report_input = build_report_input(cfg, tracker_path, sheet, new_rows,
                                      debug_dir(cfg, out_dir) / f"report_input_{stamp}.xlsx", log)

    base = out_dir / getattr(rp, "subdir", "reports")
    results: list[Path] = []
    for run in rp.runs:
        name = getattr(run, "name", "run")
        template = _find_template(cfg, run)
        dest = base / name
        dest.mkdir(parents=True, exist_ok=True)
        cmd = [str(py), str(RUNNER),
               "--template", str(template), "--xlsx", str(report_input), "--sheet", sheet,
               "--id-col", getattr(rp, "id_column", "TRACKING NUMBER"),
               "--suffix", getattr(run, "suffix", "_Output File"),
               "--out-dir", str(dest)]
        if getattr(rp, "append_ssn", True):
            cmd.append("--use-ssn")
        if getattr(rp, "filter_to_new_rows", True) and tracking_numbers:
            cmd += ["--filter-col", getattr(rp, "id_column", "TRACKING NUMBER"), "--rows", *tracking_numbers]
        log(f"Report run '{name}': template {template.name}, suffix '{getattr(run, 'suffix', '')}', "
            f"{len(tracking_numbers)} tracking number(s)")
        proc = subprocess.run(cmd, cwd=str(root), capture_output=True, text=True,
                              encoding="utf-8", errors="replace")
        raw = (proc.stdout + "\n" + proc.stderr).splitlines()
        gen = [ln[len("GENERATED "):] for ln in raw if ln.startswith("GENERATED ")]
        # Mjolnir is chatty (auto-matching, column formatting); keep only problems unless it failed
        noise = ("Auto-matched", "Formatting column", "Appending", "Applying SSN", "Streamlit", "TOTAL=",
                 "No good match found", "dtype=", "       '", "Index([")
        keep = [ln for ln in raw if ln.strip() and not ln.startswith("GENERATED ")
                and not any(k in ln for k in noise)]
        if proc.returncode != 0:
            keep = [ln for ln in raw if ln.strip() and not ln.startswith("GENERATED ")][-25:]
        for ln in keep[-12:]:
            log("  | " + ln[:160])
        if proc.returncode != 0:
            raise RuntimeError(f"Report run '{name}' failed (exit {proc.returncode}); see lines above.")
        for g in gen:
            log(f"  + {name}/{g}")
        log(f"  {len(gen)} document(s) -> {dest}")
        results.append(dest)
    return results

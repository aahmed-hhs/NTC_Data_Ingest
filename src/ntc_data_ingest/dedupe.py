"""Duplicate UAC records in the Tableau vetting table: keep the newest one, tell the user.

Tableau sometimes returns the same child more than once (e.g. two assessments, 8/31/2025 and
9/1/2026). In the crosstab the later rows often have a BLANK 'Uac Alien No' (it is only printed on
the first row of a group), so blank keys are filled down from the row above before comparing.

The newest record = latest `uac_assessment_date_completed`; ties / unreadable dates -> the row
that appears later in the file. The original download is left untouched; a cleaned copy is written
next to it and used for the rest of the run.
"""
from __future__ import annotations

import datetime as dt
import re
import subprocess
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl

KEY_HEADERS = ("uac alien no", "uac_alien_no", "uac a num", "uac a #")
DATE_HEADERS = ("uac_assessment_date_completed", "uac assessment date completed")
_DATE_FORMATS = ("%m/%d/%Y %I:%M:%S %p", "%m/%d/%Y %H:%M:%S", "%m/%d/%Y %H:%M", "%m/%d/%Y",
                 "%Y-%m-%d %H:%M:%S", "%Y-%m-%d")


def _norm(v) -> str:
    return re.sub(r"\s+", " ", str(v)).strip().lower() if v is not None else ""


def _key(v) -> str:
    if v is None or str(v).strip() == "":
        return ""
    s = str(int(v)) if isinstance(v, float) and v.is_integer() else str(v)
    m = re.search(r"\d{9}", s)
    return m.group(0) if m else s.strip()


def _when(v) -> dt.datetime | None:
    if isinstance(v, dt.datetime):
        return v
    if isinstance(v, dt.date):
        return dt.datetime(v.year, v.month, v.day)
    s = str(v).strip() if v is not None else ""
    for f in _DATE_FORMATS:
        try:
            return dt.datetime.strptime(s, f)
        except ValueError:
            pass
    return None


@dataclass
class Dropped:
    a_number: str
    name: str
    row: int                 # row number in the downloaded table
    when: str                # that record's date as text
    kept_row: int
    kept_when: str


@dataclass
class DedupeResult:
    path: Path                                   # file to use from now on
    dropped: list[Dropped] = field(default_factory=list)

    @property
    def changed(self) -> bool:
        return bool(self.dropped)


def dedupe_vetting_table(table: Path, out_path: Path, log=print) -> DedupeResult:
    wb = openpyxl.load_workbook(table)
    ws = wb.worksheets[0]
    # Tableau merges the A# cell across a UAC's rows; unmerge (top-left keeps the value, the rest
    # are blank) so rows can be filled down / deleted cleanly. Mjolnir only reads values.
    # The merged value is copied into every cell of its range first, so whichever row of a
    # duplicate group is kept still carries the name / DOB / A# etc.
    ranges = list(ws.merged_cells.ranges)
    for m in ranges:
        top = ws.cell(m.min_row, m.min_col)
        val, style = top.value, top._style
        ws.unmerge_cells(str(m))
        for r in range(m.min_row, m.max_row + 1):
            for c in range(m.min_col, m.max_col + 1):
                cell = ws.cell(r, c)
                cell.value = val
                cell._style = style
    if ranges:
        log(f"Duplicate check: unmerged {len(ranges)} merged range(s) in the vetting table")
    headers = {_norm(c.value): c.column for c in ws[1] if c.value is not None}
    kcol = next((headers[h] for h in KEY_HEADERS if h in headers), None)
    dcol = next((headers[h] for h in DATE_HEADERS if h in headers), None)
    if kcol is None:
        log("WARNING: duplicate check skipped - no 'Uac Alien No' column in the vetting table")
        wb.close()
        return DedupeResult(Path(table))
    if dcol is None:
        log("WARNING: no 'uac_assessment_date_completed' column; for duplicates the LAST row in the table is kept")
    name_cols = [headers[h] for h in ("uac_first_name", "uac_last_name") if h in headers]

    # group rows by A-number (blank key = continuation of the row above)
    groups: dict[str, list[int]] = {}
    filled: dict[int, str] = {}
    current = ""
    for r in range(2, ws.max_row + 1):
        if not any(ws.cell(r, c).value not in (None, "") for c in range(1, ws.max_column + 1)):
            continue
        k = _key(ws.cell(r, kcol).value) or current
        current = k
        if k:
            filled[r] = k
            groups.setdefault(k, []).append(r)

    def when(r):
        return _when(ws.cell(r, dcol).value) if dcol else None

    dropped: list[Dropped] = []
    delete_rows: list[int] = []
    for k, rows in groups.items():
        if len(rows) < 2:
            continue
        # newest date wins; unreadable date counts as oldest; later row wins ties
        keep = max(rows, key=lambda r: (when(r) or dt.datetime.min, r))
        nm = " ".join(str(ws.cell(keep, c).value) for c in name_cols if ws.cell(keep, c).value)
        for r in rows:
            if r != keep:
                delete_rows.append(r)
                dropped.append(Dropped(k, nm, r, str(ws.cell(r, dcol).value) if dcol else "?",
                                       keep, str(ws.cell(keep, dcol).value) if dcol else "?"))
        if not _key(ws.cell(keep, kcol).value):      # kept row was a continuation row: write the A# in
            ws.cell(keep, kcol).value = k

    if not dropped:
        wb.close()
        return DedupeResult(Path(table))
    for r in sorted(delete_rows, reverse=True):
        ws.delete_rows(r)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    wb.close()
    return DedupeResult(out_path, sorted(dropped, key=lambda d: d.row))


def summary_lines(res: DedupeResult) -> list[str]:
    lines = [f"DUPLICATES: {len(res.dropped)} older duplicate record(s) removed from the vetting table "
             "(newest assessment kept):"]
    for d in res.dropped:
        who = f" ({d.name})" if d.name else ""
        lines.append(f"  A# {d.a_number}{who}: dropped table row {d.row} [{d.when}], "
                     f"kept row {d.kept_row} [{d.kept_when}]")
    return lines


def notify(res: DedupeResult, report_dir: Path, popup: bool = True, log=print) -> None:
    """Loud console message, a text report in the run's debug folder, and (Windows) a pop-up that
    does not block the run."""
    lines = summary_lines(res)
    log("")
    log("!" * 70)
    for ln in lines:
        log(ln)
    log("!" * 70)
    try:
        report_dir.mkdir(parents=True, exist_ok=True)
        (report_dir / "duplicates_removed.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    except OSError:
        pass
    if popup:
        try:
            msg = "\n".join(lines).replace("'", "")
            ps = ("Add-Type -AssemblyName PresentationFramework; "
                  f"[System.Windows.MessageBox]::Show('{msg}', 'NTC Data Ingest - duplicates removed') | Out-Null")
            subprocess.Popen(["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-Command", ps],
                             creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        except Exception:
            pass   # popup is a convenience; the console/file notice is enough

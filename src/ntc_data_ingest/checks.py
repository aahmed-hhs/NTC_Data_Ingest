"""Procedure checks that a person would do by eye (steps 2 and 10 of the Daily Case Intakes procedure).

precheck_rfi()    - before any browser work: the NTC workbook has the columns Mjolnir needs, merged cells
                    (usually "UNABLE TO IDENTIFY" statuses) are reported, and every person row has an ID.
check_ntc_field() - after Mjolnir: every case in the processed file has NTC derog text, and every A-number
                    that was looked up came back.
Problems that would break the run stop it with a clear message; everything else is a WARNING line.
"""
from __future__ import annotations

import io
import re
from pathlib import Path

import msoffcrypto
import openpyxl

# Mjolnir reads these headers (lower-cased). "status" tolerates the typos NTC sometimes sends.
REQUIRED = {"uac a num": "UAC A Num", "id": "ID", "status": "STATUS", "derog": "DEROG", "notes": "NOTES",
            "first_name": "FIRST_NAME", "last_name": "LAST_NAME"}
_STATUS_TYPOS = {"staus", "stauts", "statu", "satus", "statsu"}
NTC_COLUMN = "DEROGATORY DATA PROVIDED BY THE NTC"


def _load(path: Path, password: str | None):
    with open(path, "rb") as fh:
        office = msoffcrypto.OfficeFile(fh)
        if office.is_encrypted():
            if not password:
                raise SystemExit(f"{path.name} is encrypted but no password is configured")
            office.load_key(password=password)
            buf = io.BytesIO()
            office.decrypt(buf)
            buf.seek(0)
            return openpyxl.load_workbook(buf, data_only=True)
    return openpyxl.load_workbook(path, data_only=True)


def _norm(v) -> str:
    return re.sub(r"\s+", " ", str(v)).strip().lower() if v is not None else ""


def precheck_rfi(path: Path, password: str | None, sheet: str | None = None, log=print) -> None:
    wb = _load(Path(path), password)
    try:
        from .inbox import pick_sheet
        ws = pick_sheet(wb, sheet, "UAC A Num", log=log)
        headers = {_norm(c.value): c.column for c in ws[1] if c.value is not None}
        problems: list[str] = []

        # 2a: STATUS / DEROG / NOTES (and the other columns Mjolnir uses) exist
        for key, label in REQUIRED.items():
            if key in headers:
                continue
            if key == "status":
                typo = next((h for h in headers if h in _STATUS_TYPOS), None)
                if typo:
                    log(f"WARNING: the NTC file's column is spelled {typo.upper()!r}; it will be read as STATUS "
                        "(worth telling NTC)")
                    continue
            problems.append(f"column {label} is missing")
        if problems:
            raise SystemExit("NTC workbook problem: " + "; ".join(problems) + f". Columns found: "
                             f"{', '.join(c.value for c in ws[1] if c.value)}. Fix the file and run again.")

        # 2b: merged cells (Mjolnir fills them down; just say where they are)
        merged = [str(m) for m in ws.merged_cells.ranges]
        if merged:
            log(f"NOTE: merged cells in the NTC file ({', '.join(merged[:8])}{' ...' if len(merged) > 8 else ''}); "
                "their values are filled into every merged row")

        # 2c: every person row has an ID (sp / acg / hhm ...); a blank ID cannot be classified
        id_col, a_col = headers["id"], headers["uac a num"]
        blank = []
        for r in range(2, ws.max_row + 1):
            a = ws.cell(r, a_col).value
            if a in (None, ""):
                continue
            idv = ws.cell(r, id_col).value
            if idv is None or not str(idv).strip():
                blank.append(r)
        if blank:
            raise SystemExit(
                f"NTC workbook problem: the ID column is blank in row(s) {', '.join(map(str, blank))}. "
                "Mjolnir uses it to tell sponsor (sp), ACG (acg_...) and HHM (hhm_...) rows apart. "
                "Fill it in (e.g. a dummy 00000 for a sponsor with no ID) and run again.")
        log(f"NTC workbook checks passed ({ws.max_row - 1} rows; columns and IDs OK)")
    finally:
        wb.close()


def check_ntc_field(processed: Path, requested: list[str], log=print) -> list[str]:
    """Step 10. Returns the A-numbers whose NTC field is empty (also logged)."""
    wb = openpyxl.load_workbook(processed, read_only=True, data_only=True)
    try:
        ws = wb["Data"] if "Data" in wb.sheetnames else wb.worksheets[0]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()
    if not rows:
        log("WARNING: the processed file is empty; NTC check skipped")
        return []
    header = [str(h).strip() if h is not None else "" for h in rows[0]]
    data = [r for r in rows[1:] if any(v not in (None, "") for v in r)]
    col = next((i for i, c in enumerate(header) if c.upper() == NTC_COLUMN), None)
    a_col = next((i for i, c in enumerate(header) if _norm(c) in ("uac a #", "uac a num", "a num")), None)
    if col is None:
        log(f"WARNING: column {NTC_COLUMN!r} not found in the processed file; NTC check skipped")
        return []
    name_cols = [i for i, c in enumerate(header) if c.upper() in ("SPONSOR FIRST NAME", "SPONSOR LAST NAME")]

    def _a(v) -> str:
        if v in (None, ""):
            return ""
        return str(int(v)) if isinstance(v, float) and v.is_integer() else str(v).strip()

    empties: list[str] = []
    for n, row in enumerate(data, start=2):
        if row[col] is None or not str(row[col]).strip():
            a = _a(row[a_col]) if a_col is not None else ""
            who = " ".join(str(row[i]) for i in name_cols if row[i] not in (None, ""))
            empties.append(a or "(blank A#)")
            log(f"WARNING: no NTC derog text for row {n} - A# {a or '(blank A#)'}" + (f", sponsor {who}" if who else ""))
    if a_col is not None:
        got = {_a(r[a_col]) for r in data}
        for a in requested:
            if a not in got:
                log(f"WARNING: A# {a} was requested but is not in the processed file")
    if not empties:
        log(f"NTC field check passed: all {len(data)} rows have derog text")
    else:
        log(f"NTC field check: {len(empties)} of {len(data)} rows have no derog text (see warnings above)")
    return empties

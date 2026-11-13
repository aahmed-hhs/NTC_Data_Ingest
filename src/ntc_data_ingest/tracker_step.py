"""Step 11: paste rows into the DV Sponsor Vetting Backlog Tracker copy.

Reproduces the manual step: select the data rows of the Mjolnir "processed portal data"
workbook, paste them as a block into the tracker sheet starting at UAC JOURNEY STATEMENT on
the first empty row, then carry the per-row formulas (AGE, TENDER AGE FLAG, AGE OUT FLAG,
UAC Duplicate A# Flag, ...) down from the row above and store DOBs as real dates.
The copy in the inbox is never modified; the result goes to the dated output folder.
"""
from __future__ import annotations

import datetime as dt
import re
from copy import copy
from pathlib import Path

import openpyxl
from openpyxl.cell.rich_text import CellRichText
from openpyxl.formula.translate import Translator
from openpyxl.styles import Border, Color, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.formula import ArrayFormula

_DATE_RX = re.compile(r"^\s*(\d{1,2})/(\d{1,2})/(\d{4})\s*$")
_ISO_RX = re.compile(r"^\s*(\d{4})-(\d{2})-(\d{2})(?:[ T]00:00:00)?\s*$")


def _norm(s) -> str:
    return " ".join(str(s).split()).strip().upper() if s is not None else ""


def _header_map(ws, header_row: int = 1) -> dict[str, int]:
    return {_norm(c.value): c.column for c in ws[header_row] if c.value is not None}


def _rows_with_values(ws) -> dict[int, dict[int, object]]:
    """{row: {col: value}} for every non-empty cell (fast: uses the loaded cell dict)."""
    out: dict[int, dict[int, object]] = {}
    for (r, c), cell in ws._cells.items():
        v = cell.value
        if v not in (None, ""):
            out.setdefault(r, {})[c] = v
    return out


def _plain(v):
    """Plain text of a cell value (a rich-text cell is a CellRichText, not a str)."""
    return str(v) if isinstance(v, CellRichText) else v


def _is_formula(v) -> bool:
    return isinstance(v, ArrayFormula) or (isinstance(v, str) and v.startswith("="))


def _last_data_row(rows: dict[int, dict[int, object]], key_cols: list[int], header_row: int = 1) -> int:
    last = header_row
    for r, cells in rows.items():
        if r <= header_row:
            continue
        if any(c in cells and not _is_formula(cells[c]) for c in key_cols):
            last = max(last, r)
    return last


def _to_date(v):
    if isinstance(v, (dt.datetime, dt.date)):
        return v
    if isinstance(v, str):
        m = _DATE_RX.match(v)
        if m:
            mo, d, y = map(int, m.groups())
            return dt.datetime(y, mo, d)
        m = _ISO_RX.match(v)
        if m:
            y, mo, d = map(int, m.groups())
            return dt.datetime(y, mo, d)
    return v


def _read_source_rows(path: Path, sheet=None) -> tuple[list, list[list]]:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        return [], []
    header = list(rows[0])
    width = len([h for h in header if h is not None])
    data = []
    for r in rows[1:]:
        r = list(r)[:width] + [None] * max(0, width - len(r))
        r = [None if (isinstance(v, str) and v.strip() == "") else v for v in r]
        if any(v is not None for v in r):
            data.append(r)
    return header[:width], data


_NO_FILL = PatternFill(fill_type=None)


def _inherit_style(src_cell, dst_cell) -> None:
    """Copy font / alignment / number format / border from the row above, but never its fill:
    the row above may carry a status colour (yellow 'PROCESS ASAP', green 'withdrawn', ...)."""
    if src_cell.has_style:
        dst_cell._style = copy(src_cell._style)
        dst_cell.fill = copy(_NO_FILL)


def _translate(src_cell, dst_cell):
    """Copy a formula from src_cell to dst_cell with relative references shifted."""
    v = src_cell.value
    if isinstance(v, ArrayFormula):
        text = Translator(v.text, origin=src_cell.coordinate).translate_formula(dst_cell.coordinate)
        dst_cell.value = ArrayFormula(ref=dst_cell.coordinate, text=text)
    else:
        dst_cell.value = Translator(v, origin=src_cell.coordinate).translate_formula(dst_cell.coordinate)


def _next_tracking_number(existing: dict[int, dict[int, object]], col: int, prefix: str) -> tuple[int, int]:
    """(highest number used so far, digit width to keep)."""
    rx = re.compile(re.escape(prefix) + r"\s*(\d+)", re.I)
    best, width = 0, 3
    for cells in existing.values():
        v = _plain(cells.get(col))
        if isinstance(v, str):
            m = rx.search(v)
            if m:
                n = int(m.group(1))
                if n >= best:
                    best, width = n, max(width, len(m.group(1)))
    return best, width


def _assign_tracking_numbers(ws, rows_idx: list[int], hmap, existing, t, log) -> int:
    tn = getattr(t, "tracking_number", None)
    if tn is None or not getattr(tn, "enabled", True):
        return 0
    col = hmap.get(_norm(getattr(tn, "column", "TRACKING NUMBER")))
    if not col:
        log("  (TRACKING NUMBER column not found; skipping)")
        return 0
    prefix = getattr(tn, "prefix", "ORR_DS#")
    group_cols = [hmap[_norm(g)] for g in getattr(tn, "group_by", ["SPONSOR FIRST NAME", "SPONSOR LAST NAME"])
                  if _norm(g) in hmap]
    last_n, width = _next_tracking_number(existing, col, prefix)
    width = max(width, len(str(last_n + 1)))
    assigned: dict[str, str] = {}
    n = last_n
    for r in rows_idx:
        key = "|".join(_norm(ws.cell(r, c).value) for c in group_cols)
        if not key.strip("|") or key not in assigned:
            n += 1
            assigned[key if key.strip("|") else f"__row{r}"] = f"{prefix}{n:0{width}d}"
            value = assigned[key if key.strip("|") else f"__row{r}"]
        else:
            value = assigned[key]
        ws.cell(r, col).value = value
    used = [ws.cell(r, col).value for r in rows_idx]
    groups = len({v for v in used if used.count(v) > 1})
    log(f"Tracking numbers: {prefix}{last_n + 1:0{width}d} .. {prefix}{n:0{width}d} "
        f"({n - last_n} numbers for {len(rows_idx)} rows; sibling groups sharing a number: {groups})")
    return n - last_n


# Theme colour 5 = "Accent 2" (orange in this workbook's theme), lighter 80 / 60 / 40 % - Excel's exact tints
_SIBLING_TINTS = [0.7999816888943144, 0.5999938962981048, 0.3999755851924192]


def _sibling_tint_of(cell) -> float | None:
    f = cell.fill
    if f is None or f.fill_type != "solid" or f.fgColor is None or f.fgColor.type != "theme":
        return None
    if f.fgColor.theme != 5:
        return None
    for t in _SIBLING_TINTS:
        if abs((f.fgColor.tint or 0) - t) < 0.02:
            return t
    return None


def _highlight_sibling_groups(ws, rows_idx: list[int], hmap, last_col: int, t, log) -> int:
    """Rows sharing a tracking number get the Color Legend's SIBLING GROUP fill (theme colour 5 =
    Accent 2, lighter 80%) across A..last_col. A group that directly follows another sibling group
    steps to the next darker shade (lighter 60%, then 40%) so adjacent groups stay distinguishable."""
    sg = getattr(t, "sibling_fill", None)
    if sg is not None and not getattr(sg, "enabled", True):
        return 0
    theme = int(getattr(sg, "theme", 5)) if sg is not None else 5
    col = hmap.get(_norm(getattr(getattr(t, "tracking_number", None), "column", "TRACKING NUMBER")))
    if not col:
        return 0
    # group consecutive new rows by tracking number
    groups: list[list[int]] = []
    for r in rows_idx:
        v = ws.cell(r, col).value
        if groups and ws.cell(groups[-1][-1], col).value == v:
            groups[-1].append(r)
        else:
            groups.append([r])
    groups = [g for g in groups if len(g) > 1]
    for g in groups:
        above = _sibling_tint_of(ws.cell(g[0] - 1, 2))  # col B: never carries a status colour
        if above is None:
            tint = _SIBLING_TINTS[0]
        else:
            tint = _SIBLING_TINTS[(_SIBLING_TINTS.index(above) + 1) % len(_SIBLING_TINTS)]
        fill = PatternFill(fill_type="solid", fgColor=Color(theme=theme, tint=tint),
                           bgColor=Color(indexed=64))
        for r in g:
            for c in range(1, last_col + 1):
                ws.cell(r, c).fill = copy(fill)
        pct = {0: 80, 1: 60, 2: 40}[_SIBLING_TINTS.index(tint)]
        log(f"  sibling group {ws.cell(g[0], col).value}: rows {g[0]}-{g[-1]} filled Accent 2 lighter {pct}%"
            + (" (stepped: row above is already a sibling group)" if above is not None else ""))
    return len(groups)


def _apply_borders(ws, rows_idx: list[int], last_col: int, template_row: int, style: str = "thin") -> None:
    thin = Side(style=style)
    full = Border(left=thin, right=thin, top=thin, bottom=thin)
    for r in rows_idx:
        for c in range(1, last_col + 1):
            cell = ws.cell(r, c)
            tmpl = ws.cell(template_row, c) if template_row > 1 else None
            if tmpl is not None and not cell.has_style:
                _inherit_style(tmpl, cell)   # alignment, font, number format of the row above (no fill)
            src = tmpl.border if tmpl is not None else None
            if src and all(getattr(src, side).style for side in ("left", "right", "top", "bottom")):
                cell.border = copy(src)
            else:
                cell.border = full


def date_from_filename(name: str):
    """'RFI_to_NTC_UAC Sponsor 10.27.2026.xlsx' -> datetime(2026, 10, 27). Accepts . - _ / separators."""
    m = re.search(r"(\d{1,2})[._/-](\d{1,2})[._/-](\d{4})", name)
    if m:
        mo, d, y = map(int, m.groups())
        try:
            return dt.datetime(y, mo, d)
        except ValueError:
            return None
    m = re.search(r"(\d{4})[._/-](\d{2})[._/-](\d{2})", name)
    if m:
        y, mo, d = map(int, m.groups())
        try:
            return dt.datetime(y, mo, d)
        except ValueError:
            return None
    return None


def parse_user_date(text: str):
    """MM/DD/YYYY, M/D/YY, YYYY-MM-DD, 'today' -> datetime (midnight); None if not parseable."""
    text = (text or "").strip().lower()
    if text in ("today", "t"):
        return dt.datetime.combine(dt.date.today(), dt.time())
    for fmt in ("%m/%d/%Y", "%m/%d/%y", "%m-%d-%Y", "%m.%d.%Y", "%Y-%m-%d", "%m/%d"):
        try:
            d = dt.datetime.strptime(text, fmt)
            if fmt == "%m/%d":
                d = d.replace(year=dt.date.today().year)
            return d
        except ValueError:
            continue
    return None


def _find_tracker_copy(cfg, out_dir: Path, log) -> Path:
    """tracker.source if set; otherwise the newest tracker workbook the SharePoint step put
    in <run folder>/downloads/."""
    from .paths import downloads_dir
    t = cfg.tracker
    src = getattr(t, "source", None)
    if src:
        p = Path(src)
        if not p.is_absolute():
            p = Path(cfg._root) / p
        if not p.is_file():
            raise FileNotFoundError(f"Tracker copy not found: {p}")
        return p
    pattern = getattr(t, "source_pattern", "DV Sponsor Vetting Backlog Tracker*.xlsx")
    dl = downloads_dir(cfg, out_dir)
    cands = sorted(dl.glob(pattern), key=lambda x: x.stat().st_mtime)
    if not cands:
        raise FileNotFoundError(f"No tracker copy matching {pattern!r} in {dl} - run the SharePoint step first "
                                "(python -m ntc_data_ingest sharepoint)")
    return cands[-1]


class TrackerResult:
    def __init__(self, path: Path, rows: list[int], tracking_numbers: list[str]):
        self.path, self.rows, self.tracking_numbers = path, rows, tracking_numbers

    def __fspath__(self):
        return str(self.path)

    def __str__(self):
        return str(self.path)


def paste_into_tracker(cfg, source_path: Path, out_dir: Path, log=print,
                       fixed_values: dict | None = None) -> "TrackerResult":
    """fixed_values: {header name: value} written into every new row (e.g. the two dates)."""
    t = cfg.tracker
    tracker_path = _find_tracker_copy(cfg, out_dir, log)

    header, rows = _read_source_rows(source_path, getattr(t, "source_sheet", None))
    if not rows:
        raise ValueError(f"No data rows found in {source_path}")
    log(f"Rows to paste  : {len(rows)} x {len(header)} columns from {source_path.name}")

    log(f"Opening tracker: {tracker_path.name} ...")
    # rich_text=True keeps the formatting INSIDE cells (bold / coloured parts of a note); without it every
    # such cell is silently flattened to plain text on save
    wb = openpyxl.load_workbook(tracker_path, rich_text=True)
    ws = wb[t.sheet]
    hmap = _header_map(ws)
    start_col = hmap.get(_norm(t.start_column))
    if not start_col:
        raise ValueError(f"Column {t.start_column!r} not found in sheet {t.sheet!r}")

    existing = _rows_with_values(ws)
    key_cols = [hmap[_norm(k)] for k in getattr(t, "key_columns", ["TRACKING NUMBER", "UAC A #"])
                if _norm(k) in hmap] or [start_col]
    last = _last_data_row(existing, key_cols)
    first_new = last + 1
    log(f"Sheet          : {t.sheet!r}; last data row {last}; pasting at "
        f"{get_column_letter(start_col)}{first_new}")

    # Column placement: by header name when the source headers exist in the sheet
    # (the Mjolnir output), otherwise positionally from start_column (raw table).
    by_header = all(_norm(h) in hmap for h in header if h is not None)
    if by_header:
        targets = [hmap[_norm(h)] for h in header]
        span = f"{get_column_letter(min(targets))}..{get_column_letter(max(targets))}"
        log(f"Placing columns by header name ({span})")
    else:
        targets = [start_col + j for j in range(len(header))]
        log("Source headers do not match the sheet; pasting positionally")

    date_cols = {_norm(x) for x in getattr(t, "date_columns", ["SPONSOR DOB", "UAC DOB"])}
    copy_style = getattr(t, "copy_style_from_row_above", True)
    fill_formulas = getattr(t, "carry_formulas_down", True)
    max_col = ws.max_column
    n_formulas = 0

    # For every column, find the nearest data row at/above `last` that holds a formula (not just the last
    # row, which may hold a typed value), so AGE / TENDER AGE FLAG / AGE OUT FLAG etc. always stay formulas.
    formula_src: dict[int, int] = {}
    if fill_formulas and last > 1:
        all_cols = {c for r_ in range(max(2, last - 200), last + 1) for c in existing.get(r_, {})}
        for col in all_cols:
            for r_ in range(last, max(1, last - 200), -1):
                if _is_formula(existing.get(r_, {}).get(col)):
                    formula_src[col] = r_
                    break
    always_formula = {hmap[_norm(h)] for h in getattr(t, "always_formula_columns",
                      ["AGE", "TENDER AGE FLAG", "AGE OUT FLAG"]) if _norm(h) in hmap}

    for i, row in enumerate(rows):
        r = first_new + i
        written: set[int] = set()
        for h, value, col in zip(header, row, targets):
            if _norm(h) in date_cols:
                value = _to_date(value)
            c = ws.cell(r, col)
            c.value = value
            written.add(col)
            if copy_style and last > 1:
                _inherit_style(ws.cell(last, col), c)
        if fill_formulas and last > 1:
            for col, src_row in formula_src.items():
                if (col in written and ws.cell(r, col).value not in (None, "")
                        and col not in always_formula):
                    continue  # the paste supplied a value here
                src = ws.cell(src_row, col)
                dst = ws.cell(r, col)
                _translate(src, dst)
                if copy_style:
                    _inherit_style(src, dst)
                n_formulas += 1

    new_rows = list(range(first_new, first_new + len(rows)))
    for hname, value in (fixed_values or {}).items():
        col = hmap.get(_norm(hname))
        if not col:
            log(f"  (column {hname!r} not found; skipping)")
            continue
        if value is None:
            log(f"  {hname}: left blank")
            continue
        for r in new_rows:
            c = ws.cell(r, col)
            c.value = value
            if copy_style and last > 1:
                _inherit_style(ws.cell(last, col), c)
        shown = value.strftime("%m/%d/%Y") if isinstance(value, (dt.date, dt.datetime)) else value
        log(f"  {hname}: {shown}")
    last_header_col = max(hmap.values())
    if getattr(t, "borders", "thin"):
        _apply_borders(ws, new_rows, last_header_col, last, str(getattr(t, "borders", "thin")))
        log(f"Borders applied: A{first_new}:{get_column_letter(last_header_col)}{new_rows[-1]}")
    _assign_tracking_numbers(ws, new_rows, hmap, existing, t, log)
    _highlight_sibling_groups(ws, new_rows, hmap, last_header_col, t, log)

    if fill_formulas:
        for col in sorted(always_formula):
            if col not in formula_src:
                log(f"WARNING: no formula found above row {first_new} in {get_column_letter(col)}; "
                    f"{ws.cell(1, col).value or get_column_letter(col)} left as pasted")
                continue
            bad = [r for r in new_rows if not _is_formula(ws.cell(r, col).value)]
            if bad:
                log(f"WARNING: {get_column_letter(col)} is not a formula in rows {bad[:5]}")
    name = getattr(t, "output_name","{stem} {date}.xlsx").format(
        stem=tracker_path.stem, date=dt.date.today().strftime(cfg.output.date_format))
    target = out_dir / name
    wb.calculation.fullCalcOnLoad = True   # no cached results are stored; make Excel calculate on open
    try:
        wb.save(target)
    except PermissionError:
        # the file is open in Excel (or otherwise locked): save next to it with a number
        n = 2
        while True:
            alt = out_dir / f"{target.stem}_{n}{target.suffix}"
            if not alt.exists():
                break
            n += 1
        log(f"  {target.name} is locked (open in Excel?); saving as {alt.name}")
        target = alt
        wb.save(target)
    log(f"Pasted {len(rows)} rows at row {first_new}-{first_new + len(rows) - 1}; "
        f"carried {n_formulas} formulas down")
    tn_col = hmap.get(_norm(getattr(getattr(t, "tracking_number", None), "column", "TRACKING NUMBER")))
    numbers = []
    if tn_col:
        for r in new_rows:
            v = ws.cell(r, tn_col).value
            if v and v not in numbers:
                numbers.append(str(v))
    new_only = None
    if getattr(t, "new_rows_file", True):
        try:
            new_only = _write_new_rows_only(ws, new_rows, last_header_col, target, log)
        except Exception as exc:  # never lose the main output because of this extra file
            log(f"  (could not write the new-rows-only file: {exc})")
    return TrackerResult(target, new_rows, numbers)


def _write_new_rows_only(ws, new_rows: list[int], last_col: int, full_path: Path, log) -> Path:
    """Second workbook with just the header row and the rows this run added (formulas re-pointed)."""
    nb = openpyxl.Workbook()
    # Fills/fonts may use theme colours (theme index + tint); a fresh workbook has Office's default theme,
    # which renders them differently, so reuse the tracker's own theme.
    theme = getattr(ws.parent, "loaded_theme", None)
    if theme:
        nb.loaded_theme = theme
    ns = nb.active
    ns.title = ws.title
    for col in range(1, last_col + 1):
        letter = get_column_letter(col)
        if letter in ws.column_dimensions and ws.column_dimensions[letter].width:
            ns.column_dimensions[letter].width = ws.column_dimensions[letter].width
    for dst_r, src_r in enumerate([1] + list(new_rows), start=1):
        for col in range(1, last_col + 1):
            s = ws.cell(src_r, col)
            d = ns.cell(dst_r, col)
            if _is_formula(s.value):
                _translate(s, d)
            else:
                d.value = _plain(s.value)
            if s.has_style:
                d.font, d.fill, d.border = copy(s.font), copy(s.fill), copy(s.border)
                d.number_format, d.alignment = s.number_format, copy(s.alignment)
    ns.freeze_panes = "A2"
    nb.calculation.fullCalcOnLoad = True
    path = full_path.with_name(f"{full_path.stem} - new rows only{full_path.suffix}")
    try:
        nb.save(path)
    except PermissionError:
        n = 2
        while (alt := path.with_name(f"{path.stem}_{n}{path.suffix}")).exists():
            n += 1
        path = alt
        nb.save(path)
    log(f"New rows only  : {path.name} ({len(new_rows)} rows)")
    return path

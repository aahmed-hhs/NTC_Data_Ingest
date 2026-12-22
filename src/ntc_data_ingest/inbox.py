"""Step 1: find the newest RFI workbook, decrypt it, and return the deduped A-number list."""
from __future__ import annotations

import io
import re
from pathlib import Path
from typing import Iterable

import msoffcrypto
import openpyxl


def newest_file(inbox: str | Path, pattern: str) -> Path:
    folder = Path(inbox)
    if not folder.is_dir():
        raise FileNotFoundError(f"Inbox folder does not exist: {folder}")
    files = [p for p in folder.glob(pattern) if p.is_file() and not p.name.startswith("~$")]
    if not files:
        raise FileNotFoundError(
            f"Please put NTC results in inbox folder: {folder}\n"
            f"  (looking for a file matching {pattern!r}; after a successful run the file is moved into\n"
            "   that run's input\\ folder, so an empty inbox usually means it was already processed)")
    # newest by the later of modified / created time: a file copied in from elsewhere keeps its
    # old "modified" date on Windows, but gets a fresh creation time
    return max(files, key=lambda p: max(p.stat().st_mtime, p.stat().st_ctime))


def open_workbook(path: str | Path, password: str | None):
    """Open an .xlsx that may be protected with an Excel 'open' password."""
    with open(path, "rb") as fh:
        office = msoffcrypto.OfficeFile(fh)
        if office.is_encrypted():
            if not password:
                raise ValueError(f"{Path(path).name} is encrypted but no password is configured")
            office.load_key(password=password)
            buf = io.BytesIO()
            office.decrypt(buf)
            buf.seek(0)
            return openpyxl.load_workbook(buf, read_only=True, data_only=True)
    return openpyxl.load_workbook(path, read_only=True, data_only=True)


def _find_column(ws, header: str | None) -> int:
    """1-based column index whose header matches (case/space-insensitive)."""
    if not header:
        return 1
    want = re.sub(r"\s+", " ", header).strip().lower()
    for row in ws.iter_rows(min_row=1, max_row=5, values_only=True):
        for idx, cell in enumerate(row, start=1):
            if cell is None:
                continue
            got = re.sub(r"\s+", " ", str(cell)).strip().lower()
            if got == want:
                return idx
    raise ValueError(f"Column header {header!r} not found in sheet {ws.title!r}")


def extract_anumbers(values: Iterable, pattern: str = r"\d{9}") -> list[str]:
    """Split every cell (cells can contain several numbers separated by newlines/commas),
    keep each A-number once, preserving first-seen order."""
    rx = re.compile(pattern)
    seen: dict[str, None] = {}
    for v in values:
        if v is None:
            continue
        if isinstance(v, float) and v.is_integer():
            v = int(v)
        for m in rx.findall(str(v)):
            seen.setdefault(m, None)
    return list(seen.keys())


def pick_sheet(wb, sheet: str | None, column: str | None = None, log=print):
    """The configured sheet if it exists (case/space-insensitive); otherwise the sheet that has the
    A-number column, else the first sheet. NTC does not always name the sheet the same way."""
    names = wb.sheetnames
    if sheet:
        want = re.sub(r"\s+", " ", sheet).strip().lower()
        for n in names:
            if re.sub(r"\s+", " ", n).strip().lower() == want:
                return wb[n]
    if column:
        for n in names:
            try:
                _find_column(wb[n], column)
                if sheet:
                    log(f"NOTE: sheet {sheet!r} not found; using {n!r} (it has the {column!r} column)")
                return wb[n]
            except Exception:
                continue
    if sheet:
        log(f"NOTE: sheet {sheet!r} not found; using the first sheet {names[0]!r}")
    return wb.worksheets[0]


def read_anumbers(path: str | Path, password: str | None, sheet: str | None,
                  column: str | None, pattern: str) -> tuple[list[str], int]:
    """Return (deduped A-numbers, number of data rows read)."""
    wb = open_workbook(path, password)
    try:
        ws = pick_sheet(wb, sheet, column)
        col = _find_column(ws, column)
        raw = [row[0] for row in ws.iter_rows(min_row=2, min_col=col, max_col=col, values_only=True)]
    finally:
        wb.close()
    raw = [v for v in raw if v not in (None, "")]
    return extract_anumbers(raw, pattern), len(raw)


def archive_input(src: Path, run_dir: Path, mode: str = "move", log=print) -> Path | None:
    """After a successful run: move (default) or copy the RFI workbook into <run>/input/.
    mode 'leave' keeps it in the inbox (useful while testing)."""
    import shutil
    mode = (mode or "move").lower()
    if mode == "leave":
        return None
    dest_dir = run_dir / "input"
    dest_dir.mkdir(parents=True, exist_ok=True)
    dest = dest_dir / src.name
    if mode == "copy":
        shutil.copy2(src, dest)
        log(f"Input copied to : {dest}")
    else:
        try:
            shutil.move(str(src), str(dest))
            log(f"Input moved to : {dest} (inbox is now clear)")
        except PermissionError:
            shutil.copy2(src, dest)
            log(f"Input copied to : {dest} (could not move - is it open in Excel? it is still in the inbox)")
    return dest

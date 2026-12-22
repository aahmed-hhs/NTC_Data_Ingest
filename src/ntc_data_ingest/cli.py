"""Command line: python -m ntc_data_ingest {init|check|edge|run}"""
from __future__ import annotations

import argparse
import datetime as dt
import sys
from pathlib import Path

from . import __version__
from .config import load_config
from .inbox import newest_file, read_anumbers


def log(msg: str) -> None:
    print(msg, flush=True)


def _run_folder(cfg, args, new: bool = False) -> Path:
    """New run folder for `run`; for single-step commands the latest run of today (or --run)."""
    from .paths import resolve_run_dir
    out = resolve_run_dir(cfg, getattr(args, "run", None), create_new=new)
    log(f"Run folder     : {out}")
    return out


def _write_list(cfg, out: Path, anums) -> Path:
    from .paths import debug_dir
    p = debug_dir(cfg, out) / cfg.output.list_name
    p.write_text("\n".join(anums) + "\n", encoding="utf-8")
    return p


def _step1(cfg, explicit_file: str | None):
    src = Path(explicit_file) if explicit_file else newest_file(cfg.input.inbox, cfg.input.pattern)
    log(f"Input workbook : {src}")
    anums, rows = read_anumbers(src, cfg.input.password, cfg.input.sheet,
                                cfg.input.column, cfg.input.anumber_regex)
    log(f"Rows read      : {rows}")
    log(f"Unique A-nums  : {len(anums)}")
    if not anums:
        raise SystemExit("No A-numbers found - check input.sheet / input.column in config.yaml")
    return src, anums


# ----------------------------------------------------------------------------- commands
def cmd_init(cfg, args) -> int:
    for p in (cfg.input.inbox, cfg.output.root, cfg.edge.user_data_dir):
        Path(p).mkdir(parents=True, exist_ok=True)
        log(f"ok  {p}")
    return 0


def cmd_check(cfg, args) -> int:
    """Step 1 only: decrypt + dedupe, print the list, no browser."""
    src, anums = _step1(cfg, args.file)
    log("")
    for a in anums:
        log(a)
    if args.write:
        out = _run_folder(cfg, args)
        log(f"\nList written to {_write_list(cfg, out, anums)}")
    return 0


def cmd_edge(cfg, args) -> int:
    """Just make sure debug Edge is up and open the Tableau URL (useful for first sign-in)."""
    from .edge import ensure_edge
    ensure_edge(cfg, url=cfg.tableau.url, log=log)
    return 0


def cmd_dump(cfg, args) -> int:
    """Open a URL in debug Edge and write a listing of its visible buttons/inputs
    (page_dump.png/.txt in today's folder) - used to learn selectors for a new web page."""
    from .edge import ensure_edge
    from .tableau import dump_page
    out = _run_folder(cfg, args)
    cdp_url = ensure_edge(cfg, url=args.url, log=log)
    dump_page(cfg, args.url, out, args.tag, cdp_url, wait=args.wait, log=log)
    log(f"Dump written to {out / (args.tag + '.txt')}")
    return 0


def _step_mjolnir(cfg, src: Path, table_path: Path, out: Path):
    from .mjolnir_step import process_with_mjolnir
    m = cfg.mjolnir
    derog = None
    password = None
    if getattr(m, "derog_path", None):
        derog, password = Path(m.derog_path), cfg.input.password
    elif getattr(m, "derog_from_input", True):
        derog, password = src, cfg.input.password
    log(f"Derog workbook : {derog if derog else '(none)'}")
    return process_with_mjolnir(cfg, table_path, derog, password, out, log=log)


def cmd_run(cfg, args) -> int:
    from .edge import ensure_edge
    from .tableau import fetch_vetting_table

    src, anums = _step1(cfg, args.file)
    from .checks import precheck_rfi
    precheck_rfi(src, cfg.input.password, cfg.input.sheet, log=log)
    out = _run_folder(cfg, args, new=True)
    _write_list(cfg, out, anums)

    tracker_on = getattr(cfg, "tracker", None) and getattr(cfg.tracker, "enabled", True) and not args.skip_tracker
    fixed = _tracker_dates(cfg, src, args.iab_date) if tracker_on else None

    if args.table:
        table_path = Path(args.table)
        log(f"Skipping Tableau; using table {table_path}")
    else:
        cdp_url = ensure_edge(cfg, url=cfg.tableau.url, log=log)
        table_path = fetch_vetting_table(cfg, anums, out, cdp_url, log=log)
        log(f"Saved table    : {table_path}")

    dupes = None
    dcfg = getattr(cfg, "dedupe", None)
    if dcfg is None or getattr(dcfg, "enabled", True):
        from .dedupe import dedupe_vetting_table, notify
        from .paths import debug_dir
        table_path = Path(table_path)
        res = dedupe_vetting_table(table_path, table_path.with_name(table_path.stem + "_deduped.xlsx"), log=log)
        if res.changed:
            dupes = res
            table_path = res.path
            notify(res, debug_dir(cfg, out), popup=getattr(dcfg, "popup", True), log=log)
            log(f"Cleaned table  : {table_path}  (original kept: {table_path.name.replace('_deduped', '')})")
        else:
            log("Duplicate check: no duplicate UACs in the vetting table")

    result = None
    if getattr(cfg, "mjolnir", None) and getattr(cfg.mjolnir, "enabled", True) and not args.skip_mjolnir:
        log("")
        result = _step_mjolnir(cfg, src, table_path, out)
        log("")
        log(f"Processed file : {result}")
        from .checks import check_ntc_field
        check_ntc_field(Path(result), anums, log=log)

    if getattr(cfg, "sharepoint", None) and getattr(cfg.sharepoint, "enabled", True) and not args.skip_sharepoint:
        log("")
        _step_sharepoint(cfg, out)

    if tracker_on:
        log("")
        src_rows = table_path if getattr(cfg.tracker, "rows_from", "processed") == "vetting_table" else result
        if src_rows is None:
            log("Tracker step skipped: no processed file (Mjolnir step was skipped)")
        else:
            tracker_res = _step_tracker(cfg, Path(src_rows), out, fixed)
            if getattr(cfg, "reports", None) and getattr(cfg.reports, "enabled", True) and not args.skip_reports:
                log("")
                _step_reports(cfg, tracker_res, out)

    if dupes is not None:      # repeat at the very end so it is not buried in the log
        from .dedupe import summary_lines
        log("")
        for ln in summary_lines(dupes):
            log(ln)

    # all steps done: take the RFI workbook out of the inbox and keep it with the run
    if not args.file:   # only when it came from the inbox
        from .inbox import archive_input
        log("")
        archive_input(src, out, getattr(cfg.input, "after_run", "move"), log=log)
    return 0


def _tracker_dates(cfg, rfi_path: Path | None, iab_arg: str | None) -> dict:
    """DATE DEROG RECEIVED FROM NTC from the RFI file name; DATE IAB RECEIVED THE CASE from
    --iab-date or an interactive prompt (asked before the long browser steps)."""
    import sys
    from .tracker_step import date_from_filename, parse_user_date
    t = cfg.tracker
    derog_col = getattr(t, "derog_date_column", "DATE DEROG RECEIVED FROM NTC")
    iab_col = getattr(t, "iab_date_column", "DATE IAB RECEIVED THE CASE")
    derog = date_from_filename(rfi_path.name) if rfi_path else None
    if rfi_path and derog is None:
        log(f"WARNING: no date found in file name {rfi_path.name!r}; {derog_col} will be blank")
    iab = parse_user_date(iab_arg) if iab_arg else None
    if iab_arg and iab is None:
        log(f"WARNING: could not read --iab-date {iab_arg!r}")
    if iab is None and getattr(t, "ask_iab_date", True) and sys.stdin and sys.stdin.isatty():
        while True:
            ans = input(f"{iab_col} (MM/DD/YYYY, 'today', or Enter to leave blank): ").strip()
            if not ans:
                break
            iab = parse_user_date(ans)
            if iab:
                break
            print("  not a date I understand - try again (e.g. 10/23/2026)")
    return {derog_col: derog, iab_col: iab}


def _step_tracker(cfg, rows_path: Path, out: Path, fixed: dict | None = None):
    from .tracker_step import paste_into_tracker
    res = paste_into_tracker(cfg, rows_path, out, log=log, fixed_values=fixed)
    log(f"Updated tracker: {res.path}")
    return res


def _step_reports(cfg, tracker_res, out: Path):
    from .reports_step import generate_reports
    return generate_reports(cfg, Path(tracker_res.path), tracker_res.rows, tracker_res.tracking_numbers,
                            out, log=log)


def cmd_reports(cfg, args) -> int:
    """Step 12 only: DS + SVP reports for given tracking numbers from an updated tracker."""
    from .tracker_step import TrackerResult
    out = _run_folder(cfg, args)
    tracker = Path(args.tracker) if args.tracker else None
    if tracker is None:
        cands = sorted(out.glob("DV Sponsor Vetting Backlog Tracker *.xlsx"), key=lambda p: p.stat().st_mtime)
        if not cands:
            raise SystemExit(f"No updated tracker in {out}; pass --tracker <file> (or --run <folder>)")
        tracker = cands[-1]
    rows = _rows_for_tracking_numbers(cfg, tracker, args.numbers)
    res = TrackerResult(tracker, rows, list(args.numbers))
    _step_reports(cfg, res, out)
    return 0


def _rows_for_tracking_numbers(cfg, tracker: Path, numbers) -> list[int]:
    import openpyxl
    wb = openpyxl.load_workbook(tracker, read_only=True)
    ws = wb[getattr(cfg.reports, "sheet", "Pending ORR Appointments")]
    hdr = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
    col = [i for i, h in enumerate(hdr) if h and " ".join(str(h).split()).upper() == "TRACKING NUMBER"][0]
    want = set(numbers)
    rows = [i for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2)
            if r[col] is not None and str(r[col]).strip() in want]
    wb.close()
    return rows


def cmd_tracker(cfg, args) -> int:
    """Step 11 only: paste rows from a workbook into the tracker copy."""
    out = _run_folder(cfg, args)
    rows = Path(args.rows) if args.rows else None
    if rows is None:
        # newest vetting_table*.xlsx in today's output folder
        pat = "processed_portal_data_*.xlsx" if getattr(cfg.tracker, "rows_from", "processed") == "processed" else "vetting_table*.xlsx"
        cands = sorted(out.glob(pat), key=lambda p: p.stat().st_mtime)
        if not cands:
            raise SystemExit(f"No {pat} in {out}; pass --rows <file>")
        rows = cands[-1]
    try:
        rfi = Path(args.file) if args.file else newest_file(cfg.input.inbox, cfg.input.pattern)
    except FileNotFoundError:
        rfi = None
    fixed = _tracker_dates(cfg, rfi, args.iab_date)
    res = _step_tracker(cfg, rows, out, fixed)
    if args.reports:
        _step_reports(cfg, res, out)
    return 0


def _sharepoint_dest(cfg, out: Path) -> Path:
    """Where the tracker copy goes: <run folder>/downloads/ unless sharepoint.save_dir is set."""
    from .paths import downloads_dir
    save_dir = getattr(cfg.sharepoint, "save_dir", None)
    if not save_dir:
        return downloads_dir(cfg, out)
    p = Path(save_dir)
    if not p.is_absolute():
        p = Path(cfg._root) / p
    p.mkdir(parents=True, exist_ok=True)
    return p


def _step_sharepoint(cfg, out: Path) -> Path:
    from .edge import ensure_edge
    from .sharepoint_step import download_sharepoint_copy
    dest = _sharepoint_dest(cfg, out)
    cdp_url = ensure_edge(cfg, log=log)
    path = download_sharepoint_copy(cfg, dest, cdp_url, log=log)
    log(f"Tracker copy   : {path}")
    return path


def cmd_sharepoint(cfg, args) -> int:
    """Step 10 only: download the SharePoint tracker copy into the run folder."""
    out = _run_folder(cfg, args)
    _step_sharepoint(cfg, out)
    return 0


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(prog="ntc-data-ingest",
                                 description="RFI workbook -> deduped A-numbers -> Tableau -> CSV")
    ap.add_argument("--config", help="path to config.yaml (default: project folder)")
    ap.add_argument("--version", action="version", version=__version__)
    sub = ap.add_subparsers(dest="cmd", required=True)

    sub.add_parser("init", help="create the inbox/output folders from config")
    p = sub.add_parser("check", help="decrypt + dedupe only; print the A-numbers")
    p.add_argument("--file", help="use this workbook instead of the newest in the inbox")
    p.add_argument("--write", action="store_true", help="also write a_numbers.txt to today's folder")
    sub.add_parser("edge", help="launch/attach debug Edge and open the Tableau page")
    p = sub.add_parser("dump", help="open a URL in debug Edge and list its buttons/inputs (for new pages)")
    p.add_argument("--url", required=True)
    p.add_argument("--tag", default="page_dump", help="file name stem for the .png/.txt")
    p.add_argument("--wait", type=float, default=8, help="seconds to let the page load (sign in if asked)")
    p = sub.add_parser("run", help="full workflow")
    p.add_argument("--file", help="use this workbook instead of the newest in the inbox")
    p.add_argument("--table", help="skip Tableau and use this vetting table .xlsx (test the Mjolnir step)")
    p.add_argument("--skip-mjolnir", action="store_true", help="skip the Mjolnir processing step")
    p.add_argument("--skip-sharepoint", action="store_true", help="skip the SharePoint tracker download")
    p.add_argument("--skip-tracker", action="store_true", help="skip pasting rows into the tracker copy")
    p.add_argument("--iab-date", help="DATE IAB RECEIVED THE CASE, e.g. 10/23/2026 (otherwise asked at start)")
    p.add_argument("--skip-reports", action="store_true", help="skip the DS/SVP report generation")
    p = sub.add_parser("tracker", help="step 11 only: paste rows into the tracker copy")
    p.add_argument("--rows", help="workbook whose rows to paste (default: newest processed file in the run folder)")
    p.add_argument("--file", help="RFI workbook (for the derog date); default: newest in the inbox")
    p.add_argument("--iab-date", help="DATE IAB RECEIVED THE CASE, e.g. 10/23/2026 (otherwise asked)")
    p.add_argument("--reports", action="store_true", help="also run step 12 (DS + SVP reports)")
    p = sub.add_parser("reports", help="step 12 only: DS + SVP reports for given tracking numbers")
    p.add_argument("numbers", nargs="+", help="tracking numbers, e.g. ORR_DS#2009 ORR_DS#2010")
    p.add_argument("--tracker", help="updated tracker workbook (default: newest in the run folder)")
    p = sub.add_parser("sharepoint", help="step 10 only: download the SharePoint tracker copy")
    for name in ("check", "dump", "tracker", "reports", "sharepoint"):
        sub.choices[name].add_argument("--run", help="run folder to work in (default: latest run of today)")

    args = ap.parse_args(argv)
    cfg = load_config(args.config)
    log(f"ntc-data-ingest {__version__}  (config: {cfg._path})")
    try:
        return {"init": cmd_init, "check": cmd_check, "edge": cmd_edge, "dump": cmd_dump, "sharepoint": cmd_sharepoint, "tracker": cmd_tracker, "reports": cmd_reports, "run": cmd_run}[args.cmd](cfg, args)
    except KeyboardInterrupt:
        log("Cancelled.")
        return 130
    except Exception as exc:  # keep the console window readable
        log(f"\nERROR: {exc}")
        if args.cmd == "run":
            import traceback
            traceback.print_exc()
        return 1


if __name__ == "__main__":
    sys.exit(main())

"""Runs Mjolnir's Portal Extractor processing without the Streamlit UI.

Executed with Mjolnir's own venv Python, with the Mjolnir repo as the working directory
(its code loads config/*.json and config/*.yaml relative to the CWD):

    python _mjolnir_runner.py --table vetting_table.xlsx --derog rfi.xlsx --password X
                              --mode release_requests --out processed.xlsx

Mirrors pages/1 Portal_Extractor.py: process_portal_data() -> CSV -> DataFrame -> Excel
(sheet "Data", every column width 30), so the output matches the app's download exactly.
"""
import argparse
import os
import sys
import tempfile
import warnings


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--table", required=True, help="vetting table .xlsx (from Tableau)")
    ap.add_argument("--derog", default=None, help="NTC derog workbook (.xlsx), optional")
    ap.add_argument("--password", default=None, help="password of the derog workbook")
    ap.add_argument("--mode", required=True,
                    choices=["release_requests", "pending_orr_appointments", "rfi_to_ntc"])
    ap.add_argument("--out", required=True, help="output .xlsx path")
    args = ap.parse_args()

    warnings.filterwarnings("ignore")
    os.environ.setdefault("STREAMLIT_LOGGER_LEVEL", "error")
    sys.path.insert(0, os.getcwd())  # so `import src.portal_extractor...` resolves

    import pandas as pd
    import src.portal_extractor.main as pe
    from src.portal_extractor.main import process_portal_data

    # NTC sometimes sends the derog sheet with a misspelled header (e.g. "STAUS"); Mjolnir needs "status".
    _typos = {"staus", "stauts", "statu", "satus", "statsu"}
    _orig_read = pe.read_excel_merged

    def _read_fixed(*a, **kw):
        df = _orig_read(*a, **kw)
        try:
            for col in list(df.columns):
                if str(col).strip().lower() in _typos and not any(
                        str(c).strip().lower() == "status" for c in df.columns):
                    print(f"NOTE: derog column {col!r} read as 'STATUS'", flush=True)
                    df = df.rename(columns={col: "STATUS"})
        except Exception:
            pass
        return df

    pe.read_excel_merged = _read_fixed

    fd, tmp_csv = tempfile.mkstemp(suffix=".csv")
    os.close(fd)
    try:
        process_portal_data(
            portal_data_path=args.table,
            output_path=tmp_csv,
            ntc_derog_path=args.derog,
            password=args.password if args.derog else None,
            case_type=args.mode,
        )
        processed_df = pd.read_csv(tmp_csv)
    finally:
        try:
            os.unlink(tmp_csv)
        except OSError:
            pass

    with pd.ExcelWriter(args.out, engine="openpyxl") as writer:
        processed_df.to_excel(writer, index=False, sheet_name="Data")
        ws = writer.sheets["Data"]
        for column in ws.columns:
            ws.column_dimensions[column[0].column_letter].width = 30

    print(f"ROWS={len(processed_df)} COLS={len(processed_df.columns)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

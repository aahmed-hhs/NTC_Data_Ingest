"""Runs Mjolnir's Report Generator without the Streamlit UI.

Executed with Mjolnir's venv Python, cwd = Mjolnir repo (its code reads ./config/*):

    python _mjolnir_reports.py --template T.docx --xlsx tracker.xlsx --sheet "Pending ORR Appointments"
        --id-col "TRACKING NUMBER" --suffix "_Pending ORR Appointment" --use-ssn
        [--filter-col "TRACKING NUMBER" --rows "ORR_DS#2009" "ORR_DS#2010" ...] --out-dir DIR

Mirrors pages/2 Report_Generator.py: define_template + define_source, render one document per
row, file name <id>[_A|_B..]<suffix>.docx (letters for repeated ids), written to --out-dir.
"""
import argparse
import json
import os
import sys
import warnings


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", required=True)
    ap.add_argument("--xlsx", required=True)
    ap.add_argument("--sheet", required=True)
    ap.add_argument("--id-col", required=True)
    ap.add_argument("--suffix", default="_Output File")
    ap.add_argument("--use-ssn", action="store_true")
    ap.add_argument("--filter-col", default=None)
    ap.add_argument("--rows", nargs="*", default=None)
    ap.add_argument("--out-dir", required=True)
    args = ap.parse_args()

    warnings.filterwarnings("ignore")
    os.environ.setdefault("STREAMLIT_LOGGER_LEVEL", "error")
    sys.path.insert(0, os.getcwd())

    from src.report_generator.main import define_template, define_source

    # NTC column exactly as the page decides it: only if present in the sheet
    import pandas as pd
    with open("./config/ntc_mapping.json", "r") as f:
        ntc_col = json.load(f)["column"]
    cols = pd.read_excel(args.xlsx, sheet_name=args.sheet, nrows=0).columns
    if ntc_col not in cols:
        ntc_col = None

    template = define_template(args.template)
    data = define_source(args.template, args.xlsx,
                         sheet=args.sheet, ntc_col=ntc_col, use_ssn=args.use_ssn,
                         filter_col=args.filter_col, row_list=args.rows if args.filter_col else None)

    normalized_id_col = args.id_col.lower().replace(" ", "")
    if normalized_id_col not in data.columns:
        raise SystemExit(f"ID column {args.id_col!r} does not match a variable in the template "
                         f"(available: {list(data.columns)[:12]}...)")

    os.makedirs(args.out_dir, exist_ok=True)
    counts = {}
    written = []
    for index, row in data.iterrows():
        row_name = str(row[normalized_id_col]).replace("\n", "").replace("\r", "").replace("|", "").replace("/", "_")
        row_dict = data.iloc[index].to_dict()
        template.render(row_dict)
        if row_name in counts:
            counts[row_name] += 1
            name = f"{row_name}_{chr(ord('A') + counts[row_name] - 1)}{args.suffix}.docx"
        else:
            counts[row_name] = 1
            name = f"{row_name}{args.suffix}.docx"
        path = os.path.join(args.out_dir, name)
        template.save(path)
        written.append(name)
        print(f"GENERATED {name}")
    print(f"TOTAL={len(written)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

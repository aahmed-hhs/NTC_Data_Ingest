# NTC Data Ingest

Automates the daily NTC derog intake for the Division of Vetting, end to end:

```
RFI workbook (password-protected)          inbox\*RFI*.xlsx
  → dedupe the UAC A-numbers
  → Tableau "Vetting Information": paste the list, download the table as Excel
  → Mjolnir Portal Extractor (Pending ORR Appointments mode, RFI workbook as NTC derog sheet)
  → download a copy of the DV Sponsor Vetting Backlog Tracker from SharePoint
  → append the processed cases to the tracker (tracking numbers, dates, formulas, sibling highlight)
  → Mjolnir Report Generator: DS and SVP Word reports for the new cases
```

## Requirements

* Windows PC with Python 3.9+ (`py -3`), Microsoft Edge, Excel, and Git Bash.
* A local clone of the **Mjolnir** repo with its `.venv` created (the Portal Extractor and
  Report Generator steps run Mjolnir's own code with Mjolnir's Python).
* Access to the Tableau "Vetting Information" dashboard and the DV Sponsor Vetting Backlog
  Tracker on SharePoint with your own account.

## One-time setup (Git Bash)

1. Open `config.yaml` and set the few machine-specific values:

   | Key | Set to |
   |---|---|
   | `mjolnir.root` | folder of your Mjolnir clone (its `.venv\Scripts\python.exe` is used) |
   | `edge.user_data_dir` | any local folder for the dedicated "debug" Edge profile, e.g. `C:\<local>\edge-debug` (pick a folder that is **not** synced by OneDrive) |
   | `edge.exe` | path to `msedge.exe` if it is not in the default location |
   | `edge.downloads_dir` | your Downloads folder (fallback only) |
   | `input.password` | password of the RFI workbook. Put it in `config.local.yaml` (next to `config.yaml`, ignored by Git) as `input:` / `  password: "..."` |

   `inbox` and `output` stay relative, inside the project folder.

2. In the project folder:

   ```bash
   ./setup.bat
   ```

   Creates `.venv`, installs the package, creates the `inbox`/`output` folders, and puts an
   **NTC Data Ingest** shortcut on the Desktop. Does **not** run `playwright install` (blocked by
   the proxy); the browser steps use the installed Edge over its debugging port.

First time only, sign in to Tableau and SharePoint inside the debug Edge profile:

```bash
.venv/Scripts/python.exe -m ntc_data_ingest edge     # opens the Tableau page - sign in if asked
.venv/Scripts/python.exe -m ntc_data_ingest sharepoint   # downloads the tracker - sign in if asked
```

The debug profile (`edge.user_data_dir`) remembers both sessions, so this is normally needed once.

## Daily use

1. Drop the RFI workbook (`RFI_to_NTC_UAC Sponsor MM.DD.YYYY.xlsx`) into `inbox\`.
   Nothing else goes in `inbox`; only files matching `*RFI*.xlsx` are considered, and the newest
   one is used. After a successful run the workbook is moved into the run folder's `input\`, so
   the inbox is empty again (`input.after_run: copy` or `leave` to change that while testing).
2. Double-click the Desktop shortcut (or `./run_workflow.bat`). It first asks

   `DATE IAB RECEIVED THE CASE (MM/DD/YYYY, 'today', or Enter to leave blank):`

   (or pass `--iab-date 10/23/2026` to skip the prompt), then runs all steps unattended.
3. Everything the run creates is under `output\<date>\run_NN_HHMM\` - one folder per run, numbered
   in the order the workflow was started that day (`run_01_0939`, `run_02_1127`, ...):

```
output\2026-10-28\run_02_1127\
  input\        the RFI workbook this run was started from (moved out of the inbox)
  debug\        screenshots + element dumps of the browser steps, a_numbers.txt, report_input_*.xlsx
  downloads\    vetting_table.xlsx (Tableau), DV Sponsor Vetting Backlog Tracker.xlsx (SharePoint copy)
  processed_portal_data_<stamp>.xlsx                    Mjolnir Portal Extractor output
  DV Sponsor Vetting Backlog Tracker 2026-10-28.xlsx    tracker with the new cases appended
  reports\DS\   ORR_DS#NNNN_Pending ORR Appointment.docx
  reports\SVP\  ORR_DS#NNNN_Screening Vetting Packet.docx
```

The single-step commands below work inside the **latest run folder of the day** unless you pass
`--run output\2026-10-28\run_01_0939`; re-running a step in the same run folder replaces that
step's result.

## What each step does

| # | Step | How |
|---|------|-----|
| 1 | Read the RFI workbook | `msoffcrypto-tool` opens it with the password in `input.password`; column `UAC A Num` of sheet `Person`. Cells may hold several A-numbers (line breaks); every 9-digit number is kept once, in order. |
| 2-6 | Tableau | Attaches to debug Edge, fully reloads the dashboard, clicks **Clear List**, pastes the list into the "Copy and Paste UAC Alien Numbers" box with a real paste event, waits for the table, clicks **Download Table**, ticks the "Vetting Table" sheet, picks Excel, clicks Download. Edge is told over CDP to save silently into `downloads\` (bypasses the managed "ask where to save" prompt). If Tableau shows its *Lost connection / Reconnect* banner the sequence is retried on a reloaded page (`tableau.attempts`). |
| 6b | Duplicate check | If the same `Uac Alien No` appears more than once in the vetting table (Tableau merges the A# across a child's rows), only the record with the newest `uac_assessment_date_completed` is kept (ties: later row). The original download stays as `vetting_table.xlsx`; the cleaned copy `vetting_table_deduped.xlsx` is what the later steps use. You get a console warning (repeated at the end of the run), `debug\duplicates_removed.txt`, and a Windows pop-up (`dedupe.popup`). Turn off with `dedupe.enabled: false`. |
| 7-9 | Mjolnir Portal Extractor | No browser: runs `process_portal_data()` with Mjolnir's own venv inside the Mjolnir folder, mode `pending_orr_appointments`, with the RFI workbook as the NTC derog sheet, and writes the same Excel the page's download button gives. |
| 10 | SharePoint | Opens `.../_layouts/15/download.aspx?UniqueId=<guid>` (derived from the tracker link) in debug Edge; the file lands in `downloads\`. |
| 11 | Tracker update | Pastes the processed rows under their matching headers (O..AQ) at the first empty row; carries AGE / TENDER AGE FLAG / AGE OUT FLAG / UAC Duplicate A# Flag formulas down; stores DOBs as dates; `DATE DEROG RECEIVED FROM NTC` = date in the RFI file name; `DATE IAB RECEIVED THE CASE` = your answer; thin borders; `TRACKING NUMBER` continues from the highest `ORR_DS#` in the column, same sponsor first+last name = same number; sibling groups get the Color Legend fill (Accent 2 lighter 80 %, stepping to 60 % / 40 % when groups are adjacent). New rows never inherit the status colour of the row above. |
| 12 | Reports | Runs Mjolnir's Report Generator code twice (DS and SVP templates - newest file matching the pattern in Mjolnir's `Templates` folder), "Append SSN Verification Info" = Yes, filtered to the tracking numbers created in step 11, files named by tracking number. Uses a copy of the tracker (`debug\report_input_*.xlsx`) where the new rows' AGE / flag formulas are replaced by computed values, because a Python-saved workbook has no cached formula results. |

## Commands

```bash
P=.venv/Scripts/python.exe
$P -m ntc_data_ingest run [--iab-date 10/23/2026] [--file RFI.xlsx]     # full workflow (= run_workflow.bat)
$P -m ntc_data_ingest run --skip-mjolnir|--skip-sharepoint|--skip-tracker|--skip-reports
$P -m ntc_data_ingest run --table path\to\vetting_table.xlsx            # skip Tableau, start at step 7
$P -m ntc_data_ingest check [--file X]           # step 1 only: print the deduped A-numbers
$P -m ntc_data_ingest edge                       # open debug Edge on the Tableau page (sign-in)
$P -m ntc_data_ingest sharepoint [--run FOLDER]  # step 10 only
$P -m ntc_data_ingest tracker [--rows processed.xlsx] [--iab-date D] [--reports] [--run FOLDER]   # step 11 (+12)
$P -m ntc_data_ingest reports ORR_DS#2009 ORR_DS#2010 [--tracker FILE] [--run FOLDER]  # step 12
$P -m ntc_data_ingest dump --url URL [--run FOLDER]   # list a page's buttons/inputs into debug\
```

## Browser notes

The workflow never launches its own Chromium (blocked by conditional access / the proxy).
It checks whether Edge is listening on `http://127.0.0.1:9222`; if not, it closes Edge and
relaunches it with the debug profile, then attaches over CDP. If Edge does not start from the
script, start it yourself (Win+R), substituting your `edge.user_data_dir`:

```
msedge --remote-debugging-port=9222 --user-data-dir="<edge.user_data_dir>"
```

and run again; the script reuses that window. The debug profile is separate from your normal
Edge profile, so sign-ins done there do not carry over automatically. When a sign-in page appears, sign in in the Edge
window; the script waits (`tableau.login_timeout`, `sharepoint.login_timeout`).

## Tuning (config.yaml)

| Key | When to change |
|---|---|
| `input.pattern` | which inbox files count as the RFI workbook (`*RFI*.xlsx`) |
| `output.on_existing` | `suffix` (default) or `overwrite` for same-day reruns |
| `tableau.attempts`, `tableau.reconnect_wait` | retries after a Tableau "Lost connection" |
| `tableau.settle_seconds` | extra wait after the table shows data |
| `tableau.dialog_format` | `excel` (needed by Mjolnir) or `csv` |
| `tableau.paste_methods` | order of paste strategies if the widget stops accepting the paste event |
| `mjolnir.mode` | `pending_orr_appointments` (current) or `release_requests` |
| `sharepoint.url` | the tracker's link (site + sourcedoc GUID are read from it); `download_url` to override |
| `tracker.tracking_number.group_by` | which columns define a sibling group |
| `tracker.sibling_fill` | legend colour / disable the highlight |
| `tracker.ask_iab_date` | `false` to never prompt (then pass `--iab-date` or leave blank) |
| `reports.runs` | templates, suffixes; `reports.filter_to_new_rows: false` to report on the whole sheet |
| `*.enabled` | `false` on `mjolnir`, `sharepoint`, `tracker`, `reports` to stop the chain early |

## Troubleshooting

* **Something looks off in the browser steps** - look at the run's `debug\` folder: `01_dashboard`,
  `02_after_paste`, `03_dialog_open`, `04_after_download_click` (`.png` screenshot + `.txt`
  listing of every visible button/input). `05_timeout` / `03_no_dialog` appear on failure.
* **Tableau asks to sign in every run** - the debug profile lost its session; sign in once in
  that window (never run it InPrivate).
* **Tableau "Lost connection"** - handled automatically (Reconnect, then reload and retry); if it
  still fails three times in a row the server is having problems.
* **"The dialog's Download button stayed disabled" / "Could not get the A-numbers into the dashboard
  list"** - the pasted numbers never made it into the widget's list (the table stayed empty). This used
  to happen when the RFI file has a single A-number: Tableau took it as a search. A single A-number is
  now pasted twice so it goes in as a list. If it still happens, look at `02_after_paste.png`: the
  number left in the box with an unticked checkbox means the paste was taken as a search. Workaround:
  download the vetting table by hand and run `run --table <file>`.
* **The processed rows don't line up in the tracker** - the Mjolnir mode must be
  `pending_orr_appointments` for the "Pending ORR Appointments" sheet.
* **Reports show a blank age** - the report step must run from the workflow (it prepares the
  values); don't point Mjolnir's web page at a tracker saved by this tool without opening and
  saving it in Excel first.
* **Report run fails with "invalid literal for int()" / "The tracker has text where Mjolnir's Report
  Generator needs a number"** - a numeric tracker column (e.g. `Number of Times SSN Appears`,
  `Number of UACs For Sponsor`, `AGE`) contains text. Rows pasted from a web view or email often
  carry a non-breaking space in every empty cell. Blank-looking cells are cleared automatically in
  the report-input copy (the console says which columns/rows); if a cell holds real text such as
  `pending`, the step stops and names the column and rows - fix those cells in the tracker.
  Mjolnir's own Report Generator page fails on such cells too.
* The tracker copy is rewritten by Python (openpyxl). All cell text and formulas, whole-cell formatting
  (fills, bold, borders), column widths, validations, conditional formats, the pivot table and the
  formatting *inside* cells (bold or coloured parts of a note) are preserved - this was checked against
  the downloaded copy cell by cell. Not carried over: the SharePoint sensitivity-label metadata, printer
  settings, and the stored results of formulas (Excel recalculates them when the file is opened).

## Layout

```
NTC_Data_Ingest\
  config.yaml            all settings (paths are relative to this folder)
  setup.bat              one-time: venv + install + shortcut
  run_workflow.bat       daily entry point
  inbox\                 drop the RFI workbook here
  output\<date>\run_NN_HHMM\   everything one run produces (see above)
  src\ntc_data_ingest\
    cli.py               commands and the step chain
    config.py            config loading (relative paths resolved to the project folder)
    paths.py             output/<date>/run_NN_HHMM/{debug,downloads}
    inbox.py             step 1  (decrypt + dedupe)
    edge.py              debug Edge over CDP
    tableau.py           steps 2-6
    downloads.py         silent download capture shared by the browser steps
    mjolnir_step.py      steps 7-9  (+ _mjolnir_runner.py, run with Mjolnir's venv)
    sharepoint_step.py   step 10
    tracker_step.py      step 11
    reports_step.py      step 12 (+ _mjolnir_reports.py, run with Mjolnir's venv)
```

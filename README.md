# NTC Data Ingest

RFI workbook (password-protected) → deduped UAC A-numbers → Tableau "Vetting Information"
dashboard → `vetting_table.xlsx` → Mjolnir Portal Extractor processing (with the RFI workbook
as the NTC derog sheet) → `processed_portal_data_<stamp>.xlsx`, all in a dated folder.

## One-time setup (Git Bash)

```bash
cd /c/Users/Ahmed.Ahmed/local_files/projects/NTC_Data_Ingest
./setup.bat
```

This creates `.venv`, installs the package, creates the inbox/output folders from
`config.yaml`, and puts a **NTC Data Ingest** shortcut on the Desktop.

First time only, sign in to Tableau in the debug Edge profile:

```bash
.venv/Scripts/python.exe -m ntc_data_ingest edge
```

Sign in when the window opens. The profile remembers the session for later runs.

## Daily use

1. Drop the RFI workbook (`*RFI*.xlsx`) into the project's `inbox` folder (nothing else goes there).
2. Double-click the Desktop shortcut (or `./run_workflow.bat`). It first asks for
   **DATE IAB RECEIVED THE CASE** (or pass `--iab-date 10/23/2026`), then runs steps 1-11.
3. Everything the run creates is under `output\<run date>\`:

```
output\2026-10-28\
  debug\        screenshots + element dumps of the browser steps, a_numbers.txt
  downloads\    vetting_table.xlsx (Tableau), DV Sponsor Vetting Backlog Tracker.xlsx (SharePoint copy)
  processed_portal_data_<stamp>.xlsx            Mjolnir Portal Extractor output
  DV Sponsor Vetting Backlog Tracker 2026-10-28.xlsx   tracker with the new rows appended
  reports\DS\   ORR_DS#NNNN_Pending ORR Appointment.docx   (Mjolnir Report Generator, DS template)
  reports\SVP\  ORR_DS#NNNN_Sponsor Vetting Packet.docx    (SVP template); SSN verification appended
```

A second run on the same day adds `_2`, `_3`, ... to file names instead of overwriting.

## Commands

```bash
.venv/Scripts/python.exe -m ntc_data_ingest check            # decrypt + dedupe only, no browser
.venv/Scripts/python.exe -m ntc_data_ingest check --file X   # same, for a specific workbook
.venv/Scripts/python.exe -m ntc_data_ingest edge             # just open debug Edge on the Tableau page
.venv/Scripts/python.exe -m ntc_data_ingest run              # full workflow
.venv/Scripts/python.exe -m ntc_data_ingest run --skip-mjolnir            # stop after the Tableau download
.venv/Scripts/python.exe -m ntc_data_ingest run --table path\to\vetting_table.xlsx   # Mjolnir step only
.venv/Scripts/python.exe -m ntc_data_ingest tracker --iab-date 10/23/2026 [--reports]   # step 11 (+12)
.venv/Scripts/python.exe -m ntc_data_ingest reports ORR_DS#2009 ORR_DS#2010    # step 12 for given cases
.venv/Scripts/python.exe -m ntc_data_ingest dump --url URL   # list a page's buttons/inputs (new pages)
```

## Mjolnir step (7-9)

Instead of driving the Portal Extractor web page, the workflow runs the same function the
page calls (`src.portal_extractor.main.process_portal_data`) using Mjolnir's own venv Python
inside the Mjolnir folder, then writes the Excel exactly like the page's download button
(sheet "Data", column width 30). Mode is `mjolnir.mode` in config.yaml
(`release_requests` or `pending_orr_appointments`).

## Report step (12)

Runs Mjolnir's Report Generator code (`define_template` / `define_source`) with Mjolnir's venv,
once per entry in `reports.runs` (DS and SVP templates, newest file matching the pattern in
Mjolnir's `Templates` folder), filtered to the tracking numbers created in this run, with
"Append SSN Verification Info" = Yes. Because a Python-saved workbook has formulas without
cached values, the run uses a copy of the tracker (in `debug\`) where the new rows' AGE /
TENDER AGE FLAG / AGE OUT FLAG hold computed values; the tracker itself keeps the formulas.

## How the browser part works

The workflow never launches its own Chromium (blocked by conditional access / proxy).
It checks whether Edge is already listening on `http://127.0.0.1:9222`; if not, it closes
Edge and relaunches it with the debug profile in `C:\Users\Ahmed.Ahmed\local_files\edge-debug`,
then attaches over CDP, navigates to the Tableau URL, pastes the list via the Windows
clipboard (Ctrl+A, Ctrl+V, Enter), waits until an A-number appears in the table plus a
settle delay, clicks **Download Table**, and saves the file.

If Edge does not start from the script, start it yourself (Win+R):

```
msedge --remote-debugging-port=9222 --user-data-dir="C:\Users\Ahmed.Ahmed\local_files\edge-debug"
```

and run the workflow again; it reuses that window.

## Tuning (config.yaml)

| Key | When to change |
|---|---|
| `tableau.paste_box_selector` | box not found / wrong box picked |
| `tableau.paste_delimiter` | Tableau expects commas instead of line breaks |
| `tableau.settle_seconds` | table needs more time before downloading |
| `tableau.dialog_format` | `csv` or `excel` in the Download Crosstab dialog |
| `tableau.clear_list_button_text` | set to `null` if the list should NOT be cleared before pasting |
| `tableau.download_button_selector` | button not found by its text |
| `output.on_existing` | `suffix` (default) or `overwrite` for same-day reruns |
| `mjolnir.mode` | Portal Extractor mode: `release_requests` / `pending_orr_appointments` |
| `mjolnir.enabled` | `false` to stop after the Tableau download |

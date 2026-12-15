# RowPilot · Excel and CSV cleanup

Merge monthly exports, find conflicting IDs and produce a reviewable Excel workbook. A desktop app and a command-line script share the same cleanup rules.

![RowPilot running on the synthetic order batch](docs/preview.png)

## Try the two-file example

Choose **Load demo**, then **Review**. Search for `SO-4104` to see two rows with different amounts. Both stay out of the clean export until someone resolves the discrepancy. The originals are unchanged.

| Input | Ready | Missing or conflicting ID | Exact duplicate | Blank |
| ---: | ---: | ---: | ---: | ---: |
| 257 | 237 | 10 | 8 | 2 |

[First CSV](examples/orders-01.csv) · [Second workbook](examples/orders-02.xlsx) · [Example output](examples/report.xlsx)

All example records are synthetic. Run `python make_demo.py` to regenerate the two input files.

## Run on Windows

Tested with Python 3.13 on Windows 11. From the project directory in PowerShell, run

```powershell
py -3.13 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe app.py --demo
```

Omit `--demo` for an empty session. The desktop app works locally without an account.

## Use your own files

1. Select **Open files** or drop one or more files together. Each selection replaces the current batch.
2. Pick a key column to check IDs. Leave it at **None** to skip ID checks. Choose whether to trim outer whitespace and remove repeated records.
3. Search by field, filename or reason. Review rows include a source filename and record number. Filters only change the preview.
4. Choose **Export Excel report** for Summary, Clean and Audit worksheets. **Export CSV** writes all ready rows. Choose a new filename for each export.

![Reviewing every conflicting and missing ID](docs/review.png)

## Repeat from the command line

```powershell
.\.venv\Scripts\python.exe batch.py examples/orders-01.csv examples/orders-02.xlsx --key "Order ID" -o report.xlsx
```

Use an output ending in `.csv` for cleaned text only. Optional switches include `--keep-duplicates` and `--keep-spaces`. Omit `--key` to ignore ID conflicts.

## Data rules and limits

- Accepts comma-delimited UTF-8 CSV and the first worksheet of XLSX. Supply one header row and the same unique column names in every file. Header matching ignores case and outer whitespace. Column order may differ. Filenames must be distinct.
- After optional trimming, blank rows are classified first. Missing keys or conflicting rows with the same key go to Review. Exact duplicates are considered last. Field comparisons are case sensitive.
- Data is imported as text. Dates are normalized to ISO strings. Store IDs as text in the input to keep leading zeros. Numeric formatting, styles and extra sheets do not carry over. Convert Excel formulas and errors to values first.
- CSV export prefixes formula-like strings with an apostrophe. XLSX data cells are written as literal strings. Use the workbook for text identifiers that spreadsheet software might reinterpret on CSV import.
- Audit contains the normalized rows and their source record numbers, with the header counted as record 1. It does not edit or resolve conflicts. The app holds the batch in memory and pages the preview in groups of 100.

## Verify and build

```powershell
.\.venv\Scripts\python.exe -m unittest -v
.\.venv\Scripts\python.exe -m pip install pyinstaller==6.22.3
.\.venv\Scripts\python.exe -m PyInstaller --onefile --windowed --name RowPilot --add-data "examples:examples" app.py
$env:QT_QPA_PLATFORM = "offscreen"
$p = Start-Process ".\dist\RowPilot.exe" -ArgumentList "--self-test" -WindowStyle Hidden -PassThru -Wait
$p.ExitCode
Remove-Item Env:QT_QPA_PLATFORM
```

Exit code 0 means the packaged demo check passed. Build locally from source. This repository contains no prebuilt executable.

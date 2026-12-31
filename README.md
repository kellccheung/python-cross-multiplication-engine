# Python Cross Multiplication Engine

Scales Prophet base-run `.PRN` projection files to target sales premiums by Product Code, SPCODE, and sales projection group.

This v1 program performs scale-only cross multiplication. Cash flow stacking is out of scope. Every numeric data column is multiplied by one factor per file and projection group:

`Factor = target sales premium / first-data-row ANN_PREM_IF_USD_1`

Sales amounts must use the same annualized USD premium measure as `ANN_PREM_IF_USD_1`.

## Setup on Windows

From Command Prompt in the program folder:

```bat
setup.bat
```

Python 3.12 or later is expected. `setup.bat` creates a local virtual environment in `.venv` and installs `requirements.txt` into it. `run.bat` uses `.venv\Scripts\python.exe`.

## Configuration

Default config file: `config\config.xlsx`

| Sheet | Purpose |
|-------|---------|
| Runs | One row per Prophet run: `Run_ID`, `Enabled`, `PRN_Input_Folder`, `Sales_Workbook`, `Sales_Sheet`, `Output_Root` |
| Projection_Groups | Enabled sales columns for each run: `Run_ID`, `Column_Name`, `Enabled` |
| Settings | `Header_Row`, `First_Data_Row`, `Cache_Root`, `Log_Root` |

Relative paths resolve from the program folder, which is the folder that contains `run.bat`.

Recalculate and save each sales workbook in Excel before running. The program reads cached formula results and does not recalculate Excel.

## Run

Run `setup.bat` first. `run.bat` uses the `.venv` interpreter and exits if that environment is missing.

```bat
run.bat
```

Optional config path:

```bat
run.bat config\config.xlsx
```

Exit codes:

- `0` = `SUCCESS` or `SUCCESS_WITH_WARNINGS`
- nonzero = `FAILED`

A timestamped CSV report and summary text file are written under `logs\`.

## Sample data

Synthetic samples are in `samples\`. The default `config\config.xlsx` points at those files.

The sample run is expected to finish as `FAILED` because `F00BAD#1701.PRN` has no sales key. Other files still process. `E99Z1A#1601` is a sales-only key and is reported as a warning.

## Tests

```bat
.venv\Scripts\python.exe -m unittest discover -s tests -v
```

## Operating rules used in v1

- Scan `*.PRN` in the configured input folder only.
- Product Code is the first six filename characters. SPCODE is the four digits after `#`.
- Duplicate sales keys or duplicate PRN keys are rejected.
- Blank, negative, or non-finite sales amounts are rejected.
- Zero sales writes a zero-valued PRN. Positive sales with a zero base premium fails that file and group.
- Output numbers use exactly six decimal places and CRLF line endings.
- Unchanged PRN files reuse Parquet cache entries. Cache invalidation uses file size, modification time, and parser settings.
- Source PRN files are never modified. Existing output is replaced only after a complete temporary file is written.
- Stale output files from earlier executions are not deleted automatically.
- Output replacement is atomic per file, not per run. A failed run may contain newly written files and files left from an earlier execution.

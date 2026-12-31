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
| Runs | One row per Prophet run: `Run_ID`, `Enabled`, `PRN_Input_Folder`, `Sales_Workbook`, `Sales_Sheet` |
| Projection_Groups | Sales columns for each run: `Run_ID`, `Column_Name`, `Enabled`, `Output_Path` |
| Settings | `Header_Row`, `First_Data_Row`, `Cache_Root`, `Log_Root`, `Step` |

`Step` is required and must be `compile` or `scale`. One `run.bat` execution performs only the selected step for every enabled run.

Relative paths resolve from the program folder, which is the folder that contains `run.bat`.

Each enabled projection group writes its scaled PRN files into the folder named by that row's `Output_Path`. The program does not append the group name or the run id. Example folders: `output\27Q1\SAMPLE_A`, `output\27Q2\SAMPLE_A`, `output\27Q1\SAMPLE_B`.

Recalculate and save each sales workbook in Excel before running. The program reads cached formula results and does not recalculate Excel.

## Run

Run `setup.bat` first. `run.bat` uses the `.venv` interpreter and exits if that environment is missing.

The two steps run separately:

1. After Prophet PRN files arrive, set `Step` to `compile` and run the program. This writes unscaled numeric Parquet, structure metadata, and a manifest under `Cache_Root\<Run_ID>\`.
2. Later, when the sales workbook is ready, set `Step` to `scale` and run the program again. Scale reads the compiled files and does not need the original PRN files.
3. After upgrading to numeric Parquet, run compile again before scale so the compiled store is numeric.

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

The default sample config uses `Step=compile`. That compile run is expected to succeed. After changing `Step` to `scale`, the sample scale run is expected to finish as `FAILED` because `F00BAD#1701.PRN` has no sales key. Other files still process. `E99Z1A#1601` is a sales-only key and is reported as a warning.

## Tests

```bat
.venv\Scripts\python.exe -m unittest discover -s tests -v
```

## Operating rules used in v1

- `Step=compile` scans `*.PRN` in the configured input folder only and writes compiled numeric Parquet files.
- Every PRN data cell must be a finite number.
- `Step=scale` reads compiled numeric Parquet, structure files, and the manifest. It does not parse original PRN files and does not require those PRN files to remain.
- Product Code is the first six filename characters. SPCODE is the four digits after `#`.
- Duplicate sales keys or duplicate PRN keys are rejected.
- Blank, negative, or non-finite sales amounts are rejected.
- Zero sales writes a zero-valued PRN. Positive sales with a zero base premium fails that file and group.
- Scaled values keep full precision until PRN write. Output numbers use exactly six decimal places and CRLF line endings.
- Unchanged PRN files are skipped on recompile. Skip detection uses file size, modification time, parser settings, and cache format.
- After this numeric Parquet change, rerun compile before scale.
- Source PRN files are never modified. Existing output is replaced only after a complete temporary file is written.
- Stale output files from earlier executions are not deleted automatically.
- Output replacement is atomic per file, not per run. A failed run may contain newly written files and files left from an earlier execution.

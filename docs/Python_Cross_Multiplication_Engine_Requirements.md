# Python Cross Multiplication Engine

**Functional and Technical Requirements Specification**  
Version 1.0 | 30 December 2026

**Status:** Consolidated requirements for AI-assisted implementation. Cash flow stacking is excluded from this version.

---

## 1. Purpose and scope

Build a maintainable Python program to scale Prophet base-run PRN projection files to target sales premiums by Product Code, SPCODE and sales projection group. The program will run locally on Windows, use Polars for numerical processing, and reuse unchanged Prophet base runs through persistent Parquet caching.

**In scope:**  
PRN parsing; Excel-based configuration; Excel sales inputs with cached formula values; file-to-sales mapping; scaling; per-group PRN output; incremental Parquet cache; sequential execution; BAT launcher; logging and error reporting.

**Out of scope:**  
Cash flow stacking, cohort shifting, output numerical reconciliation, automatic Excel recalculation, parallel processing, and advanced workflow frameworks.

---

## 2. Confirmed input specification

### 2.1 Prophet base-run files

| ID      | Requirement |
|---------|-------------|
| PRN-001 | Read Prophet base-run comma-separated text files with `.PRN` extension. |
| PRN-002 | Header row and first data row are configurable; defaults are row 3 and row 5 (1-based). |
| PRN-003 | Extract Product Code from first six filename characters and SPCODE from four digits immediately following `#`. Use the pair as the matching key. |
| PRN-004 | Find `ANN_PREM_IF_USD_1` by header name; take its value from the first data row as the base premium. |
| PRN-005 | Preserve filename, header content, column order, row order and non-data lines in output. |

**Sample:** `C07A2V#1401.proj.txt` (uploaded representation). Observed: 168 columns, 1,213 data rows, first-row `ANN_PREM_IF_USD_1` = 680.400000; row 1 = `C07A2V`, row 2 = `"!"`, row 4 = `"*"`. The original production extension is `.PRN`.

### 2.2 Sales workbook

| ID        | Requirement |
|-----------|-------------|
| SALES-001 | Use `.xlsx` as the primary sales input format. Each Prophet run may reference its own sales workbook. |
| SALES-002 | Match rows using Product Code and SPCODE; support multiple target-sales projection group columns such as `27Q1` and `27Q2`. |
| SALES-003 | Select projection group columns explicitly in Excel configuration by header name; do not infer every numeric column as a group. |
| SALES-004 | Read cached results of Excel formula cells. User recalculates and saves workbook in Excel before execution; Python does not recalculate. |
| SALES-005 | Support a variable number of enabled projection groups; each enabled group names its own output folder in configuration. |

**Illustrative sales table:**  
`Product_Code` | `SPCODE` | `27Q1` | `27Q2`, with one row per composite key. Other descriptive columns may exist and are ignored unless explicitly configured.

**Implementation note:** openpyxl with `data_only=True` reads cached formula results, not live formulas. A numeric cached result does not establish that it is current. Missing/non-numeric results should be rejected as invalid input (proposed control).

---

## 3. Calculation and output rules

| ID      | Requirement |
|---------|-------------|
| CM-001  | For each PRN file and enabled projection group, obtain target premium from the matching sales record. |
| CM-002  | Scaling factor = target sales premium / first-data-row `ANN_PREM_IF_USD_1`. |
| CM-003  | Multiply every numerical column in every data row by the same file/group scaling factor. |
| CM-004  | If target sales premium is zero, generate a PRN output file with all numerical values equal to zero. |
| CM-005  | Write exactly six decimal places for each output numerical value. |
| OUT-001 | Write each enabled projection group's PRN files into the `Output_Path` named on that group row, and preserve each original PRN filename. |
| OUT-002 | Overwrite existing output files safely: write a temporary file in the destination directory, close it, then use `os.replace()`. Never modify source files. |

For product \( p \), SPCODE \( s \), group \( g \), projection row \( t \) and numeric column \( c \):

\[
\text{Factor}(p,s,g) = \frac{\text{Sales}(p,s,g)}{\text{BasePremium}(p,s)}
\]

\[
\text{Output}(p,s,g,t,c) = \text{Input}(p,s,t,c) \times \text{Factor}(p,s,g)
\]

**Worked example:**  
Sample base premium = 680.400000; illustrative target sales = 100,000.  
Factor = \( 100000 / 680.4 \approx 146.972369 \).  
The first output `ANN_PREM_IF_USD_1` value is `100000.000000` after formatting.

**Zero denominator:** A positive target with a zero base premium must fail that file/group, not divide by zero. For a zero target, generate zero output without division. These are agreed operational rules from the discussion.

---

## 4. Multiple runs and folder structure

Each configured Prophet run is processed independently and may use a different sales workbook. Each enabled projection group may use a different output folder. A `Run_ID` identifies the job in configuration and reporting.

**Example proposed layout:**

```
CrossMultiplication/
├── run.bat
├── config/
│   └── config.xlsx
├── src/
│   ├── main.py
│   ├── processing.py
│   └── utils.py
├── cache/
│   └── <Run_ID>/
├── output/
│   └── <Projection_Group>/
│       └── <Run_ID>/
│           └── <Original_Filename>
└── logs/
```

The folder layout and three-file module split are recommendations, not rigid requirements. Input, output and cache paths must be kept distinct; avoid overwriting PRN sources.

---

## 5. Excel configuration: proposed minimum schema

| Worksheet         | Columns / settings                                              | Purpose |
|-------------------|-----------------------------------------------------------------|---------|
| Runs              | Run_ID, Enabled, PRN_Input_Folder, Sales_Workbook, Sales_Sheet | Define independent processing jobs and input locations. |
| Projection_Groups | Run_ID, Column_Name, Enabled, Output_Path                       | Explicitly select sales columns for each run and name each group's output folder. |
| Settings          | Header_Row=3, First_Data_Row=5, Cache_Root, Log_Root            | Shared defaults; no unnecessary tuning controls. |

**Default config path:** `config/config.xlsx` relative to `run.bat`. Resolve relative paths against the program root (proposed). Use exact column header matching. Configuration must validate unique `Run_ID` values and enabled groups before processing (proposed).

---

## 6. Processing and cache architecture

| ID       | Requirement |
|----------|-------------|
| TECH-001 | Use Python with Polars for PRN numerical data and Parquet processing; use openpyxl for Excel workbooks. |
| TECH-002 | Run on a local Windows computer through `run.bat`; no PowerShell requirement. |
| PERF-001 | Support more than 3,000 PRN files, approximately 5.6 GB of source data. |
| PERF-002 | Process files sequentially, one PRN at a time. Do not implement parallel execution or worker-count configuration in v1. |
| CACHE-001| Store unscaled PRN numerical data in persistent Parquet files so the same Prophet base run can be reused. |
| CACHE-002| Detect changed source files using size and modification time; rebuild only affected cache entries. |
| CACHE-003| Invalidate affected cache entries if parsing settings change. Update manifest only after successful conversion. |
| CACHE-004| Retain non-data header records and necessary formatting metadata separately so Parquet conversion does not lose PRN structure. |

**Recommended per-file sequence:**  
Check manifest → rebuild cache if needed → load one Parquet file → look up sales targets → calculate all enabled groups → write outputs safely → release data → continue.

Read each sales workbook once per run. The cache manifest should include source path, size, mtime, parsing settings, cache path and conversion status.

Cache detection by size/mtime is an agreed initial design, not cryptographic verification. Optional hashing can be added later if required.

---

## 7. Errors, warnings and reporting

| ID      | Scenario                                      | Required behavior |
|---------|-----------------------------------------------|-------------------|
| ERR-001 | PRN file has no matching sales key            | Log error; skip affected file; continue other files. |
| ERR-002 | Sales key has no matching PRN file            | Log warning; continue. Warning alone does not fail execution. |
| ERR-003 | Invalid PRN, base premium, or output write    | Log file/group error; continue independent work. |
| ERR-004 | Run-level invalid config or sales workbook    | Skip affected run; continue other valid runs where possible. |
| ERR-005 | Any processing error occurs                   | Final overall status FAILED; BAT returns nonzero exit code. |
| LOG-001 | Each execution                                | Write timestamped CSV report with Run_ID, filename, projection group, target sales, base premium, scaling factor, status and error message. |
| LOG-002 | Warnings only                                 | Overall status SUCCESS_WITH_WARNINGS; BAT exit code 0. |

Output replacement is atomic per file, not per run. A failed run may contain a mixture of newly written and previous outputs; the execution summary must make this clear. Protect source data and avoid simultaneous writers to the same output folder (simple execution lock recommended).

---

## 8. Acceptance criteria for initial implementation

- For sample file `C07A2V#1401`, the denominator is read from the first data row by `ANN_PREM_IF_USD_1` name, regardless of its column position.
- Every numerical value is scaled using one factor per PRN file and projection group; output has six decimal places.
- A zero sales target produces a file with all numerical data values zero and unchanged structural lines.
- Each enabled sales group writes into the folder named by its `Output_Path`, with original PRN filenames preserved.
- Multiple configured Prophet runs use independent sales workbooks. Enabled groups may use independent output folders.
- Unchanged PRN inputs reuse Parquet; changed PRN inputs are reconverted; relevant parser-setting changes invalidate cache.
- One file failure does not prevent other files from processing; missing sales keys in PRN are errors; unmatched sales-only keys are warnings.
- Existing output is replaced only after a complete temporary file has been written.
- The BAT launcher uses default config location and returns a failure exit code if processing errors occurred.
- No output numerical reconciliation or additional post-write validation is required in v1.

---

## 9. Open implementation details (not yet confirmed)

- Exact production PRN filename suffix patterns and whether input folders are scanned recursively.
- Whether sales key duplicates should be rejected, aggregated, or handled by a defined rule; rejection is the safer proposed default.
- Behavior for blank/negative sales amounts and non-finite source values; explicit rejection is proposed until business rules are supplied.
- Whether `.csv` sales files should also be supported; Excel is confirmed, CSV remains optional.
- Which config settings can vary by run (header/data row currently proposed as shared defaults).
- Handling of duplicate PRN composite keys or duplicate filenames across subfolders within one run.
- Exact source encoding and treatment of nonnumeric data columns, if any. The sample data rows are fully numeric.
- Whether all header/structural lines must be byte-identical; preserving content is confirmed, byte-identical line endings/quoting is not specified.
- Output directory cleanup of stale files from earlier executions: do not delete automatically without an agreed rule.

---

## 10. Instructions for AI coding assistant

Implement the specification above as a small, maintainable Python project. Follow the confirmed rules; treat Section 9 as unresolved and do not silently invent business behavior. Where necessary, use the conservative proposed defaults and document them clearly.

- Use Python, Polars, openpyxl, pathlib and standard-library modules. Use Polars for numerical processing and Parquet caching.
- Prefer a few clear functions and modules. Avoid class hierarchies, plugin systems, generic workflow engines, unnecessary configuration and premature optimization.
- Process one PRN file at a time and reuse its loaded numerical data for all enabled projection groups. Avoid loading all PRNs into memory.
- Preserve PRN structure and filenames; format output numerical cells to exactly six decimal places. Do not use float formatting that produces NaN/Infinity silently.
- Implement incremental Parquet cache with a small manifest and safe cache replacement. Cache only unscaled source data.
- Read Excel formula cached values only. Never invoke Excel recalculation or modify the sales workbook.
- Provide `run.bat` that resolves paths relative to its own directory, invokes the designated Python interpreter, and propagates exit codes.
- Use file-level error handling, clear logs, timestamped CSV summary and atomic output replacement. Do not overwrite or delete source inputs.
- Write focused automated tests for parsing, key extraction, first-row denominator, scaling, zero sales, cache invalidation, output formatting, error continuation and multi-run isolation.
- Deliver complete runnable source code, a minimal `requirements.txt`, a sample config workbook schema, README with Windows CMD setup/run instructions, and test instructions.
- Do not implement cash flow stacking, parallel processing, Excel automation or post-write numerical reconciliation in v1.

---

## 11. Implementation sequence

**Recommended order:**

1. PRN reader/writer tested against the sample
2. Sales/config loader
3. Cross multiplication and zero-sales cases
4. Persistent Parquet cache
5. Multi-run orchestration and BAT
6. Logs, error continuation and automated tests

Validate a small representative subset before running all 3,000+ files.

**Reference sample:** `C07A2V#1401.proj.txt`, provided by the requester. This specification is based on the agreed discussion and the inspected sample; illustrative sales figures and proposed config layouts are not actual production data.

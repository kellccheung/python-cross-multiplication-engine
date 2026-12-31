# Python Cross Multiplication Engine — locked requirements baseline

Date: 2026-12-30

This baseline records the operating rules for v1 after the requirements review. It combines:

- the specification `Python_Cross_Multiplication_Engine_Requirements.md`
- the confirmed scope answers: scale-only replacement; scale every numeric data column
- the review plan defaults, adopted because the plan was accepted for implementation without revisions

The v1 program is implemented in this folder. Synthetic sample files sit under `samples/`. They follow the specification and are not production data.

## Scope

After Prophet writes base-run PRN files, the engine compiles those files to Parquet, then later scales each compiled file to a target sales premium for each Product Code, SPCODE, and projection group. The Settings `Step` value selects `compile` or `scale` for one `run.bat` execution. Cash flow stacking and cohort shifting are out of scope for v1. Each output folder is an unstacked scaled profile for that sales group. Scale reads the compiled Parquet store and does not require the original PRN files to remain.

## Units rule

`ANN_PREM_IF_USD_1` is the base annualized in-force premium in USD, read from the first data row by header name.

Sales amounts in each enabled projection-group column must use the same premium measure and the same currency. The scaling factor is:

`Factor = target sales premium / first-data-row ANN_PREM_IF_USD_1`

The engine treats both numbers as the same unit. It cannot detect a monthly-premium, local-currency, or policy-count sales input. A mismatch would scale every numeric cash flow and still be reported as a successful calculation.

## Filename, scan, and first-data-row rule

- Production inputs are comma-separated text files with a `.PRN` extension.
- Product Code is the first six filename characters.
- SPCODE is the four digits immediately following `#`.
- The matching key is the Product Code + SPCODE pair.
- Example production-style name: `C07A2V#1401.PRN`. The inspected sample was described as `C07A2V#1401.proj.txt`.
- Scan `*.PRN` in the configured input folder only. Do not scan subfolders.
- Header row default: 3. First data row default: 5. Both are 1-based and shared Settings values.
- The first data row is the base-premium row for every product. `ANN_PREM_IF_USD_1` on that row is the denominator.

## Calculation rules

- Every PRN data cell is a finite number. Scale every data column by the same file/group factor, including time, duration, age, rate, or count fields.
- Compiled Parquet stores unscaled numeric `Float64` values.
- Zero target sales writes a structural copy with all numeric values `0.000000` and does not divide.
- Positive target sales with a zero base premium fails that file/group.
- Scaled values keep full precision until PRN write. Output numbers use exactly six decimal places.
- One output folder per enabled group. The folder is the `Output_Path` on that Projection_Groups row. Original PRN filenames are preserved. The engine does not append the group name or the run id.
- Source PRN files are never modified. Output replacement writes a temporary file in the destination directory, then uses `os.replace()`.

## Section 9 defaults adopted for v1

- Reject duplicate Product Code + SPCODE keys in the sales sheet.
- Reject duplicate Product Code + SPCODE keys among PRN files in one run.
- Reject blank, negative, or non-finite sales amounts, and non-finite source values.
- Sales input is `.xlsx` only. CSV sales files are out of v1.
- Header row and first data row stay shared Settings defaults.
- Every PRN data cell must parse as a finite number. Blank or non-numeric data cells fail that file.
- Preserve structural line content. Write Windows CRLF line endings. Byte-identical quoting is not required.
- Do not delete stale output files automatically.
- Resolve relative config, input, cache, and output paths against the program root (`run.bat` directory).
- Keep v1 without post-write numerical reconciliation, as specified.
- Compile may skip an unchanged PRN when size, modification time, parser settings, and cache format still match. Scale does not compare compiled files with original PRNs.
- After the numeric Parquet change, rerun compile before scale so the compiled store is numeric.

## Sample files

Synthetic samples are in `samples/`:

1. `samples/input/SAMPLE_A/C07A2V#1401.PRN` matches the specified layout: 168 columns, 1,213 data rows, first-row `ANN_PREM_IF_USD_1` = 680.400000.
2. `samples/sales/sales_SAMPLE_A.xlsx` and `samples/sales/sales_SAMPLE_B.xlsx` contain Product Code, SPCODE, and projection-group columns.
3. `samples/config/config.xlsx` uses the proposed Runs / Projection_Groups / Settings schema.

See `samples/README.md` for the invented matching cases.

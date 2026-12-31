# Synthetic sample files

These files are invented from the requirements. They are not Prophet production output and not real sales figures.

Regenerate them with:

```bat
.venv\Scripts\python.exe samples\generate_samples.py
```

Paths in `config/config.xlsx` are relative to this `samples` folder.

## PRN files

Production-style names use a six-character Product Code, `#`, and a four-digit SPCODE.

| File | Role |
|------|------|
| `input/SAMPLE_A/C07A2V#1401.PRN` | Named sample. 168 columns, 1,213 data rows, first-row `ANN_PREM_IF_USD_1` = 680.400000. Row 1 = `C07A2V`, row 2 = `"!"`, header on row 3, row 4 = `"*"`, data from row 5. |
| `input/SAMPLE_A/C07A2V#1402.PRN` | Matching sales row with `27Q1` = 0. |
| `input/SAMPLE_A/D12B9K#1501.PRN` | Second product with positive sales. |
| `input/SAMPLE_A/F00BAD#1701.PRN` | PRN with no sales key. Expected file-level error. |
| `input/SAMPLE_B/C07A2V#1401.PRN` | Second run, shorter projection, different sales workbook. |

`ANN_PREM_IF_USD_1` is column 13, so the denominator must be found by header name. Every data cell is numeric. Line endings are CRLF.

## Sales workbooks

`sales/sales_SAMPLE_A.xlsx` and `sales/sales_SAMPLE_B.xlsx` use sheet `Sales`.

Columns: `Product_Code`, `SPCODE`, `Product_Name`, `Issue_Year`, `27Q1`, `27Q2`, `27Q3`.

- Amounts are annualized premium in USD, matching `ANN_PREM_IF_USD_1`.
- `Issue_Year` is numeric and is not a projection group.
- `27Q3` is present and disabled in configuration.
- `C07A2V` / `1401` / `27Q1` is the formula `=50000+50000` with cached result `100000`, matching the worked example.
- `E99Z1A` / `1601` is a sales-only key. Expected warning.

## Config workbook

`config/config.xlsx` follows the proposed schema:

- `Runs`: `SAMPLE_A` and `SAMPLE_B` enabled, `SAMPLE_OFF` disabled.
- `Projection_Groups`: `27Q1` and `27Q2` enabled for `SAMPLE_A`; `27Q3` disabled. Each row names its own `Output_Path`, for example `output/27Q1/SAMPLE_A` and `output/27Q1/SAMPLE_B`.
- `Settings`: `Header_Row=3`, `First_Data_Row=5`, `Cache_Root=cache`, `Log_Root=logs`, `Step=compile`.

Run compile first. Then set `Step` to `scale` to apply the sales workbooks. Scale reads the compiled files under `cache\` and does not need the original PRN files.

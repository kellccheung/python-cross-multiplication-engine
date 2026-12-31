"""Generate synthetic Prophet PRN, sales, and config samples.

These files are invented from the requirements. They are not production data.
"""

from __future__ import annotations

import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

ROOT = Path(__file__).resolve().parent
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
ET.register_namespace("", NS["m"])

NAMED_COLUMNS = [
    "t",
    "POL_YEAR",
    "DUR_M",
    "AGE_AT_ENTRY",
    "INIT_POLS_IF",
    "NO_POLS_IF",
    "PREM_INC_USD",
    "CLAIMS_DTH_USD",
    "CLAIMS_SURR_USD",
    "COMM_USD",
    "EXP_USD",
    "RESERVE_USD",
    "ANN_PREM_IF_USD_1",
    "SUM_ASSURED_USD",
]


def column_names() -> list[str]:
    names = list(NAMED_COLUMNS)
    next_id = 1
    while len(names) < 168:
        names.append(f"CF_{next_id:03d}_USD")
        next_id += 1
    if names.index("ANN_PREM_IF_USD_1") == 0:
        raise RuntimeError("ANN_PREM_IF_USD_1 must not be the first column")
    if len(names) != 168:
        raise RuntimeError(f"Expected 168 columns, got {len(names)}")
    return names


def format_number(value: float) -> str:
    return f"{value:.6f}"


def write_prn(
    path: Path,
    product_code: str,
    base_premium: float,
    data_rows: int,
    decline: float,
) -> None:
    headers = column_names()
    prem_idx = headers.index("ANN_PREM_IF_USD_1")
    lines = [
        product_code,
        '"!"',
        ",".join(headers),
        '"*"',
    ]
    for t in range(data_rows):
        premium = base_premium * ((1.0 - decline) ** t)
        values: list[float] = []
        for idx, name in enumerate(headers):
            if name == "t":
                values.append(float(t))
            elif name == "POL_YEAR":
                values.append(float(t // 12 + 1))
            elif name == "DUR_M":
                values.append(float(t))
            elif name == "AGE_AT_ENTRY":
                values.append(35.0)
            elif name == "INIT_POLS_IF":
                values.append(1.0)
            elif name == "NO_POLS_IF":
                values.append(max(0.0, 1.0 - 0.002 * t))
            elif idx == prem_idx:
                values.append(premium)
            elif name == "PREM_INC_USD":
                values.append(premium / 12.0)
            elif name == "CLAIMS_DTH_USD":
                values.append(premium * 0.01)
            elif name == "CLAIMS_SURR_USD":
                values.append(premium * 0.02)
            elif name == "COMM_USD":
                values.append(premium * 0.05 if t == 0 else 0.0)
            elif name == "EXP_USD":
                values.append(25.0 + premium * 0.01)
            elif name == "RESERVE_USD":
                values.append(premium * 0.4 * (t + 1) / 12.0)
            elif name == "SUM_ASSURED_USD":
                values.append(premium * 10.0)
            else:
                values.append(premium * 0.001 * ((idx % 7) + 1))
        lines.append(",".join(format_number(value) for value in values))

    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(("\r\n".join(lines) + "\r\n").encode("ascii"))


def style_header(sheet: Worksheet) -> None:
    for cell in sheet[1]:
        cell.font = Font(bold=True)


def autosize(sheet: Worksheet) -> None:
    for column in sheet.columns:
        letter = get_column_letter(column[0].column)
        width = max(len(str(cell.value)) if cell.value is not None else 0 for cell in column)
        sheet.column_dimensions[letter].width = min(max(width + 2, 12), 42)


def write_sales_workbook(path: Path, rows: list[tuple], formula_cells: dict[str, str]) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sales"
    headers = [
        "Product_Code",
        "SPCODE",
        "Product_Name",
        "Issue_Year",
        "27Q1",
        "27Q2",
        "27Q3",
    ]
    sheet.append(headers)
    for row in rows:
        sheet.append(list(row))
    for coordinate, formula in formula_cells.items():
        sheet[coordinate] = formula
    style_header(sheet)
    autosize(sheet)
    notes = workbook.create_sheet("Notes")
    notes["A1"] = "Synthetic sales workbook for the cross multiplication sample."
    notes["A2"] = "27Q1, 27Q2 and 27Q3 are annualized premium in USD."
    notes["A3"] = "Issue_Year is numeric and is not a projection group."
    notes["A4"] = "27Q3 is present so configuration must select groups explicitly."
    notes["A5"] = "Formula cells store cached results for openpyxl data_only reads."
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def cache_formula_results(path: Path, cached_values: dict[str, float]) -> None:
    """Store numeric cached results beside formula cells so data_only=True can read them."""
    tmp_path = path.with_suffix(".tmp.xlsx")
    with zipfile.ZipFile(path, "r") as source, zipfile.ZipFile(tmp_path, "w") as target:
        for item in source.infolist():
            data = source.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                root = ET.fromstring(data)
                for cell in root.findall("m:sheetData/m:row/m:c", NS):
                    coordinate = cell.get("r")
                    if coordinate not in cached_values:
                        continue
                    value_node = cell.find("m:v", NS)
                    if value_node is None:
                        value_node = ET.SubElement(cell, f"{{{NS['m']}}}v")
                    value_node.text = format_number(cached_values[coordinate]).rstrip("0").rstrip(".")
                    cell.set("t", "n")
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            target.writestr(item, data)
    tmp_path.replace(path)


def write_config_workbook(path: Path) -> None:
    workbook = Workbook()

    runs = workbook.active
    runs.title = "Runs"
    runs.append(
        [
            "Run_ID",
            "Enabled",
            "PRN_Input_Folder",
            "Sales_Workbook",
            "Sales_Sheet",
        ]
    )
    runs.append(
        [
            "SAMPLE_A",
            True,
            "input/SAMPLE_A",
            "sales/sales_SAMPLE_A.xlsx",
            "Sales",
        ]
    )
    runs.append(
        [
            "SAMPLE_B",
            True,
            "input/SAMPLE_B",
            "sales/sales_SAMPLE_B.xlsx",
            "Sales",
        ]
    )
    runs.append(
        [
            "SAMPLE_OFF",
            False,
            "input/SAMPLE_A",
            "sales/sales_SAMPLE_A.xlsx",
            "Sales",
        ]
    )
    style_header(runs)
    autosize(runs)

    groups = workbook.create_sheet("Projection_Groups")
    groups.append(["Run_ID", "Column_Name", "Enabled", "Output_Path"])
    groups.append(["SAMPLE_A", "27Q1", True, "output/27Q1/SAMPLE_A"])
    groups.append(["SAMPLE_A", "27Q2", True, "output/27Q2/SAMPLE_A"])
    groups.append(["SAMPLE_A", "27Q3", False, "output/27Q3/SAMPLE_A"])
    groups.append(["SAMPLE_B", "27Q1", True, "output/27Q1/SAMPLE_B"])
    groups.append(["SAMPLE_OFF", "27Q1", True, "output/27Q1/SAMPLE_OFF"])
    style_header(groups)
    autosize(groups)

    settings = workbook.create_sheet("Settings")
    settings.append(["Setting", "Value"])
    settings.append(["Header_Row", 3])
    settings.append(["First_Data_Row", 5])
    settings.append(["Cache_Root", "cache"])
    settings.append(["Log_Root", "logs"])
    settings.append(["Step", "compile"])
    style_header(settings)
    autosize(settings)

    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def main() -> None:
    input_a = ROOT / "input" / "SAMPLE_A"
    input_b = ROOT / "input" / "SAMPLE_B"

    write_prn(input_a / "C07A2V#1401.PRN", "C07A2V", 680.4, 1213, 0.0015)
    write_prn(input_a / "C07A2V#1402.PRN", "C07A2V", 1250.0, 24, 0.01)
    write_prn(input_a / "D12B9K#1501.PRN", "D12B9K", 540.25, 24, 0.008)
    write_prn(input_a / "F00BAD#1701.PRN", "F00BAD", 300.0, 12, 0.0)
    write_prn(input_b / "C07A2V#1401.PRN", "C07A2V", 680.4, 36, 0.0015)

    sales_a = ROOT / "sales" / "sales_SAMPLE_A.xlsx"
    write_sales_workbook(
        sales_a,
        rows=[
            ("C07A2V", "1401", "Sample endowment", 2024, None, 80000, 10000),
            ("C07A2V", "1402", "Sample term", 2024, 0, 25000, 5000),
            ("D12B9K", "1501", "Sample whole life", 2025, 50000, 45000, 8000),
            ("E99Z1A", "1601", "Sales only, no PRN", 2025, 12000, 9000, 1000),
        ],
        formula_cells={"E2": "=50000+50000"},
    )
    cache_formula_results(sales_a, {"E2": 100000.0})

    sales_b = ROOT / "sales" / "sales_SAMPLE_B.xlsx"
    write_sales_workbook(
        sales_b,
        rows=[
            ("C07A2V", "1401", "Second run, same product", 2024, 25000, 20000, 0),
        ],
        formula_cells={"E2": "=20000+5000"},
    )
    cache_formula_results(sales_b, {"E2": 25000.0})

    write_config_workbook(ROOT / "config" / "config.xlsx")

    for folder in ("cache", "output", "logs"):
        (ROOT / folder).mkdir(parents=True, exist_ok=True)


if __name__ == "__main__":
    main()

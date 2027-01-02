"""Focused tests for the cross multiplication engine."""

from __future__ import annotations

import csv
import json
import shutil
import sys
import tempfile
import time
import unittest
from pathlib import Path

import polars as pl
from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
sys.path.insert(0, str(SRC))

from main import main  # noqa: E402
from processing import (  # noqa: E402
    compile_prn,
    extract_file_key,
    first_row_premium,
    load_manifest,
    load_sales,
    read_prn,
    render_prn,
    scale_prn_data,
    scaling_factor,
    write_manifest,
)
from processing import Settings as ProcessingSettings  # noqa: E402
from utils import format_six  # noqa: E402


def write_prn(path: Path, product: str, premium: float, extra_value: float = 2.0) -> None:
    lines = [
        product,
        '"!"',
        "t,OTHER,ANN_PREM_IF_USD_1,AMOUNT",
        '"*"',
        f"0.000000,{extra_value:.6f},{premium:.6f},10.000000",
        f"1.000000,{extra_value:.6f},{premium:.6f},8.000000",
    ]
    path.write_text("\r\n".join(lines) + "\r\n", encoding="ascii", newline="")


def write_sales(path: Path, rows: list[tuple], groups: list[str] | None = None) -> None:
    groups = groups or ["27Q1", "27Q2"]
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sales"
    sheet.append(["Product_Code", "SPCODE", "Product_Name", *groups])
    for row in rows:
        sheet.append(list(row))
    workbook.save(path)


def write_config(
    path: Path,
    runs: list[tuple],
    groups: list[tuple],
    header_row: int = 3,
    first_data_row: int = 5,
    cache_root: str = "cache",
    log_root: str = "logs",
    step: str | None = "compile",
) -> None:
    workbook = Workbook()
    run_sheet = workbook.active
    run_sheet.title = "Runs"
    run_sheet.append(
        [
            "Run_ID",
            "Enabled",
            "PRN_Input_Folder",
            "Sales_Workbook",
            "Sales_Sheet",
        ]
    )
    for row in runs:
        run_sheet.append(list(row))
    group_sheet = workbook.create_sheet("Projection_Groups")
    group_sheet.append(["Run_ID", "Column_Name", "Enabled", "Output_Path"])
    for row in groups:
        group_sheet.append(list(row))
    settings = workbook.create_sheet("Settings")
    settings.append(["Setting", "Value"])
    settings.append(["Header_Row", header_row])
    settings.append(["First_Data_Row", first_data_row])
    settings.append(["Cache_Root", cache_root])
    settings.append(["Log_Root", log_root])
    if step is not None:
        settings.append(["Step", step])
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def set_config_step(path: Path, step: str) -> None:
    workbook = load_workbook(path)
    sheet = workbook["Settings"]
    for row in sheet.iter_rows(min_row=2):
        if row[0].value == "Step":
            row[1].value = step
            workbook.save(path)
            workbook.close()
            return
    sheet.append(["Step", step])
    workbook.save(path)
    workbook.close()


class EngineTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = Path(tempfile.mkdtemp(prefix="cm_test_"))

    def tearDown(self) -> None:
        shutil.rmtree(self.temp, ignore_errors=True)

    def test_extract_file_key(self) -> None:
        self.assertEqual(extract_file_key("C07A2V#1401.PRN"), ("C07A2V", "1401"))

    def test_read_sample_denominator_by_name(self) -> None:
        sample = ROOT / "samples" / "input" / "SAMPLE_A" / "C07A2V#1401.PRN"
        document = read_prn(sample, 3, 5)
        self.assertEqual(document.columns.index("ANN_PREM_IF_USD_1"), 12)
        self.assertEqual(first_row_premium(document.data), 680.4)
        self.assertEqual(document.leading_lines[0], "C07A2V")
        self.assertEqual(document.leading_lines[1], '"!"')
        self.assertEqual(document.leading_lines[3], '"*"')
        self.assertEqual(document.data.height, 1213)
        self.assertEqual(len(document.columns), 168)
        self.assertTrue(all(dtype == pl.Float64 for dtype in document.data.schema.values()))

    def _write_modified_prn(self, mutator) -> Path:
        path = self.temp / "C07A2V#1401.PRN"
        write_prn(path, "C07A2V", 680.4)
        lines = path.read_text(encoding="ascii").splitlines()
        mutator(lines)
        path.write_text("\r\n".join(lines) + "\r\n", encoding="ascii", newline="")
        return path

    def test_non_numeric_data_cell_fails_parse(self) -> None:
        def mutate(lines: list[str]) -> None:
            cells = lines[4].split(",")
            cells[1] = "TEXT"
            lines[4] = ",".join(cells)

        path = self._write_modified_prn(mutate)
        with self.assertRaisesRegex(ValueError, r"PRN row 5 contains a non-numeric data cell: 'TEXT'"):
            read_prn(path, 3, 5)

    def test_blank_and_non_finite_data_cells_fail_parse(self) -> None:
        def blank(lines: list[str]) -> None:
            cells = lines[4].split(",")
            cells[1] = ""
            lines[4] = ",".join(cells)

        path = self._write_modified_prn(blank)
        with self.assertRaisesRegex(ValueError, r"PRN row 5 contains a blank data cell"):
            read_prn(path, 3, 5)

        def nan_cell(lines: list[str]) -> None:
            cells = lines[5].split(",")
            cells[1] = "nan"
            lines[5] = ",".join(cells)

        path = self._write_modified_prn(nan_cell)
        with self.assertRaisesRegex(ValueError, r"PRN row 6 contains a non-numeric data cell: 'nan'"):
            read_prn(path, 3, 5)

        def inf_cell(lines: list[str]) -> None:
            cells = lines[4].split(",")
            cells[3] = "inf"
            lines[4] = ",".join(cells)

        path = self._write_modified_prn(inf_cell)
        with self.assertRaisesRegex(ValueError, r"PRN row 5 contains a non-numeric data cell: 'inf'"):
            read_prn(path, 3, 5)

    def test_wrong_column_count_fails_parse(self) -> None:
        def mutate(lines: list[str]) -> None:
            lines[4] = lines[4] + ",1.000000"

        path = self._write_modified_prn(mutate)
        with self.assertRaisesRegex(ValueError, r"PRN row 5 has 5 columns; expected 4"):
            read_prn(path, 3, 5)

    def test_space_padded_numeric_cells_are_accepted(self) -> None:
        def mutate(lines: list[str]) -> None:
            cells = lines[4].split(",")
            cells[1] = " 2.0 "
            cells[3] = " 10.000000"
            lines[4] = ",".join(cells)

        path = self._write_modified_prn(mutate)
        document = read_prn(path, 3, 5)
        self.assertEqual(document.data["OTHER"][0], 2.0)
        self.assertEqual(document.data["AMOUNT"][0], 10.0)

    def test_quoted_numeric_cell_fails_parse(self) -> None:
        def mutate(lines: list[str]) -> None:
            cells = lines[4].split(",")
            cells[1] = '"2.0"'
            lines[4] = ",".join(cells)

        path = self._write_modified_prn(mutate)
        with self.assertRaisesRegex(ValueError, r"""PRN row 5 contains a non-numeric data cell: '"2.0"'"""):
            read_prn(path, 3, 5)

    def test_scaling_and_six_decimals(self) -> None:
        path = self.temp / "C07A2V#1401.PRN"
        write_prn(path, "C07A2V", 680.4)
        document = read_prn(path, 3, 5)
        factor = scaling_factor(100000, 680.4)
        scaled = scale_prn_data(document.data, factor)
        self.assertAlmostEqual(scaled["ANN_PREM_IF_USD_1"][0], 100000.0)
        self.assertAlmostEqual(scaled["AMOUNT"][0], 10.0 * factor)
        self.assertAlmostEqual(scaled["t"][1], 1.0 * factor)
        rendered_text = render_prn(document, scaled)
        self.assertTrue(rendered_text.endswith("\r\n"))
        self.assertNotIn("\n", rendered_text.replace("\r\n", ""))
        rendered = rendered_text.splitlines()
        header = rendered[2].split(",")
        first = rendered[4].split(",")
        second = rendered[5].split(",")
        self.assertEqual(first[header.index("ANN_PREM_IF_USD_1")], "100000.000000")
        self.assertEqual(first[header.index("AMOUNT")], f"{10.0 * factor:.6f}")
        self.assertEqual(second[header.index("t")], f"{1.0 * factor:.6f}")

    def test_zero_sales_writes_zeros(self) -> None:
        path = self.temp / "C07A2V#1402.PRN"
        write_prn(path, "C07A2V", 1250.0)
        document = read_prn(path, 3, 5)
        scaled = scale_prn_data(document.data, None)
        for column in scaled.columns:
            self.assertTrue(all(value == 0.0 for value in scaled[column].to_list()))
        rendered_text = render_prn(document, scaled)
        self.assertTrue(rendered_text.endswith("\r\n"))
        rendered = rendered_text.splitlines()
        for line in rendered[4:]:
            self.assertTrue(all(value == "0.000000" for value in line.split(",")))

    def test_render_matches_six_decimal_format(self) -> None:
        path = self.temp / "C07A2V#1401.PRN"
        write_prn(path, "C07A2V", 680.4)
        document = read_prn(path, 3, 5)
        values = pl.DataFrame(
            {
                "t": [0.0, -0.0],
                "OTHER": [1.2345675, 0.0000004],
                "ANN_PREM_IF_USD_1": [680.4, -0.0000005],
                "AMOUNT": [10.0, 1.2345665],
            }
        )
        rendered = render_prn(document, values)
        expected_rows = [
            ",".join(format_six(float(cell)) for cell in row) for row in values.iter_rows()
        ]
        self.assertEqual(
            rendered,
            "\r\n".join(document.leading_lines + expected_rows + document.trailing_lines)
            + "\r\n",
        )
        data_lines = rendered.split("\r\n")[4:6]
        self.assertEqual(data_lines[0].split(",")[0], "0.000000")
        self.assertEqual(data_lines[1].split(",")[0], "-0.000000")
        self.assertEqual(data_lines[0].split(",")[1], "1.234568")
        self.assertEqual(data_lines[0].split(",")[2], "680.400000")
        self.assertEqual(data_lines[1].split(",")[1], "0.000000")
        self.assertEqual(data_lines[1].split(",")[2], "-0.000000")

        sample = ROOT / "samples" / "input" / "SAMPLE_A" / "C07A2V#1401.PRN"
        sample_document = read_prn(sample, 3, 5)
        factor = scaling_factor(100000, 680.4)
        scaled = scale_prn_data(sample_document.data, factor)
        sample_rendered = render_prn(sample_document, scaled)
        sample_expected = [
            ",".join(format_six(float(cell)) for cell in row) for row in scaled.iter_rows()
        ]
        self.assertEqual(
            sample_rendered,
            "\r\n".join(
                sample_document.leading_lines
                + sample_expected
                + sample_document.trailing_lines
            )
            + "\r\n",
        )
        self.assertTrue(sample_rendered.endswith("\r\n"))
        first_sample_row = sample_rendered.split("\r\n")[4].split(",")
        self.assertEqual(len(first_sample_row), 168)
        self.assertEqual(
            first_sample_row[sample_document.columns.index("ANN_PREM_IF_USD_1")],
            "100000.000000",
        )
        unscaled_rendered = render_prn(sample_document, sample_document.data)
        unscaled_first = unscaled_rendered.split("\r\n")[4].split(",")
        self.assertEqual(
            unscaled_first[sample_document.columns.index("ANN_PREM_IF_USD_1")],
            "680.400000",
        )
        self.assertTrue(all(len(value.split(".")[1]) == 6 for value in first_sample_row))

    def test_render_rejects_non_finite_values(self) -> None:
        path = self.temp / "C07A2V#1401.PRN"
        write_prn(path, "C07A2V", 680.4)
        document = read_prn(path, 3, 5)
        bad = document.data.with_columns(pl.lit(float("nan")).alias("AMOUNT"))
        with self.assertRaisesRegex(ValueError, "non-finite output value"):
            render_prn(document, bad)

    def test_trailing_blank_lines_are_preserved(self) -> None:
        path = self.temp / "C07A2V#1401.PRN"
        write_prn(path, "C07A2V", 680.4)
        path.write_text(path.read_text(encoding="ascii") + "\r\n\r\n", encoding="ascii", newline="")
        document = read_prn(path, 3, 5)
        self.assertEqual(document.trailing_lines, ["", ""])
        rendered = render_prn(document, document.data)
        self.assertTrue(rendered.endswith("\r\n\r\n\r\n"))
        self.assertEqual(rendered.split("\r\n")[-3:-1], ["", ""])

    def test_zero_base_premium_fails_positive_sales(self) -> None:
        with self.assertRaises(ValueError):
            scaling_factor(100.0, 0.0)
        self.assertIsNone(scaling_factor(0.0, 0.0))

    def test_compile_skip_and_rebuild(self) -> None:
        source = self.temp / "input" / "C07A2V#1401.PRN"
        source.parent.mkdir()
        write_prn(source, "C07A2V", 680.4)
        settings = ProcessingSettings(
            header_row=3,
            first_data_row=5,
            cache_root=self.temp / "cache",
            log_root=self.temp / "logs",
            step="compile",
        )
        self.assertFalse(compile_prn(source, settings, "RUN1"))
        compiled = pl.read_parquet(settings.cache_root / "RUN1" / "C07A2V#1401.PRN.parquet")
        self.assertTrue(all(dtype == pl.Float64 for dtype in compiled.schema.values()))
        self.assertTrue(compile_prn(source, settings, "RUN1"))

        time.sleep(0.05)
        write_prn(source, "C07A2V", 700.0)
        self.assertFalse(compile_prn(source, settings, "RUN1"))
        self.assertTrue(compile_prn(source, settings, "RUN1"))

        shifted = ProcessingSettings(
            header_row=3,
            first_data_row=6,
            cache_root=self.temp / "cache",
            log_root=self.temp / "logs",
            step="compile",
        )
        self.assertFalse(compile_prn(source, shifted, "RUN1"))

    def test_compile_rebuilds_old_string_cache(self) -> None:
        source = self.temp / "input" / "C07A2V#1401.PRN"
        source.parent.mkdir()
        write_prn(source, "C07A2V", 680.4)
        settings = ProcessingSettings(
            header_row=3,
            first_data_row=5,
            cache_root=self.temp / "cache",
            log_root=self.temp / "logs",
            step="compile",
        )
        self.assertFalse(compile_prn(source, settings, "RUN1"))
        parquet_path = settings.cache_root / "RUN1" / "C07A2V#1401.PRN.parquet"
        manifest_path = settings.cache_root / "RUN1" / "manifest.json"
        string_frame = pl.DataFrame(
            {
                "t": ["0.000000", "1.000000"],
                "OTHER": ["2.000000", "2.000000"],
                "ANN_PREM_IF_USD_1": ["680.400000", "680.400000"],
                "AMOUNT": ["10.000000", "8.000000"],
            }
        )
        string_frame.write_parquet(parquet_path)
        manifest = load_manifest(manifest_path)
        entry = next(iter(manifest["files"].values()))
        entry.pop("cache_format", None)
        write_manifest(manifest_path, manifest)

        self.assertFalse(compile_prn(source, settings, "RUN1"))
        rebuilt = pl.read_parquet(parquet_path)
        self.assertTrue(all(dtype == pl.Float64 for dtype in rebuilt.schema.values()))
        rebuilt_manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        rebuilt_entry = next(iter(rebuilt_manifest["files"].values()))
        self.assertEqual(rebuilt_entry["cache_format"], 2)

    def test_scale_rejects_non_numeric_parquet(self) -> None:
        input_a = self.temp / "input"
        input_a.mkdir()
        write_prn(input_a / "C07A2V#1401.PRN", "C07A2V", 680.4)
        write_sales(self.temp / "sales.xlsx", [("C07A2V", "1401", "A", 100000, 80000)])
        config = self.temp / "config.xlsx"
        write_config(
            config,
            runs=[
                (
                    "RUN_A",
                    True,
                    str(input_a),
                    str(self.temp / "sales.xlsx"),
                    "Sales",
                )
            ],
            groups=[("RUN_A", "27Q1", True, str(self.temp / "output"))],
            cache_root=str(self.temp / "cache"),
            log_root=str(self.temp / "logs"),
            step="compile",
        )
        self.assertEqual(main([str(config)]), 0)
        parquet_path = self.temp / "cache" / "RUN_A" / "C07A2V#1401.PRN.parquet"
        pl.DataFrame(
            {
                "t": ["0.000000", "1.000000"],
                "OTHER": ["2.000000", "2.000000"],
                "ANN_PREM_IF_USD_1": ["680.400000", "680.400000"],
                "AMOUNT": ["10.000000", "8.000000"],
            }
        ).write_parquet(parquet_path)
        set_config_step(config, "scale")
        self.assertEqual(main([str(config)]), 1)
        self.assertFalse((self.temp / "output" / "C07A2V#1401.PRN").exists())

    def test_sales_reads_cached_formula_result(self) -> None:
        sales = load_sales(
            ROOT / "samples" / "sales" / "sales_SAMPLE_A.xlsx",
            "Sales",
            ["27Q1", "27Q2"],
        )
        self.assertEqual(sales[("C07A2V", "1401")]["27Q1"], 100000.0)

    def test_sales_rejects_duplicates_and_negative(self) -> None:
        sales_path = self.temp / "sales.xlsx"
        write_sales(
            sales_path,
            [
                ("C07A2V", "1401", "A", 100, 200),
                ("C07A2V", "1401", "B", 100, 200),
            ],
        )
        with self.assertRaises(ValueError):
            load_sales(sales_path, "Sales", ["27Q1", "27Q2"])

        write_sales(sales_path, [("C07A2V", "1401", "A", -1, 200)])
        with self.assertRaises(ValueError):
            load_sales(sales_path, "Sales", ["27Q1", "27Q2"])

    def _prepare_run_tree(self) -> Path:
        input_a = self.temp / "input" / "A"
        input_b = self.temp / "input" / "B"
        input_a.mkdir(parents=True)
        input_b.mkdir(parents=True)
        write_prn(input_a / "C07A2V#1401.PRN", "C07A2V", 680.4)
        write_prn(input_a / "C07A2V#1402.PRN", "C07A2V", 1250.0)
        write_prn(input_a / "F00BAD#1701.PRN", "F00BAD", 300.0)
        write_prn(input_b / "D12B9K#1501.PRN", "D12B9K", 540.25, extra_value=3.0)
        write_sales(
            self.temp / "sales_a.xlsx",
            [
                ("C07A2V", "1401", "A", 100000, 80000),
                ("C07A2V", "1402", "B", 0, 25000),
                ("E99Z1A", "1601", "Sales only", 12000, 9000),
            ],
        )
        write_sales(
            self.temp / "sales_b.xlsx",
            [("D12B9K", "1501", "C", 50000, 45000)],
        )
        config = self.temp / "config" / "config.xlsx"
        write_config(
            config,
            runs=[
                ("RUN_A", True, str(input_a), str(self.temp / "sales_a.xlsx"), "Sales"),
                ("RUN_B", True, str(input_b), str(self.temp / "sales_b.xlsx"), "Sales"),
            ],
            groups=[
                ("RUN_A", "27Q1", True, str(self.temp / "output" / "27Q1" / "RUN_A")),
                ("RUN_A", "27Q2", True, str(self.temp / "output" / "27Q2" / "RUN_A")),
                ("RUN_B", "27Q1", True, str(self.temp / "output" / "27Q1" / "RUN_B")),
            ],
            cache_root=str(self.temp / "cache"),
            log_root=str(self.temp / "logs"),
            step="compile",
        )
        return config

    def test_error_continuation_and_multi_run_isolation(self) -> None:
        config = self._prepare_run_tree()
        self.assertEqual(main([str(config)]), 0)

        set_config_step(config, "scale")
        exit_code = main([str(config)])
        self.assertEqual(exit_code, 1)

        out_a_q1 = self.temp / "output" / "27Q1" / "RUN_A" / "C07A2V#1401.PRN"
        out_a_q2 = self.temp / "output" / "27Q2" / "RUN_A" / "C07A2V#1401.PRN"
        out_a_zero = self.temp / "output" / "27Q1" / "RUN_A" / "C07A2V#1402.PRN"
        out_b = self.temp / "output" / "27Q1" / "RUN_B" / "D12B9K#1501.PRN"
        missing = self.temp / "output" / "27Q1" / "RUN_A" / "F00BAD#1701.PRN"
        self.assertTrue(out_a_q1.is_file())
        self.assertTrue(out_a_q2.is_file())
        self.assertTrue(out_a_zero.is_file())
        self.assertTrue(out_b.is_file())
        self.assertFalse(missing.exists())
        self.assertFalse((self.temp / "output" / "RUN_A" / "27Q1").exists())

        lines = out_a_q1.read_text(encoding="utf-8").splitlines()
        header = lines[2].split(",")
        first = lines[4].split(",")
        self.assertEqual(first[header.index("ANN_PREM_IF_USD_1")], "100000.000000")
        self.assertEqual(lines[0], "C07A2V")
        self.assertEqual(lines[1], '"!"')
        self.assertEqual(lines[3], '"*"')

        zero_lines = out_a_zero.read_text(encoding="utf-8").splitlines()
        zero_first = zero_lines[4].split(",")
        self.assertTrue(all(value == "0.000000" for value in zero_first))

        reports = list((self.temp / "logs").glob("scale_*.csv"))
        self.assertEqual(len(reports), 1)
        with reports[0].open(encoding="utf-8", newline="") as handle:
            rows = list(csv.DictReader(handle))
        statuses = {row["status"] for row in rows}
        self.assertIn("ERROR", statuses)
        self.assertIn("WARNING", statuses)
        self.assertIn("OK", statuses)
        run_ids = {row["Run_ID"] for row in rows if row["status"] == "OK"}
        self.assertEqual(run_ids, {"RUN_A", "RUN_B"})

    def test_warning_only_exit_code_zero(self) -> None:
        input_a = self.temp / "input"
        input_a.mkdir()
        write_prn(input_a / "C07A2V#1401.PRN", "C07A2V", 680.4)
        write_sales(
            self.temp / "sales.xlsx",
            [
                ("C07A2V", "1401", "A", 100000, 80000),
                ("E99Z1A", "1601", "Sales only", 12000, 9000),
            ],
        )
        config = self.temp / "config.xlsx"
        write_config(
            config,
            runs=[
                (
                    "RUN_A",
                    True,
                    str(input_a),
                    str(self.temp / "sales.xlsx"),
                    "Sales",
                )
            ],
            groups=[("RUN_A", "27Q1", True, str(self.temp / "output"))],
            cache_root=str(self.temp / "cache"),
            log_root=str(self.temp / "logs"),
            step="compile",
        )
        self.assertEqual(main([str(config)]), 0)
        set_config_step(config, "scale")
        self.assertEqual(main([str(config)]), 0)

    def test_scale_fails_without_compile(self) -> None:
        input_a = self.temp / "input"
        input_a.mkdir()
        write_prn(input_a / "C07A2V#1401.PRN", "C07A2V", 680.4)
        write_sales(self.temp / "sales.xlsx", [("C07A2V", "1401", "A", 100000, 80000)])
        config = self.temp / "config.xlsx"
        write_config(
            config,
            runs=[
                (
                    "RUN_A",
                    True,
                    str(input_a),
                    str(self.temp / "sales.xlsx"),
                    "Sales",
                )
            ],
            groups=[("RUN_A", "27Q1", True, str(self.temp / "output"))],
            cache_root=str(self.temp / "cache"),
            log_root=str(self.temp / "logs"),
            step="scale",
        )
        self.assertEqual(main([str(config)]), 1)
        self.assertFalse((self.temp / "output" / "C07A2V#1401.PRN").exists())

    def test_scale_succeeds_after_prn_files_are_deleted(self) -> None:
        input_a = self.temp / "input"
        input_a.mkdir()
        source = input_a / "C07A2V#1401.PRN"
        write_prn(source, "C07A2V", 680.4)
        write_sales(self.temp / "sales.xlsx", [("C07A2V", "1401", "A", 100000, 80000)])
        config = self.temp / "config.xlsx"
        write_config(
            config,
            runs=[
                (
                    "RUN_A",
                    True,
                    str(input_a),
                    str(self.temp / "sales.xlsx"),
                    "Sales",
                )
            ],
            groups=[("RUN_A", "27Q1", True, str(self.temp / "output"))],
            cache_root=str(self.temp / "cache"),
            log_root=str(self.temp / "logs"),
            step="compile",
        )
        self.assertEqual(main([str(config)]), 0)
        source.unlink()
        input_a.rmdir()
        set_config_step(config, "scale")
        self.assertEqual(main([str(config)]), 0)
        output = self.temp / "output" / "C07A2V#1401.PRN"
        self.assertTrue(output.is_file())
        lines = output.read_text(encoding="utf-8").splitlines()
        header = lines[2].split(",")
        first = lines[4].split(",")
        self.assertEqual(first[header.index("ANN_PREM_IF_USD_1")], "100000.000000")

    def test_missing_or_invalid_step_fails(self) -> None:
        config = self.temp / "config.xlsx"
        write_config(
            config,
            runs=[
                (
                    "RUN_A",
                    True,
                    str(self.temp / "input"),
                    str(self.temp / "sales.xlsx"),
                    "Sales",
                )
            ],
            groups=[("RUN_A", "27Q1", True, str(self.temp / "output"))],
            cache_root=str(self.temp / "cache"),
            log_root=str(self.temp / "logs"),
            step=None,
        )
        self.assertEqual(main([str(config)]), 1)

        write_config(
            config,
            runs=[
                (
                    "RUN_A",
                    True,
                    str(self.temp / "input"),
                    str(self.temp / "sales.xlsx"),
                    "Sales",
                )
            ],
            groups=[("RUN_A", "27Q1", True, str(self.temp / "output"))],
            cache_root=str(self.temp / "cache"),
            log_root=str(self.temp / "logs"),
            step="both",
        )
        self.assertEqual(main([str(config)]), 1)

    def test_group_output_paths_are_independent(self) -> None:
        input_a = self.temp / "input" / "A"
        input_b = self.temp / "input" / "B"
        input_a.mkdir(parents=True)
        input_b.mkdir(parents=True)
        write_prn(input_a / "C07A2V#1401.PRN", "C07A2V", 680.4)
        write_prn(input_b / "D12B9K#1501.PRN", "D12B9K", 540.25)
        write_sales(
            self.temp / "sales_a.xlsx",
            [("C07A2V", "1401", "A", 100000, 80000)],
        )
        write_sales(
            self.temp / "sales_b.xlsx",
            [("D12B9K", "1501", "C", 50000, 45000)],
        )
        config = self.temp / "config.xlsx"
        write_config(
            config,
            runs=[
                ("RUN_A", True, str(input_a), str(self.temp / "sales_a.xlsx"), "Sales"),
                ("RUN_B", True, str(input_b), str(self.temp / "sales_b.xlsx"), "Sales"),
            ],
            groups=[
                ("RUN_A", "27Q1", True, str(self.temp / "output" / "27Q1" / "RUN_A")),
                ("RUN_A", "27Q2", True, str(self.temp / "output" / "27Q2" / "RUN_A")),
                ("RUN_B", "27Q1", True, str(self.temp / "output" / "27Q1" / "RUN_B")),
            ],
            cache_root=str(self.temp / "cache"),
            log_root=str(self.temp / "logs"),
            step="compile",
        )
        self.assertEqual(main([str(config)]), 0)
        set_config_step(config, "scale")
        self.assertEqual(main([str(config)]), 0)
        self.assertTrue(
            (self.temp / "output" / "27Q1" / "RUN_A" / "C07A2V#1401.PRN").is_file()
        )
        self.assertTrue(
            (self.temp / "output" / "27Q2" / "RUN_A" / "C07A2V#1401.PRN").is_file()
        )
        self.assertTrue(
            (self.temp / "output" / "27Q1" / "RUN_B" / "D12B9K#1501.PRN").is_file()
        )
        self.assertFalse(
            (self.temp / "output" / "27Q1" / "RUN_A" / "27Q1").exists()
        )


if __name__ == "__main__":
    unittest.main()

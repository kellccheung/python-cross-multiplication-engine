"""PRN parsing, Excel loading, scaling, compiled Parquet store, and output writing."""

from __future__ import annotations

import io
import json
import math
import os
from dataclasses import dataclass, field
from pathlib import Path

import polars as pl
from openpyxl import load_workbook

from utils import (
    normalize_product_code,
    normalize_spcode,
    parse_enabled,
    parse_finite_number,
    resolve_path,
)

PREMIUM_COLUMN = "ANN_PREM_IF_USD_1"
REQUIRED_RUN_COLUMNS = [
    "Run_ID",
    "Enabled",
    "PRN_Input_Folder",
    "Sales_Workbook",
    "Sales_Sheet",
]
REQUIRED_GROUP_COLUMNS = ["Run_ID", "Column_Name", "Enabled", "Output_Path"]
REQUIRED_SALES_COLUMNS = ["Product_Code", "SPCODE"]

VALID_STEPS = {"compile", "scale"}
CACHE_FORMAT = 2


@dataclass
class Settings:
    header_row: int = 3
    first_data_row: int = 5
    cache_root: Path = field(default_factory=lambda: Path("cache"))
    log_root: Path = field(default_factory=lambda: Path("logs"))
    step: str = "compile"


@dataclass
class ProjectionGroup:
    column_name: str
    output_path: Path


@dataclass
class RunConfig:
    run_id: str
    enabled: bool
    prn_input_folder: Path
    sales_workbook: Path
    sales_sheet: str
    groups: list[ProjectionGroup]


@dataclass
class PrnDocument:
    source_path: Path
    leading_lines: list[str]
    columns: list[str]
    data: pl.DataFrame
    trailing_lines: list[str]


@dataclass
class CompiledFile:
    filename: str
    source_path: Path
    parquet_path: Path
    structure_path: Path


def extract_file_key(filename: str) -> tuple[str, str]:
    name = Path(filename).name
    if len(name) < 6:
        raise ValueError(f"Filename is shorter than six characters: {name}")
    product_code = name[:6]
    hash_at = name.find("#")
    if hash_at < 0:
        raise ValueError(f"Filename has no '#': {name}")
    spcode = name[hash_at + 1 : hash_at + 5]
    if len(spcode) != 4 or not spcode.isdigit():
        raise ValueError(f"Filename SPCODE is not four digits after '#': {name}")
    return product_code, spcode


def read_text_lines(path: Path) -> list[str]:
    raw = path.read_bytes()
    for encoding in ("utf-8-sig", "cp1252"):
        try:
            text = raw.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise ValueError(f"Unable to decode PRN file: {path}")
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    lines = text.split("\n")
    if lines and lines[-1] == "":
        lines = lines[:-1]
    return lines


def parse_header_columns(header_line: str) -> list[str]:
    columns = [part.strip() for part in header_line.split(",")]
    if not columns or any(name == "" for name in columns):
        raise ValueError("Header row contains a blank column name")
    if len(columns) != len(set(columns)):
        raise ValueError("Header row contains duplicate column names")
    if PREMIUM_COLUMN not in columns:
        raise ValueError(f"Header row does not contain {PREMIUM_COLUMN}")
    return columns


def _frame_has_invalid_numbers(data: pl.DataFrame) -> bool:
    if data.null_count().sum_horizontal().item():
        return True
    if data.height == 0 or data.width == 0:
        return False
    return not all(data.select(pl.all().is_finite().all()).row(0))


def _read_float64_csv(text: str, columns: list[str]) -> pl.DataFrame:
    return pl.read_csv(
        io.StringIO(text),
        has_header=False,
        new_columns=columns,
        schema={column: pl.Float64 for column in columns},
        quote_char=None,
    )


def _try_parse_float64_block(text: str, columns: list[str]) -> pl.DataFrame | None:
    try:
        data = _read_float64_csv(text, columns)
    except Exception:
        return None
    if _frame_has_invalid_numbers(data):
        return None
    return data


def _parse_prn_data_rows_python(
    split_rows: list[list[str]], columns: list[str], first_data_row: int
) -> pl.DataFrame:
    parsed_rows: list[list[float]] = []
    for offset, cells in enumerate(split_rows, start=first_data_row):
        parsed_row: list[float] = []
        for cell in cells:
            try:
                parsed_row.append(parse_finite_number(cell))
            except (TypeError, ValueError) as exc:
                if cell.strip() == "":
                    raise ValueError(f"PRN row {offset} contains a blank data cell") from exc
                raise ValueError(
                    f"PRN row {offset} contains a non-numeric data cell: {cell!r}"
                ) from exc
        parsed_rows.append(parsed_row)
    return pl.DataFrame(
        parsed_rows,
        schema={column: pl.Float64 for column in columns},
        orient="row",
    )


def _parse_prn_data_rows(
    data_lines: list[str], columns: list[str], first_data_row: int
) -> pl.DataFrame:
    expected = len(columns)
    split_rows: list[list[str]] = []
    for offset, line in enumerate(data_lines, start=first_data_row):
        cells = line.split(",")
        if len(cells) != expected:
            raise ValueError(
                f"PRN row {offset} has {len(cells)} columns; expected {expected}"
            )
        split_rows.append(cells)

    parsed = _try_parse_float64_block("\n".join(data_lines), columns)
    if parsed is not None:
        return parsed

    stripped_text = "\n".join(
        ",".join(cell.strip() for cell in cells) for cells in split_rows
    )
    parsed = _try_parse_float64_block(stripped_text, columns)
    if parsed is not None:
        return parsed

    return _parse_prn_data_rows_python(split_rows, columns, first_data_row)


def read_prn(path: Path, header_row: int, first_data_row: int) -> PrnDocument:
    if header_row < 1 or first_data_row <= header_row:
        raise ValueError("Header_Row and First_Data_Row are invalid")
    lines = read_text_lines(path)
    if len(lines) < first_data_row:
        raise ValueError(f"PRN file has no data row {first_data_row}: {path.name}")
    header_line = lines[header_row - 1]
    columns = parse_header_columns(header_line)
    leading_lines = lines[: first_data_row - 1]
    data_lines = lines[first_data_row - 1 :]
    trailing_lines: list[str] = []
    while data_lines and data_lines[-1].strip() == "":
        trailing_lines.insert(0, data_lines.pop())
    if not data_lines:
        raise ValueError(f"PRN file has no data rows: {path.name}")

    data = _parse_prn_data_rows(data_lines, columns, first_data_row)
    premium = first_row_premium(data)
    if premium is None:
        raise ValueError(f"First data row {PREMIUM_COLUMN} is not a finite number")
    return PrnDocument(
        source_path=path,
        leading_lines=leading_lines,
        columns=columns,
        data=data,
        trailing_lines=trailing_lines,
    )


def first_row_premium(data: pl.DataFrame) -> float | None:
    if data.height == 0 or PREMIUM_COLUMN not in data.columns:
        return None
    try:
        return parse_finite_number(data[PREMIUM_COLUMN][0])
    except (TypeError, ValueError):
        return None


def require_float64_columns(data: pl.DataFrame) -> None:
    non_numeric = [
        name for name, dtype in data.schema.items() if dtype != pl.Float64
    ]
    if non_numeric:
        raise ValueError(
            "Compiled PRN data must use Float64 columns; rerun compile. "
            f"Non-numeric columns: {', '.join(non_numeric)}"
        )


def scale_prn_data(data: pl.DataFrame, factor: float | None) -> pl.DataFrame:
    if factor is None:
        return data * 0.0
    if not math.isfinite(factor):
        raise ValueError("Scaling factor is missing or non-finite")
    return data * float(factor)


def render_prn(document: PrnDocument, data: pl.DataFrame) -> str:
    numeric = (
        data
        if all(dtype == pl.Float64 for dtype in data.schema.values())
        else data.cast(pl.Float64)
    )
    if numeric.height and _frame_has_invalid_numbers(numeric):
        raise ValueError("non-finite output value")
    buffer = io.StringIO()
    numeric.write_csv(
        buffer,
        include_header=False,
        line_terminator="\r\n",
        float_precision=6,
    )
    data_lines = buffer.getvalue().split("\r\n")
    if data_lines and data_lines[-1] == "":
        data_lines.pop()
    lines = list(document.leading_lines)
    lines.extend(data_lines)
    lines.extend(document.trailing_lines)
    return "\r\n".join(lines) + "\r\n"


def write_output_atomic(destination: Path, content: str) -> None:
    destination.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = destination.with_name(destination.name + ".tmp")
    with tmp_path.open("w", encoding="utf-8", newline="") as handle:
        handle.write(content)
        handle.flush()
        os.fsync(handle.fileno())
    os.replace(tmp_path, destination)


def list_prn_files(folder: Path) -> list[Path]:
    if not folder.is_dir():
        raise ValueError(f"PRN input folder does not exist: {folder}")
    files = [
        path
        for path in folder.iterdir()
        if path.is_file() and path.suffix.lower() == ".prn"
    ]
    return sorted(files, key=lambda path: path.name.lower())


def _sheet_rows(workbook_path: Path, sheet_name: str) -> list[list[object]]:
    workbook = load_workbook(workbook_path, data_only=True, read_only=True)
    try:
        if sheet_name not in workbook.sheetnames:
            raise ValueError(f"Worksheet {sheet_name!r} not found in {workbook_path}")
        sheet = workbook[sheet_name]
        rows: list[list[object]] = []
        for row in sheet.iter_rows(values_only=True):
            rows.append(list(row))
        return rows
    finally:
        workbook.close()


def _header_index(header: list[object], required: list[str], sheet_name: str) -> dict[str, int]:
    names = ["" if cell is None else str(cell).strip() for cell in header]
    index = {name: idx for idx, name in enumerate(names) if name}
    missing = [name for name in required if name not in index]
    if missing:
        raise ValueError(f"{sheet_name} is missing columns: {', '.join(missing)}")
    return index


def load_settings(config_path: Path, root: Path) -> Settings:
    rows = _sheet_rows(config_path, "Settings")
    if not rows:
        raise ValueError("Settings sheet is empty")
    values: dict[str, object] = {}
    start = 1 if rows[0] and str(rows[0][0]).strip() == "Setting" else 0
    for row in rows[start:]:
        if not row or row[0] is None or str(row[0]).strip() == "":
            continue
        key = str(row[0]).strip()
        values[key] = row[1] if len(row) > 1 else None
    try:
        header_row = int(values.get("Header_Row", 3))
        first_data_row = int(values.get("First_Data_Row", 5))
    except (TypeError, ValueError) as exc:
        raise ValueError("Header_Row and First_Data_Row must be integers") from exc
    if header_row < 1 or first_data_row <= header_row:
        raise ValueError("Header_Row and First_Data_Row are invalid")
    cache_root = resolve_path(str(values.get("Cache_Root") or "cache"), root)
    log_root = resolve_path(str(values.get("Log_Root") or "logs"), root)
    return Settings(
        header_row=header_row,
        first_data_row=first_data_row,
        cache_root=cache_root,
        log_root=log_root,
        step=parse_step(values.get("Step")),
    )


def parse_step(value: object) -> str:
    if value is None or str(value).strip() == "":
        raise ValueError("Step is required and must be compile or scale")
    step = str(value).strip().lower()
    if step not in VALID_STEPS:
        raise ValueError(f"Step must be compile or scale: {value!r}")
    return step


def load_run_configs(config_path: Path, root: Path) -> list[RunConfig]:
    run_rows = _sheet_rows(config_path, "Runs")
    group_rows = _sheet_rows(config_path, "Projection_Groups")
    if not run_rows or not group_rows:
        raise ValueError("Runs and Projection_Groups sheets must contain a header row")
    run_index = _header_index(run_rows[0], REQUIRED_RUN_COLUMNS, "Runs")
    group_index = _header_index(group_rows[0], REQUIRED_GROUP_COLUMNS, "Projection_Groups")

    groups_by_run: dict[str, list[ProjectionGroup]] = {}
    seen_groups: set[tuple[str, str]] = set()
    seen_output_paths: dict[Path, tuple[str, str]] = {}
    for row in group_rows[1:]:
        if not row or all(cell is None or str(cell).strip() == "" for cell in row):
            continue
        run_id = str(row[group_index["Run_ID"]]).strip()
        column_name = str(row[group_index["Column_Name"]]).strip()
        if not run_id or not column_name:
            raise ValueError("Projection_Groups contains a blank Run_ID or Column_Name")
        enabled = parse_enabled(row[group_index["Enabled"]])
        key = (run_id, column_name)
        if key in seen_groups:
            raise ValueError(f"Duplicate projection group {column_name} for run {run_id}")
        seen_groups.add(key)
        if not enabled:
            continue
        raw_path = (
            row[group_index["Output_Path"]]
            if group_index["Output_Path"] < len(row)
            else None
        )
        if raw_path is None or str(raw_path).strip() == "":
            raise ValueError(
                f"Projection_Groups Output_Path is blank for enabled group {column_name} of run {run_id}"
            )
        output_path = resolve_path(raw_path, root)
        previous = seen_output_paths.get(output_path)
        if previous is not None:
            raise ValueError(
                "Enabled projection groups share Output_Path "
                f"{output_path}: {previous[0]} {previous[1]} and {run_id} {column_name}"
            )
        seen_output_paths[output_path] = key
        groups_by_run.setdefault(run_id, []).append(
            ProjectionGroup(column_name=column_name, output_path=output_path)
        )

    runs: list[RunConfig] = []
    seen_ids: set[str] = set()
    for row in run_rows[1:]:
        if not row or all(cell is None or str(cell).strip() == "" for cell in row):
            continue
        run_id = str(row[run_index["Run_ID"]]).strip()
        if not run_id:
            raise ValueError("Runs contains a blank Run_ID")
        if run_id in seen_ids:
            raise ValueError(f"Duplicate Run_ID: {run_id}")
        seen_ids.add(run_id)
        enabled = parse_enabled(row[run_index["Enabled"]])
        runs.append(
            RunConfig(
                run_id=run_id,
                enabled=enabled,
                prn_input_folder=resolve_path(row[run_index["PRN_Input_Folder"]], root),
                sales_workbook=resolve_path(row[run_index["Sales_Workbook"]], root),
                sales_sheet=str(row[run_index["Sales_Sheet"]]).strip(),
                groups=groups_by_run.get(run_id, []),
            )
        )
    unknown = sorted(set(groups_by_run) - seen_ids)
    if unknown:
        raise ValueError(
            "Projection_Groups refers to unknown Run_ID values: " + ", ".join(unknown)
        )
    return runs


def load_sales(
    workbook_path: Path, sheet_name: str, groups: list[str]
) -> dict[tuple[str, str], dict[str, float]]:
    if workbook_path.suffix.lower() != ".xlsx":
        raise ValueError(f"Sales workbook must be .xlsx: {workbook_path}")
    if not workbook_path.is_file():
        raise ValueError(f"Sales workbook does not exist: {workbook_path}")
    rows = _sheet_rows(workbook_path, sheet_name)
    if not rows:
        raise ValueError(f"Sales sheet {sheet_name!r} is empty")
    index = _header_index(rows[0], REQUIRED_SALES_COLUMNS + groups, sheet_name)
    records: dict[tuple[str, str], dict[str, float]] = {}
    for row_number, row in enumerate(rows[1:], start=2):
        if not row or all(cell is None or str(cell).strip() == "" for cell in row):
            continue
        product = normalize_product_code(row[index["Product_Code"]])
        spcode = normalize_spcode(row[index["SPCODE"]])
        key = (product, spcode)
        if key in records:
            raise ValueError(
                f"Duplicate sales key {product}#{spcode} on {sheet_name} row {row_number}"
            )
        amounts: dict[str, float] = {}
        for group in groups:
            raw = row[index[group]] if index[group] < len(row) else None
            try:
                amount = parse_finite_number(raw)
            except (TypeError, ValueError) as exc:
                raise ValueError(
                    f"Invalid sales amount for {product}#{spcode} group {group}: {raw!r}"
                ) from exc
            if amount < 0:
                raise ValueError(
                    f"Negative sales amount for {product}#{spcode} group {group}: {amount}"
                )
            amounts[group] = amount
        records[key] = amounts
    return records


def cache_paths(cache_root: Path, run_id: str, filename: str) -> tuple[Path, Path, Path]:
    run_cache = cache_root / run_id
    parquet_path = run_cache / f"{filename}.parquet"
    structure_path = run_cache / f"{filename}.structure.json"
    manifest_path = run_cache / "manifest.json"
    return parquet_path, structure_path, manifest_path


def load_manifest(manifest_path: Path) -> dict:
    if not manifest_path.is_file():
        return {"files": {}}
    with manifest_path.open("r", encoding="utf-8") as handle:
        payload = json.load(handle)
    if not isinstance(payload, dict) or "files" not in payload:
        return {"files": {}}
    return payload


def write_manifest(manifest_path: Path, payload: dict) -> None:
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = manifest_path.with_suffix(".json.tmp")
    with tmp_path.open("w", encoding="utf-8") as handle:
        json.dump(payload, handle, indent=2)
        handle.write("\n")
    os.replace(tmp_path, manifest_path)


def cache_is_current(
    entry: dict | None,
    path: Path,
    header_row: int,
    first_data_row: int,
    parquet_path: Path,
    structure_path: Path,
) -> bool:
    if not entry or entry.get("status") != "ok":
        return False
    stat = path.stat()
    return (
        entry.get("size") == stat.st_size
        and entry.get("mtime_ns") == stat.st_mtime_ns
        and entry.get("header_row") == header_row
        and entry.get("first_data_row") == first_data_row
        and entry.get("cache_format") == CACHE_FORMAT
        and parquet_path.is_file()
        and structure_path.is_file()
    )


def write_cache(document: PrnDocument, parquet_path: Path, structure_path: Path) -> None:
    parquet_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_parquet = parquet_path.with_suffix(".parquet.tmp")
    tmp_structure = structure_path.with_suffix(".json.tmp")
    document.data.write_parquet(tmp_parquet)
    header_line = next(
        line
        for line in document.leading_lines
        if [part.strip() for part in line.split(",")] == document.columns
    )
    structure = {
        "leading_lines": document.leading_lines,
        "header_line": header_line,
        "columns": document.columns,
        "trailing_lines": document.trailing_lines,
        "source_name": document.source_path.name,
    }
    with tmp_structure.open("w", encoding="utf-8") as handle:
        json.dump(structure, handle, indent=2)
        handle.write("\n")
    os.replace(tmp_parquet, parquet_path)
    os.replace(tmp_structure, structure_path)


def compile_prn(path: Path, settings: Settings, run_id: str) -> bool:
    parquet_path, structure_path, manifest_path = cache_paths(
        settings.cache_root, run_id, path.name
    )
    manifest = load_manifest(manifest_path)
    entry = manifest.get("files", {}).get(str(path))
    if cache_is_current(
        entry,
        path,
        settings.header_row,
        settings.first_data_row,
        parquet_path,
        structure_path,
    ):
        return True

    document = read_prn(path, settings.header_row, settings.first_data_row)
    write_cache(document, parquet_path, structure_path)
    stat = path.stat()
    manifest.setdefault("files", {})[str(path)] = {
        "source_path": str(path),
        "filename": path.name,
        "size": stat.st_size,
        "mtime_ns": stat.st_mtime_ns,
        "header_row": settings.header_row,
        "first_data_row": settings.first_data_row,
        "cache_format": CACHE_FORMAT,
        "parquet": str(parquet_path),
        "structure": str(structure_path),
        "status": "ok",
    }
    write_manifest(manifest_path, manifest)
    return False


def load_compiled_prn(compiled: CompiledFile) -> PrnDocument:
    if not compiled.parquet_path.is_file() or not compiled.structure_path.is_file():
        raise ValueError(f"Compiled files are missing for {compiled.filename}")
    with compiled.structure_path.open("r", encoding="utf-8") as handle:
        structure = json.load(handle)
    data = pl.read_parquet(compiled.parquet_path)
    require_float64_columns(data)
    return PrnDocument(
        source_path=compiled.source_path,
        leading_lines=list(structure["leading_lines"]),
        columns=list(structure["columns"]),
        data=data,
        trailing_lines=list(structure["trailing_lines"]),
    )


def list_compiled_files(cache_root: Path, run_id: str) -> list[CompiledFile]:
    manifest_path = cache_root / run_id / "manifest.json"
    if not manifest_path.is_file():
        raise ValueError(f"Compiled manifest does not exist: {manifest_path}")
    manifest = load_manifest(manifest_path)
    compiled_files: list[CompiledFile] = []
    for key, entry in manifest.get("files", {}).items():
        if not isinstance(entry, dict) or entry.get("status") != "ok":
            continue
        source_path = Path(str(entry.get("source_path") or key))
        filename = str(entry.get("filename") or source_path.name)
        parquet_path = Path(str(entry.get("parquet") or ""))
        structure_path = Path(str(entry.get("structure") or ""))
        compiled_files.append(
            CompiledFile(
                filename=filename,
                source_path=source_path,
                parquet_path=parquet_path,
                structure_path=structure_path,
            )
        )
    if not compiled_files:
        raise ValueError(f"No compiled PRN files found for run {run_id}")
    return sorted(compiled_files, key=lambda item: item.filename.lower())


def scaling_factor(target_sales: float, base_premium: float) -> float | None:
    if target_sales == 0:
        return None
    if base_premium == 0:
        raise ValueError("Base premium is zero and target sales is positive")
    factor = target_sales / base_premium
    if not math.isfinite(factor):
        raise ValueError("Scaling factor is non-finite")
    return factor

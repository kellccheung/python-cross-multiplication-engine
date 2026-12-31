"""Cross multiplication engine entry point."""

from __future__ import annotations

import csv
import sys
from datetime import datetime
from pathlib import Path

from processing import (
    compile_prn,
    extract_file_key,
    first_row_premium,
    list_compiled_files,
    list_prn_files,
    load_compiled_prn,
    load_run_configs,
    load_sales,
    load_settings,
    render_prn,
    scale_prn_data,
    scaling_factor,
    write_output_atomic,
)
from utils import PROGRAM_ROOT, resolve_path

COMPILE_REPORT_COLUMNS = [
    "Run_ID",
    "filename",
    "status",
    "error_message",
]
SCALE_REPORT_COLUMNS = [
    "Run_ID",
    "filename",
    "projection_group",
    "target_sales",
    "base_premium",
    "scaling_factor",
    "status",
    "error_message",
]


def add_report_row(
    rows: list[dict[str, object]],
    columns: list[str],
    **values: object,
) -> None:
    row = {column: "" for column in columns}
    row.update(values)
    rows.append(row)


def collect_unique_keys(
    named_items: list[tuple[str, Path | None]],
    run_id: str,
    report_rows: list[dict[str, object]],
    columns: list[str],
    duplicate_message: str,
) -> tuple[list[tuple[str, tuple[str, str]]], int]:
    errors = 0
    keys_to_names: dict[tuple[str, str], list[str]] = {}
    valid_items: list[tuple[str, tuple[str, str]]] = []
    for filename, _path in named_items:
        try:
            key = extract_file_key(filename)
        except ValueError as exc:
            errors += 1
            add_report_row(
                report_rows,
                columns,
                Run_ID=run_id,
                filename=filename,
                status="ERROR",
                error_message=str(exc),
            )
            continue
        keys_to_names.setdefault(key, []).append(filename)

    duplicate_keys = {key for key, names in keys_to_names.items() if len(names) > 1}
    for key, names in keys_to_names.items():
        if key in duplicate_keys:
            for filename in names:
                errors += 1
                add_report_row(
                    report_rows,
                    columns,
                    Run_ID=run_id,
                    filename=filename,
                    status="ERROR",
                    error_message=duplicate_message.format(key=f"{key[0]}#{key[1]}"),
                )
        else:
            valid_items.append((names[0], key))
    return valid_items, errors


def compile_run(run, settings, report_rows: list[dict[str, object]]) -> tuple[int, int]:
    errors = 0
    try:
        prn_files = list_prn_files(run.prn_input_folder)
    except Exception as exc:
        add_report_row(
            report_rows,
            COMPILE_REPORT_COLUMNS,
            Run_ID=run.run_id,
            status="ERROR",
            error_message=str(exc),
        )
        return 1, 0

    valid_files, key_errors = collect_unique_keys(
        [(path.name, path) for path in prn_files],
        run.run_id,
        report_rows,
        COMPILE_REPORT_COLUMNS,
        "Duplicate PRN key {key} in " + str(run.prn_input_folder),
    )
    errors += key_errors
    files_by_name = {path.name: path for path in prn_files}

    for filename, _key in valid_files:
        path = files_by_name[filename]
        try:
            skipped = compile_prn(path, settings, settings.cache_root, run.run_id)
            add_report_row(
                report_rows,
                COMPILE_REPORT_COLUMNS,
                Run_ID=run.run_id,
                filename=filename,
                status="SKIPPED" if skipped else "OK",
            )
        except Exception as exc:
            errors += 1
            add_report_row(
                report_rows,
                COMPILE_REPORT_COLUMNS,
                Run_ID=run.run_id,
                filename=filename,
                status="ERROR",
                error_message=str(exc),
            )
    return errors, 0


def scale_run(run, settings, report_rows: list[dict[str, object]]) -> tuple[int, int]:
    errors = 0
    warnings = 0
    if not run.groups:
        add_report_row(
            report_rows,
            SCALE_REPORT_COLUMNS,
            Run_ID=run.run_id,
            status="ERROR",
            error_message="Enabled run has no enabled projection groups",
        )
        return 1, 0

    try:
        sales = load_sales(
            run.sales_workbook,
            run.sales_sheet,
            [group.column_name for group in run.groups],
        )
        compiled_files = list_compiled_files(settings.cache_root, run.run_id)
    except Exception as exc:
        add_report_row(
            report_rows,
            SCALE_REPORT_COLUMNS,
            Run_ID=run.run_id,
            status="ERROR",
            error_message=str(exc),
        )
        return 1, 0

    valid_files, key_errors = collect_unique_keys(
        [(item.filename, None) for item in compiled_files],
        run.run_id,
        report_rows,
        SCALE_REPORT_COLUMNS,
        "Duplicate compiled PRN key {key}",
    )
    errors += key_errors
    compiled_by_name = {item.filename: item for item in compiled_files}

    matched_keys = {key for _, key in valid_files}
    for key in sorted(sales.keys - matched_keys):
        warnings += 1
        add_report_row(
            report_rows,
            SCALE_REPORT_COLUMNS,
            Run_ID=run.run_id,
            filename="",
            projection_group="",
            status="WARNING",
            error_message=f"Sales key {key[0]}#{key[1]} has no matching PRN file",
        )

    for filename, key in valid_files:
        if key not in sales.records:
            errors += 1
            add_report_row(
                report_rows,
                SCALE_REPORT_COLUMNS,
                Run_ID=run.run_id,
                filename=filename,
                status="ERROR",
                error_message=f"PRN key {key[0]}#{key[1]} has no matching sales record",
            )
            continue
        try:
            document = load_compiled_prn(compiled_by_name[filename])
            base_premium = first_row_premium(document.data)
            if base_premium is None:
                raise ValueError("First-row ANN_PREM_IF_USD_1 is invalid")
        except Exception as exc:
            errors += 1
            add_report_row(
                report_rows,
                SCALE_REPORT_COLUMNS,
                Run_ID=run.run_id,
                filename=filename,
                status="ERROR",
                error_message=str(exc),
            )
            continue

        for group in run.groups:
            target_sales = sales.records[key][group.column_name]
            try:
                factor = scaling_factor(target_sales, base_premium)
                scaled = scale_prn_data(
                    document.data,
                    factor=factor,
                    zero_output=target_sales == 0,
                )
                destination = group.output_path / filename
                write_output_atomic(destination, render_prn(document, scaled))
                add_report_row(
                    report_rows,
                    SCALE_REPORT_COLUMNS,
                    Run_ID=run.run_id,
                    filename=filename,
                    projection_group=group.column_name,
                    target_sales=target_sales,
                    base_premium=base_premium,
                    scaling_factor="" if factor is None else factor,
                    status="OK",
                )
            except Exception as exc:
                errors += 1
                add_report_row(
                    report_rows,
                    SCALE_REPORT_COLUMNS,
                    Run_ID=run.run_id,
                    filename=filename,
                    projection_group=group.column_name,
                    target_sales=target_sales,
                    base_premium=base_premium,
                    status="ERROR",
                    error_message=str(exc),
                )

    return errors, warnings


def write_reports(
    log_root: Path,
    report_rows: list[dict[str, object]],
    status: str,
    started: datetime,
    columns: list[str],
    prefix: str,
) -> tuple[Path, Path]:
    log_root.mkdir(parents=True, exist_ok=True)
    stamp = started.strftime("%Y%m%d_%H%M%S")
    csv_path = log_root / f"{prefix}_{stamp}.csv"
    summary_path = log_root / f"{prefix}_{stamp}_summary.txt"
    with csv_path.open("w", encoding="utf-8", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=columns)
        writer.writeheader()
        writer.writerows(report_rows)
    summary = [
        f"Started: {started.isoformat(timespec='seconds')}",
        f"Overall status: {status}",
        "Output replacement is atomic per file, not per run.",
        "A failed run may contain newly written files and files left from an earlier execution.",
        "Stale output files from earlier executions are not deleted automatically.",
        f"CSV report: {csv_path}",
    ]
    summary_path.write_text("\n".join(summary) + "\n", encoding="utf-8")
    return csv_path, summary_path


def main(argv: list[str] | None = None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    root = PROGRAM_ROOT
    config_path = resolve_path(argv[0], root) if argv else root / "config" / "config.xlsx"
    started = datetime.now()
    report_rows: list[dict[str, object]] = []
    columns = SCALE_REPORT_COLUMNS
    prefix = "run"

    try:
        settings = load_settings(config_path, root)
        runs = load_run_configs(config_path, root)
        columns = COMPILE_REPORT_COLUMNS if settings.step == "compile" else SCALE_REPORT_COLUMNS
        prefix = settings.step
    except Exception as exc:
        add_report_row(
            report_rows,
            columns,
            status="ERROR",
            error_message=f"Invalid configuration: {exc}",
        )
        csv_path, summary_path = write_reports(
            root / "logs", report_rows, "FAILED", started, columns, prefix
        )
        print(f"FAILED: {exc}")
        print(f"CSV report: {csv_path}")
        print(f"Summary: {summary_path}")
        return 1

    total_errors = 0
    total_warnings = 0
    enabled_runs = [run for run in runs if run.enabled]
    if not enabled_runs:
        add_report_row(
            report_rows,
            columns,
            status="ERROR",
            error_message="Configuration has no enabled runs",
        )
        total_errors += 1

    processor = compile_run if settings.step == "compile" else scale_run
    for run in enabled_runs:
        errors, warnings = processor(run, settings, report_rows)
        total_errors += errors
        total_warnings += warnings

    if total_errors:
        status = "FAILED"
        exit_code = 1
    elif total_warnings:
        status = "SUCCESS_WITH_WARNINGS"
        exit_code = 0
    else:
        status = "SUCCESS"
        exit_code = 0

    csv_path, summary_path = write_reports(
        settings.log_root, report_rows, status, started, columns, prefix
    )
    print(f"Step: {settings.step}")
    print(f"Overall status: {status}")
    print(
        "Output replacement is atomic per file, not per run. "
        "A failed run may contain newly written files and files left from an earlier execution."
    )
    print(f"CSV report: {csv_path}")
    print(f"Summary: {summary_path}")
    return exit_code


if __name__ == "__main__":
    sys.exit(main())

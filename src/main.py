"""Cross multiplication engine entry point."""

from __future__ import annotations

import csv
import sys
from datetime import datetime
from pathlib import Path

from processing import (
    extract_file_key,
    first_row_premium,
    list_prn_files,
    load_prn_with_cache,
    load_run_configs,
    load_sales,
    load_settings,
    render_prn,
    scale_prn_data,
    scaling_factor,
    write_output_atomic,
)
from utils import PROGRAM_ROOT, ExecutionLock, resolve_path

REPORT_COLUMNS = [
    "Run_ID",
    "filename",
    "projection_group",
    "target_sales",
    "base_premium",
    "scaling_factor",
    "status",
    "error_message",
]


def add_report_row(rows: list[dict[str, object]], **values: object) -> None:
    row = {column: "" for column in REPORT_COLUMNS}
    row.update(values)
    rows.append(row)


def process_run(run, settings, report_rows: list[dict[str, object]]) -> tuple[int, int]:
    errors = 0
    warnings = 0
    if not run.groups:
        add_report_row(
            report_rows,
            Run_ID=run.run_id,
            status="ERROR",
            error_message="Enabled run has no enabled projection groups",
        )
        return 1, 0

    try:
        sales = load_sales(run.sales_workbook, run.sales_sheet, run.groups)
        prn_files = list_prn_files(run.prn_input_folder)
    except Exception as exc:
        add_report_row(
            report_rows,
            Run_ID=run.run_id,
            status="ERROR",
            error_message=str(exc),
        )
        return 1, 0

    keys_to_files: dict[tuple[str, str], list[Path]] = {}
    valid_files: list[tuple[Path, tuple[str, str]]] = []
    for path in prn_files:
        try:
            key = extract_file_key(path.name)
        except ValueError as exc:
            errors += 1
            add_report_row(
                report_rows,
                Run_ID=run.run_id,
                filename=path.name,
                status="ERROR",
                error_message=str(exc),
            )
            continue
        keys_to_files.setdefault(key, []).append(path)

    duplicate_keys = {key for key, paths in keys_to_files.items() if len(paths) > 1}
    for key, paths in keys_to_files.items():
        if key in duplicate_keys:
            for path in paths:
                errors += 1
                add_report_row(
                    report_rows,
                    Run_ID=run.run_id,
                    filename=path.name,
                    status="ERROR",
                    error_message=(
                        f"Duplicate PRN key {key[0]}#{key[1]} in {run.prn_input_folder}"
                    ),
                )
        else:
            valid_files.append((paths[0], key))

    matched_keys = {key for _, key in valid_files}
    for key in sorted(sales.keys - matched_keys):
        warnings += 1
        add_report_row(
            report_rows,
            Run_ID=run.run_id,
            filename="",
            projection_group="",
            status="WARNING",
            error_message=f"Sales key {key[0]}#{key[1]} has no matching PRN file",
        )

    lock_path = run.output_root / ".cross_multiply.lock"
    try:
        lock = ExecutionLock(lock_path)
        lock.acquire()
    except Exception as exc:
        add_report_row(
            report_rows,
            Run_ID=run.run_id,
            status="ERROR",
            error_message=str(exc),
        )
        return errors + 1, warnings

    try:
        for path, key in valid_files:
            if key not in sales.records:
                errors += 1
                add_report_row(
                    report_rows,
                    Run_ID=run.run_id,
                    filename=path.name,
                    status="ERROR",
                    error_message=f"PRN key {key[0]}#{key[1]} has no matching sales record",
                )
                continue
            try:
                document, _from_cache = load_prn_with_cache(
                    path, settings, settings.cache_root, run.run_id
                )
                base_premium = first_row_premium(document.data)
                if base_premium is None:
                    raise ValueError("First-row ANN_PREM_IF_USD_1 is invalid")
            except Exception as exc:
                errors += 1
                add_report_row(
                    report_rows,
                    Run_ID=run.run_id,
                    filename=path.name,
                    status="ERROR",
                    error_message=str(exc),
                )
                continue

            for group in run.groups:
                target_sales = sales.records[key][group]
                try:
                    factor = scaling_factor(target_sales, base_premium)
                    scaled = scale_prn_data(
                        document.data,
                        factor=factor,
                        zero_output=target_sales == 0,
                    )
                    destination = run.output_root / group / path.name
                    write_output_atomic(destination, render_prn(document, scaled))
                    add_report_row(
                        report_rows,
                        Run_ID=run.run_id,
                        filename=path.name,
                        projection_group=group,
                        target_sales=target_sales,
                        base_premium=base_premium,
                        scaling_factor="" if factor is None else factor,
                        status="OK",
                    )
                except Exception as exc:
                    errors += 1
                    add_report_row(
                        report_rows,
                        Run_ID=run.run_id,
                        filename=path.name,
                        projection_group=group,
                        target_sales=target_sales,
                        base_premium=base_premium,
                        status="ERROR",
                        error_message=str(exc),
                    )
    finally:
        lock.release()

    return errors, warnings


def write_reports(
    log_root: Path,
    report_rows: list[dict[str, object]],
    status: str,
    started: datetime,
) -> tuple[Path, Path]:
    log_root.mkdir(parents=True, exist_ok=True)
    stamp = started.strftime("%Y%m%d_%H%M%S")
    csv_path = log_root / f"run_{stamp}.csv"
    summary_path = log_root / f"run_{stamp}_summary.txt"
    with csv_path.open("w", encoding="utf-8", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=REPORT_COLUMNS)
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

    try:
        settings = load_settings(config_path, root)
        runs = load_run_configs(config_path, root)
    except Exception as exc:
        add_report_row(
            report_rows,
            status="ERROR",
            error_message=f"Invalid configuration: {exc}",
        )
        csv_path, summary_path = write_reports(
            root / "logs", report_rows, "FAILED", started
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
            status="ERROR",
            error_message="Configuration has no enabled runs",
        )
        total_errors += 1

    for run in enabled_runs:
        errors, warnings = process_run(run, settings, report_rows)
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
        settings.log_root, report_rows, status, started
    )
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

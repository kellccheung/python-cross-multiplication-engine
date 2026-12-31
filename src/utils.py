"""Shared helpers for paths, numbers, locks, and Excel flags."""

from __future__ import annotations

import math
import os
from pathlib import Path

PROGRAM_ROOT = Path(__file__).resolve().parent.parent

TRUE_VALUES = {"1", "true", "yes", "y", "enabled"}
FALSE_VALUES = {"0", "false", "no", "n", "disabled"}


def resolve_path(value: str | Path, root: Path = PROGRAM_ROOT) -> Path:
    text = str(value).strip()
    if not text:
        raise ValueError("Path is blank")
    path = Path(text)
    if not path.is_absolute():
        path = root / path
    return path.resolve()


def parse_enabled(value: object) -> bool:
    if isinstance(value, bool):
        return value
    if value is None:
        return False
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if value == 1:
            return True
        if value == 0:
            return False
    text = str(value).strip().lower()
    if text in TRUE_VALUES:
        return True
    if text in FALSE_VALUES or text == "":
        return False
    raise ValueError(f"Invalid Enabled value: {value!r}")


def parse_finite_number(value: object) -> float:
    if value is None:
        raise ValueError("blank number")
    if isinstance(value, str) and not value.strip():
        raise ValueError("blank number")
    if isinstance(value, bool):
        raise ValueError("boolean is not a valid number")
    number = float(value)
    if not math.isfinite(number):
        raise ValueError("non-finite number")
    return number


def try_finite_number(value: object) -> float | None:
    try:
        return parse_finite_number(value)
    except (TypeError, ValueError):
        return None


def format_six(value: float) -> str:
    if not math.isfinite(value):
        raise ValueError("non-finite output value")
    return f"{value:.6f}"


def normalize_product_code(value: object) -> str:
    if value is None:
        raise ValueError("Product Code is blank")
    text = str(value).strip()
    if not text:
        raise ValueError("Product Code is blank")
    return text


def normalize_spcode(value: object) -> str:
    if value is None:
        raise ValueError("SPCODE is blank")
    if isinstance(value, float):
        if not math.isfinite(value) or not value.is_integer():
            raise ValueError(f"Invalid SPCODE: {value!r}")
        value = int(value)
    text = str(value).strip()
    if text.endswith(".0") and text[:-2].isdigit():
        text = text[:-2]
    if not text.isdigit():
        raise ValueError(f"Invalid SPCODE: {value!r}")
    if len(text) > 4:
        raise ValueError(f"SPCODE must be at most four digits: {value!r}")
    return text.zfill(4)


class ExecutionLock:
    """Exclusive lock file so two processes cannot write the same output root."""

    def __init__(self, path: Path) -> None:
        self.path = path
        self._fd: int | None = None

    def acquire(self) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        try:
            self._fd = os.open(str(self.path), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        except FileExistsError as exc:
            raise RuntimeError(f"Output root is already locked: {self.path}") from exc
        os.write(self._fd, str(os.getpid()).encode("ascii"))

    def release(self) -> None:
        if self._fd is not None:
            os.close(self._fd)
            self._fd = None
        if self.path.exists():
            self.path.unlink()

    def __enter__(self) -> ExecutionLock:
        self.acquire()
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        self.release()

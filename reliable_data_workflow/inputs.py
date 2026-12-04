"""Read CSV/XLSX as text so identifiers and source files stay intact."""

import csv
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook


class InputError(ValueError):
    """An input cannot be read or does not have a usable header."""


def read_table(path: Path) -> pd.DataFrame:
    if not path.is_file():
        raise InputError(f"Required input file is missing: {path.name}")
    try:
        if path.suffix.lower() == ".csv":
            with path.open(encoding="utf-8-sig", newline="") as handle:
                header = next(csv.reader(handle), None)
            _validate_header(header, path.name)
            frame = pd.read_csv(path, dtype=str, keep_default_na=False, encoding="utf-8-sig")
        elif path.suffix.lower() in {".xlsx", ".xlsm"}:
            workbook = load_workbook(path, read_only=True, data_only=True, keep_links=False)
            try:
                worksheet = workbook.worksheets[0]
                header = next(worksheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
            finally:
                workbook.close()
            _validate_header(list(header) if header is not None else None, path.name)
            frame = pd.read_excel(path, dtype=str, keep_default_na=False, engine="openpyxl")
        else:
            raise InputError(f"Unsupported input format for {path.name}; use CSV or XLSX.")
    except InputError:
        raise
    except Exception as exc:
        raise InputError(f"Cannot read {path.name}: {exc}") from exc
    return frame


def _validate_header(header: list[object] | None, filename: str) -> None:
    if not header or any(value is None or not str(value).strip() for value in header):
        raise InputError(f"Input {filename} has a blank or missing header.")
    names = [str(value) for value in header]
    seen: set[str] = set()
    for name in names:
        if name in seen:
            raise InputError(f"Input {filename} has an exact duplicate header: {name!r}.")
        seen.add(name)

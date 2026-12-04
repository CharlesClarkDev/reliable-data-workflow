"""Read CSV/XLSX as text so identifiers and source files stay intact."""

from pathlib import Path

import pandas as pd


class InputError(ValueError):
    """An input cannot be read or does not have a usable header."""


def read_table(path: Path) -> pd.DataFrame:
    if not path.is_file():
        raise InputError(f"Required input file is missing: {path.name}")
    try:
        if path.suffix.lower() == ".csv":
            frame = pd.read_csv(path, dtype=str, keep_default_na=False, encoding="utf-8-sig")
        elif path.suffix.lower() in {".xlsx", ".xlsm"}:
            frame = pd.read_excel(path, dtype=str, keep_default_na=False, engine="openpyxl")
        else:
            raise InputError(f"Unsupported input format for {path.name}; use CSV or XLSX.")
    except InputError:
        raise
    except Exception as exc:
        raise InputError(f"Cannot read {path.name}: {exc}") from exc
    if frame.columns.empty or any(not str(column).strip() for column in frame.columns):
        raise InputError(f"Input {path.name} has a blank or missing header.")
    return frame

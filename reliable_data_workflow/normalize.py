"""Deterministic header, text, date, and Decimal normalization."""

import re
from datetime import datetime
from decimal import Decimal, InvalidOperation
from typing import Any

import pandas as pd


def header_key(value: Any) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(value).strip().lower())


def normalize_columns(frame: pd.DataFrame, aliases: dict[str, list[str]]) -> pd.DataFrame:
    lookup: dict[str, str] = {}
    for canonical, candidates in aliases.items():
        for candidate in [canonical, *candidates]:
            key = header_key(candidate)
            if key in lookup and lookup[key] != canonical:
                raise ValueError(f"Ambiguous configured column alias: {candidate}")
            lookup[key] = canonical
    mapped: dict[str, str] = {}
    for column in frame.columns:
        key = header_key(column)
        if key in lookup:
            canonical = lookup[key]
            if canonical in mapped.values():
                raise ValueError(f"Multiple input columns map to {canonical}.")
            mapped[str(column)] = canonical
    result = frame.rename(columns=mapped).copy()
    result.columns = [mapped.get(str(column), str(column).strip()) for column in frame.columns]
    return result


def clean_text(value: Any) -> str:
    return " ".join(str(value).strip().split()) if value is not None else ""


def parse_date(value: Any, formats: list[str]) -> str | None:
    text = clean_text(value)
    if not text:
        return None
    for pattern in formats:
        try:
            return datetime.strptime(text, pattern).date().isoformat()
        except ValueError:
            continue
    return None


def parse_money(value: Any) -> Decimal | None:
    text = clean_text(value).replace("$", "").replace(",", "")
    if not text:
        return None
    try:
        amount = Decimal(text)
        if not amount.is_finite():
            return None
        return amount.quantize(Decimal("0.01"))
    except (InvalidOperation, ValueError):
        return None

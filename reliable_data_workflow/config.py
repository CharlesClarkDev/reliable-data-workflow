"""Load and validate the explicit YAML workflow contract."""

from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

import yaml


class ConfigurationError(ValueError):
    """A configuration file is missing required or valid settings."""


REQUIRED_SOURCES = {"orders", "payments", "fulfillment"}
REQUIRED_CANONICAL = {
    "orders": {"order_id", "order_date", "customer_name", "email", "total"},
    "payments": {"order_id", "transaction_id", "payment_date", "amount", "status"},
    "fulfillment": {"order_id", "shipment_id", "ship_date", "status", "carrier"},
}


def validate_config(config: Any) -> dict[str, Any]:
    if not isinstance(config, dict):
        raise ConfigurationError("Configuration root must be a mapping.")
    if config.get("version") != 1:
        raise ConfigurationError("Configuration must declare version: 1.")
    sources = config.get("sources")
    if not isinstance(sources, dict) or set(sources) != REQUIRED_SOURCES:
        raise ConfigurationError("sources must define orders, payments, and fulfillment only.")
    files = config.get("files")
    if files is not None and (
        not isinstance(files, dict)
        or set(files) != REQUIRED_SOURCES
        or not all(isinstance(name, str) and name.strip() for name in files.values())
    ):
        raise ConfigurationError("files must map orders, payments, and fulfillment to filenames.")
    for name, required in REQUIRED_CANONICAL.items():
        spec = sources[name]
        if not isinstance(spec, dict):
            raise ConfigurationError(f"sources.{name} must be a mapping.")
        aliases = spec.get("aliases")
        if not isinstance(aliases, dict) or not required <= set(aliases):
            missing = sorted(required - set(aliases or {}))
            raise ConfigurationError(f"sources.{name}.aliases is missing: {', '.join(missing)}")
        required_columns = spec.get("required_columns")
        if (
            not isinstance(required_columns, list)
            or not required_columns
            or not set(required_columns) <= set(aliases)
        ):
            raise ConfigurationError(
                f"sources.{name}.required_columns must list configured canonical columns."
            )
        required_fields = spec.get("required_fields", [])
        money_fields = spec.get("money_fields", [])
        if not isinstance(required_fields, list) or not set(required_fields) <= set(aliases):
            raise ConfigurationError(
                f"sources.{name}.required_fields must list configured canonical columns."
            )
        if not isinstance(money_fields, list) or not set(money_fields) <= set(aliases):
            raise ConfigurationError(
                f"sources.{name}.money_fields must list configured canonical columns."
            )
        for canonical, candidates in aliases.items():
            if (
                not isinstance(candidates, list)
                or not candidates
                or not all(isinstance(item, str) and item.strip() for item in candidates)
            ):
                raise ConfigurationError(
                    f"sources.{name}.aliases.{canonical} must be a list of names."
                )
        dates = spec.get("date_formats")
        if not isinstance(dates, dict) or not dates:
            raise ConfigurationError(f"sources.{name}.date_formats must define date columns.")
        for column, formats in dates.items():
            if (
                column not in aliases
                or not isinstance(formats, list)
                or not formats
                or not all(isinstance(fmt, str) and fmt for fmt in formats)
            ):
                raise ConfigurationError(f"Invalid date format declaration for {name}.{column}.")
        enums = spec.get("enums", {})
        if not isinstance(enums, dict):
            raise ConfigurationError(f"sources.{name}.enums must be a mapping.")
        for column, mapping in enums.items():
            if (
                column not in aliases
                or not isinstance(mapping, dict)
                or not mapping
                or not all(
                    isinstance(source_value, str)
                    and isinstance(canonical_value, str)
                    and canonical_value.strip()
                    for source_value, canonical_value in mapping.items()
                )
            ):
                raise ConfigurationError(f"Invalid enum mapping for {name}.{column}.")
        required_when = spec.get("required_when", {})
        if not isinstance(required_when, dict):
            raise ConfigurationError(f"sources.{name}.required_when must be a mapping.")
        for field, condition in required_when.items():
            if field not in aliases or not isinstance(condition, dict) or len(condition) != 1:
                raise ConfigurationError(f"Invalid conditional required field in sources.{name}.")
            condition_field, allowed_values = next(iter(condition.items()))
            if condition_field not in aliases or not isinstance(allowed_values, list):
                raise ConfigurationError(f"Invalid conditional required rule for {name}.{field}.")
    rules = config.get("reconciliation")
    if not isinstance(rules, dict) or rules.get("amount_tolerance") is None:
        raise ConfigurationError("reconciliation.amount_tolerance is required.")
    try:
        tolerance = Decimal(str(rules["amount_tolerance"]))
    except (TypeError, ValueError, InvalidOperation) as exc:
        raise ConfigurationError("amount_tolerance must be a non-negative decimal amount.") from exc
    if not tolerance.is_finite() or tolerance < 0:
        raise ConfigurationError("amount_tolerance cannot be negative.")
    return config


def load_config(path: Path) -> dict[str, Any]:
    try:
        with path.open(encoding="utf-8") as handle:
            data = yaml.safe_load(handle)
    except (OSError, yaml.YAMLError) as exc:
        raise ConfigurationError(f"Cannot read configuration: {exc}") from exc
    return validate_config(data)

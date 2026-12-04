"""Business workflow: normalize, classify every source row, reconcile, and summarize."""

from __future__ import annotations

import json
import logging
import re
import time
from collections import Counter, defaultdict
from datetime import UTC, datetime
from decimal import Decimal
from pathlib import Path
from typing import Any

from .config import load_config
from .inputs import InputError, read_table
from .normalize import clean_text, normalize_columns, parse_date, parse_money
from .reporting import write_outputs

MONEY = Decimal("0.01")


class WorkflowError(ValueError):
    """Fatal, user-correctable workflow input/configuration error."""


def _reason(source: str, row: int, key: str, code: str, message: str) -> dict[str, Any]:
    return {
        "source": source,
        "source_row": row,
        "record_key": key,
        "reason_code": code,
        "explanation": message,
    }


def _load_source(
    name: str, path: Path, spec: dict[str, Any]
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    try:
        frame = normalize_columns(read_table(path), spec["aliases"])
    except (InputError, ValueError) as exc:
        raise WorkflowError(f"{name}: {exc}") from exc
    missing = sorted(set(spec["required_columns"]) - set(frame.columns))
    if missing:
        raise WorkflowError(f"{name}: required columns missing: {', '.join(missing)}")
    records: list[dict[str, Any]] = []
    for index, raw in enumerate(frame.to_dict(orient="records"), start=2):
        row = {column: clean_text(value) for column, value in raw.items()}
        row["_source_row"] = index
        records.append(row)
    return records, []


def _classify(
    records: list[dict[str, Any]], source: str, key_field: str
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], Counter[str]]:
    """Separate exact row repeats from distinct payloads sharing a record key."""
    by_key: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for record in records:
        by_key[record.get(key_field, "")].append(record)
    accepted: list[dict[str, Any]] = []
    exceptions: list[dict[str, Any]] = []
    counts: Counter[str] = Counter()
    for key, group in by_key.items():
        if not key:
            for item in group:
                exceptions.append(
                    _reason(
                        source, item["_source_row"], "", "MISSING_KEY", f"{key_field} is required."
                    )
                )
                counts["invalid"] += 1
            continue
        # Compare user data only, after whitespace/case normalization is applied by source rules.
        signatures = {
            tuple((k, v) for k, v in item.items() if k != "_source_row") for item in group
        }
        if len(signatures) > 1:
            for item in group:
                exceptions.append(
                    _reason(
                        source,
                        item["_source_row"],
                        key,
                        "SAME_KEY_CONFLICT",
                        "This key has different source values; no version was selected.",
                    )
                )
                counts["conflicting"] += 1
            continue
        accepted.append(group[0])
        counts["accepted"] += 1
        for item in group[1:]:
            exceptions.append(
                _reason(
                    source,
                    item["_source_row"],
                    key,
                    "EXACT_DUPLICATE",
                    "Exact duplicate of the first retained row.",
                )
            )
            counts["duplicate"] += 1
    return accepted, exceptions, counts


def _normalize_record(
    record: dict[str, Any], source: str, spec: dict[str, Any], exceptions: list[dict[str, Any]]
) -> dict[str, Any] | None:
    item = dict(record)
    key_field = {"orders": "order_id", "payments": "transaction_id", "fulfillment": "shipment_id"}[
        source
    ]
    item[key_field] = clean_text(item.get(key_field, ""))
    # IDs remain exact text; human-readable strings have whitespace normalized.
    for field, value in list(item.items()):
        if field in {"_source_row", key_field}:
            continue
        if field in spec.get("date_formats", {}):
            parsed = parse_date(value, spec["date_formats"][field])
            if not parsed:
                exceptions.append(
                    _reason(
                        source,
                        item["_source_row"],
                        item.get("order_id", item.get(key_field, "")),
                        "INVALID_DATE",
                        f"{field} must match one of the configured date formats.",
                    )
                )
                return None
            item[field] = parsed
        elif field in spec.get("money_fields", []):
            parsed_money = parse_money(value)
            if parsed_money is None:
                exceptions.append(
                    _reason(
                        source,
                        item["_source_row"],
                        item.get("order_id", item.get(key_field, "")),
                        "INVALID_MONEY",
                        f"{field} is missing or is not a valid decimal amount.",
                    )
                )
                return None
            item[field] = parsed_money
        elif field in spec.get("enums", {}):
            enum_lookup = {clean_text(k).casefold(): v for k, v in spec["enums"][field].items()}
            normalized = enum_lookup.get(clean_text(value).casefold())
            if normalized is None:
                exceptions.append(
                    _reason(
                        source,
                        item["_source_row"],
                        item.get("order_id", item.get(key_field, "")),
                        "INVALID_STATUS",
                        f"{field} value is not configured as an accepted status.",
                    )
                )
                return None
            item[field] = normalized
        elif field != "_source_row":
            item[field] = clean_text(value)
    required = spec.get("required_fields", [])
    missing = [field for field in required if not clean_text(item.get(field, ""))]
    for field, condition in spec.get("required_when", {}).items():
        condition_field, allowed_values = next(iter(condition.items()))
        if clean_text(item.get(condition_field, "")).casefold() in {
            str(value).casefold() for value in allowed_values
        } and not clean_text(item.get(field, "")):
            missing.append(field)
    if missing:
        exceptions.append(
            _reason(
                source,
                item["_source_row"],
                item.get("order_id", item.get(key_field, "")),
                "MISSING_REQUIRED_FIELD",
                f"Required field(s) are empty: {', '.join(missing)}.",
            )
        )
        return None
    return item


def _safe(value: Any) -> Any:
    if isinstance(value, Decimal):
        return format(value, ".2f")
    if isinstance(value, dict):
        return {key: _safe(item) for key, item in value.items()}
    if isinstance(value, list):
        return [_safe(item) for item in value]
    return value


def run_workflow(
    config_path: Path,
    input_dir: Path,
    output_dir: Path,
    run_id: str | None = None,
    as_of: str | None = None,
) -> dict[str, Any]:
    config = load_config(config_path)
    if run_id and not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9._-]{0,63}", run_id):
        raise WorkflowError(
            "run ID allows letters, numbers, dots, underscores, and hyphens (max 64)."
        )
    if as_of:
        try:
            fixed_time = datetime.fromisoformat(as_of.replace("Z", "+00:00")).astimezone(UTC)
        except ValueError as exc:
            raise WorkflowError("as-of must be an ISO-8601 timestamp.") from exc
    else:
        fixed_time = datetime.now(UTC)
    run_id = run_id or fixed_time.strftime("run-%Y%m%dT%H%M%SZ")
    output_dir.mkdir(parents=True, exist_ok=True)
    log_path = output_dir / f"workflow-{run_id}.log"
    logger = logging.getLogger(f"reliable_data_workflow.{run_id}")
    logger.handlers.clear()
    logger.setLevel(logging.INFO)
    handler = logging.FileHandler(log_path, mode="w", encoding="utf-8")
    formatter = logging.Formatter("%(asctime)sZ %(levelname)s %(message)s")
    formatter.converter = time.gmtime
    handler.setFormatter(formatter)
    logger.addHandler(handler)

    source_counts: dict[str, dict[str, int]] = {}
    classified: dict[str, list[dict[str, Any]]] = {}
    exceptions: list[dict[str, Any]] = []
    source_files = config.get(
        "files",
        {"orders": "orders.csv", "payments": "payments.csv", "fulfillment": "fulfillment.csv"},
    )
    for name in ("orders", "payments", "fulfillment"):
        raw, _ = _load_source(name, input_dir / source_files[name], config["sources"][name])
        key = {"orders": "order_id", "payments": "transaction_id", "fulfillment": "shipment_id"}[
            name
        ]
        clean_records = [
            _normalize_record(record, name, config["sources"][name], exceptions) for record in raw
        ]
        valid_records = [record for record in clean_records if record is not None]
        accepted, duplicate_conflict, counts = _classify(valid_records, name, key)
        exceptions.extend(duplicate_conflict)
        classified[name] = accepted
        invalid = len(raw) - len(valid_records)
        counts["invalid"] += invalid
        counts["source_rows"] = len(raw)
        source_counts[name] = dict(counts)

    # Exact-ID reconciliation. Invalid/conflicting/duplicate records are never silently reused.
    orders = classified["orders"]
    payments = classified["payments"]
    shipments = classified["fulfillment"]
    order_ids = {row["order_id"] for row in orders}
    for source, rows in (("payments", payments), ("fulfillment", shipments)):
        key = "transaction_id" if source == "payments" else "shipment_id"
        for row in rows:
            if row["order_id"] not in order_ids:
                exceptions.append(
                    _reason(
                        source,
                        row["_source_row"],
                        row["order_id"],
                        "UNMATCHED_RECORD",
                        "No accepted order has this exact order ID.",
                    )
                )
                source_counts[source]["accepted"] -= 1
                source_counts[source]["unmatched"] = source_counts[source].get("unmatched", 0) + 1

    payments_by_order: dict[str, list[dict[str, Any]]] = defaultdict(list)
    shipments_by_order: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for row in payments:
        if row["order_id"] in order_ids:
            payments_by_order[row["order_id"]].append(row)
    for row in shipments:
        if row["order_id"] in order_ids:
            shipments_by_order[row["order_id"]].append(row)

    reconciled: list[dict[str, Any]] = []
    totals = {"orders": Decimal("0"), "paid": Decimal("0")}
    reconciliation = Counter()
    for order in orders:
        order_id = order["order_id"]
        # Invalid order rows don't enter `orders`; valid retained orders are safe to report.
        paid = sum(
            (
                payment["amount"]
                for payment in payments_by_order[order_id]
                if payment["status"] == "paid"
            ),
            Decimal("0"),
        )
        payment_states = {payment["status"] for payment in payments_by_order[order_id]}
        paid_result = (
            "no_payment"
            if not payment_states
            else (
                "matched"
                if abs(paid - order["total"])
                <= Decimal(str(config["reconciliation"]["amount_tolerance"]))
                else "amount_mismatch"
            )
        )
        shipment_rows = shipments_by_order[order_id]
        shipment_result = (
            "missing_fulfillment"
            if not shipment_rows
            else (
                "fulfilled"
                if any(row["status"] == "shipped" for row in shipment_rows)
                else "not_shipped"
            )
        )
        derived_exceptions = {
            "amount_mismatch": (
                "PAYMENT_TOTAL_MISMATCH",
                "Accepted paid transactions do not equal the order total.",
            ),
            "no_payment": (
                "PAYMENT_MISSING",
                "No accepted payment record is available for this order.",
            ),
            "missing_fulfillment": (
                "FULFILLMENT_MISSING",
                "No accepted fulfillment record is available for this order.",
            ),
            "not_shipped": (
                "NOT_SHIPPED",
                "A fulfillment record exists, but none is marked shipped.",
            ),
        }
        for result_code in (paid_result, shipment_result):
            if result_code in derived_exceptions:
                code, explanation = derived_exceptions[result_code]
                exceptions.append(
                    _reason("reconciliation", order["_source_row"], order_id, code, explanation)
                )
        totals["orders"] += order["total"]
        totals["paid"] += paid
        reconciliation[paid_result] += 1
        reconciliation[shipment_result] += 1
        item = {key: value for key, value in order.items() if not key.startswith("_")}
        item["source_row"] = order["_source_row"]
        item.update(
            paid_total=paid,
            payment_result=paid_result,
            fulfillment_result=shipment_result,
            shipment_count=len(shipment_rows),
            tracking_numbers="; ".join(
                row.get("tracking", "") for row in shipment_rows if row.get("tracking")
            ),
        )
        reconciled.append(item)

    # Each source row receives exactly one accounting category.
    totals_by_code = Counter(entry["reason_code"] for entry in exceptions)
    for name, counts in source_counts.items():
        for category in ("accepted", "duplicate", "invalid", "conflicting", "unmatched"):
            counts.setdefault(category, 0)
        counts["validation_failures"] = counts.get("invalid", 0)
        counts["conflicting"] = counts.get("conflicting", 0)
        counts["unmatched"] = counts.get("unmatched", 0)
        counts["accounted"] = sum(
            counts.get(key, 0)
            for key in ("accepted", "duplicate", "invalid", "conflicting", "unmatched")
        )
        if counts["accounted"] != counts["source_rows"]:
            raise WorkflowError(f"Internal row accounting error for {name}.")

    metrics = {
        "orders_total": totals["orders"],
        "paid_total": totals["paid"],
        "input_row_counts": {name: val["source_rows"] for name, val in source_counts.items()},
        "source_counts": source_counts,
        "reconciliation": dict(reconciliation),
        "exception_counts": dict(totals_by_code),
        "accepted_order_count": len(orders),
        "timestamp_utc": fixed_time.isoformat().replace("+00:00", "Z"),
        "run_id": run_id,
    }
    logger.info(
        "Completed run %s: %s source rows, %s exceptions",
        run_id,
        sum(m["source_rows"] for m in source_counts.values()),
        len(exceptions),
    )
    logger.removeHandler(handler)
    handler.close()
    outputs = write_outputs(output_dir, run_id, reconciled, exceptions, metrics, fixed_time)
    summary = {
        **_safe(metrics),
        "outputs": {key: str(path.relative_to(output_dir)) for key, path in outputs.items()},
    }
    summary["outputs"]["log"] = log_path.name
    summary_path = output_dir / "run_summary.json"
    summary_path.write_text(json.dumps(summary, indent=2, sort_keys=True) + "\n", encoding="utf-8")
    return summary

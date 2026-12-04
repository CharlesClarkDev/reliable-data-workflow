"""Business workflow: normalize, classify every source row, reconcile, and summarize."""

from __future__ import annotations

import csv
import json
import logging
import os
import re
import shutil
import tempfile
import time
import uuid
import warnings
from collections import Counter, defaultdict
from datetime import UTC, datetime
from decimal import Decimal
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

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
    records: list[dict[str, Any]],
    source: str,
    key_field: str,
    normalized_by_row: dict[int, dict[str, Any] | None],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], Counter[str]]:
    """Classify every row, including valid siblings of rows that failed validation."""
    by_key: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for record in records:
        by_key[clean_text(record.get(key_field, ""))].append(record)
    accepted: list[dict[str, Any]] = []
    exceptions: list[dict[str, Any]] = []
    counts: Counter[str] = Counter()
    for key, group in by_key.items():
        valid = [normalized_by_row[item["_source_row"]] for item in group]
        valid_records = [item for item in valid if item is not None]
        invalid_records = [item for item in group if normalized_by_row[item["_source_row"]] is None]
        if not key or not valid_records:
            continue
        if invalid_records:
            for item in valid_records:
                exceptions.append(
                    _reason(
                        source,
                        item["_source_row"],
                        key,
                        "SAME_KEY_CONFLICT",
                        "A distinct sibling failed validation; this valid row was not selected.",
                    )
                )
                counts["conflicting"] += 1
            continue
        # Compare normalized values so configured aliases, dates, enums, and money are respected.
        signatures = {
            tuple((k, v) for k, v in item.items() if k != "_source_row") for item in valid_records
        }
        if len(signatures) > 1:
            for item in valid_records:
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
        accepted.append(valid_records[0])
        counts["accepted"] += 1
        for item in valid_records[1:]:
            exceptions.append(
                _reason(
                    source,
                    item["_source_row"],
                    key,
                    "EXACT_DUPLICATE",
                    "Duplicate of the first retained row after configured normalization.",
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


def _read_output_bundle(directory: Path) -> dict[str, Any]:
    """Verify a complete, exclusively workflow-managed output directory."""
    if directory.is_symlink() or not directory.is_dir():
        raise WorkflowError("Output path is not a regular workflow output directory.")
    entries = list(directory.iterdir())
    if any(entry.is_symlink() or not entry.is_file() for entry in entries):
        raise WorkflowError("Output directory contains unmanaged entries; refusing to replace it.")
    summary_path = directory / "run_summary.json"
    try:
        summary = json.loads(summary_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise WorkflowError(
            "Output directory is not a complete workflow run; refusing to replace it."
        ) from exc
    if not isinstance(summary, dict):
        raise WorkflowError(
            "Output directory is not a complete workflow run; refusing to replace it."
        )
    outputs = summary.get("outputs", {})
    if not isinstance(outputs, dict):
        raise WorkflowError(
            "Output directory is not a complete workflow run; refusing to replace it."
        )
    log_name = outputs.get("log")
    run_id = summary.get("run_id")
    if not isinstance(log_name, str) or not isinstance(run_id, str):
        raise WorkflowError(
            "Output directory is not a complete workflow run; refusing to replace it."
        )
    expected = {
        "normalized_orders.csv",
        "exceptions.csv",
        "workflow_report.xlsx",
        "run_summary.json",
        log_name,
    }
    names = {entry.name for entry in entries}
    if (
        Path(log_name).name != log_name
        or not re.fullmatch(r"workflow-[A-Za-z0-9][A-Za-z0-9._-]{0,63}\.log", log_name)
        or names != expected
        or any((directory / name).stat().st_size == 0 for name in expected)
        or outputs.get("normalized_orders") != "normalized_orders.csv"
        or outputs.get("exceptions") != "exceptions.csv"
        or outputs.get("workbook") != "workflow_report.xlsx"
        or log_name != f"workflow-{run_id}.log"
    ):
        raise WorkflowError(
            "Output directory contains unmanaged or incomplete files; refusing to replace it."
        )
    try:
        if f"Completed run {run_id}" not in (directory / log_name).read_text(encoding="utf-8"):
            raise WorkflowError("Output completion log is invalid; refusing to replace it.")
        with (directory / "normalized_orders.csv").open(encoding="utf-8-sig", newline="") as handle:
            order_count = sum(1 for _ in csv.DictReader(handle))
        with (directory / "exceptions.csv").open(encoding="utf-8-sig", newline="") as handle:
            exception_count = sum(1 for _ in csv.DictReader(handle))
        if order_count != summary["accepted_order_count"]:
            raise WorkflowError("Output order count is invalid; refusing to replace it.")
        if exception_count != sum(summary["exception_counts"].values()):
            raise WorkflowError("Output exception count is invalid; refusing to replace it.")
    except (OSError, KeyError, TypeError, json.JSONDecodeError) as exc:
        if isinstance(exc, WorkflowError):
            raise
        raise WorkflowError("Existing output files are invalid; refusing to replace them.") from exc
    workbook = None
    try:
        workbook = load_workbook(directory / "workflow_report.xlsx", read_only=True, data_only=True)
        if workbook.sheetnames != ["Summary", "Reconciled Orders", "Exceptions", "Run Metadata"]:
            raise WorkflowError("Output workbook is incomplete; refusing to replace it.")
    except (OSError, ValueError, KeyError) as exc:
        if isinstance(exc, WorkflowError):
            raise
        raise WorkflowError("Output workbook is unreadable; refusing to replace it.") from exc
    finally:
        if workbook is not None:
            workbook.close()
    return summary


def _validate_staged_outputs(directory: Path, summary: dict[str, Any], log_name: str) -> None:
    expected = {
        "normalized_orders.csv",
        "exceptions.csv",
        "workflow_report.xlsx",
        "run_summary.json",
        log_name,
    }
    entries = list(directory.iterdir())
    if {entry.name for entry in entries} != expected or any(
        not entry.is_file() for entry in entries
    ):
        raise WorkflowError("Staged output set is incomplete.")
    for name in expected - {log_name}:
        if (directory / name).stat().st_size == 0:
            raise WorkflowError(f"Staged output is empty: {name}.")
    saved_summary = json.loads((directory / "run_summary.json").read_text(encoding="utf-8"))
    if saved_summary != summary:
        raise WorkflowError("Staged JSON summary does not match the completed workflow metrics.")
    with (directory / "normalized_orders.csv").open(encoding="utf-8-sig", newline="") as handle:
        normalized = list(csv.DictReader(handle))
    if len(normalized) != summary["accepted_order_count"]:
        raise WorkflowError("Staged normalized order count does not match the summary.")
    with (directory / "exceptions.csv").open(encoding="utf-8-sig", newline="") as handle:
        headings = next(csv.reader(handle), [])
    if headings != ["source", "source_row", "record_key", "reason_code", "explanation"]:
        raise WorkflowError("Staged exception CSV has an invalid header.")
    workbook = load_workbook(directory / "workflow_report.xlsx", read_only=True, data_only=True)
    try:
        if workbook.sheetnames != ["Summary", "Reconciled Orders", "Exceptions", "Run Metadata"]:
            raise WorkflowError("Staged workbook is missing a required sheet.")
    finally:
        workbook.close()
    with (directory / "exceptions.csv").open(encoding="utf-8-sig", newline="") as handle:
        exception_count = sum(1 for _ in csv.DictReader(handle))
    if exception_count != sum(summary["exception_counts"].values()):
        raise WorkflowError("Staged exception count does not match the summary.")
    for counts in summary["source_counts"].values():
        if counts["accounted"] != counts["source_rows"]:
            raise WorkflowError("Staged row accounting does not balance.")


def _promote_staging(staging: Path, output_dir: Path, had_previous: bool) -> Path | None:
    """Promote a complete sibling directory, restoring the previous result on error."""
    backup: Path | None = None
    had_empty_destination = not had_previous and output_dir.exists()
    if had_previous:
        backup = output_dir.with_name(f".{output_dir.name}.backup-{uuid.uuid4().hex}")
        os.replace(output_dir, backup)
    elif output_dir.exists():
        # Preflight only permits an empty directory in this case.
        output_dir.rmdir()
    try:
        os.replace(staging, output_dir)
    except Exception:
        if backup is not None:
            os.replace(backup, output_dir)
        elif had_empty_destination and not output_dir.exists():
            output_dir.mkdir()
        raise
    if backup is not None:
        try:
            shutil.rmtree(backup)
        except OSError:
            return backup
    return None


def run_workflow(
    config_path: Path,
    input_dir: Path,
    output_dir: Path,
    run_id: str | None = None,
    as_of: str | None = None,
) -> dict[str, Any]:
    run_label = run_id or "automatic"
    staging: Path | None = None
    handler: logging.FileHandler | None = None
    logger: logging.Logger | None = None
    try:
        config = load_config(config_path)
        if run_id and not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9._-]{0,63}", run_id):
            raise WorkflowError(
                "Run ID allows letters, numbers, dots, underscores, and hyphens (max 64)."
            )
        if as_of:
            try:
                fixed_time = datetime.fromisoformat(as_of.replace("Z", "+00:00")).astimezone(UTC)
            except ValueError as exc:
                raise WorkflowError("as-of must be an ISO-8601 timestamp.") from exc
        else:
            fixed_time = datetime.now(UTC)
        run_id = run_id or fixed_time.strftime("run-%Y%m%dT%H%M%SZ")
        run_label = run_id
        output_dir.parent.mkdir(parents=True, exist_ok=True)
        if output_dir.is_symlink() or (output_dir.exists() and not output_dir.is_dir()):
            raise WorkflowError("Output path exists and is not a directory; it was left untouched.")
        had_previous = False
        if output_dir.exists():
            if any(output_dir.iterdir()):
                _read_output_bundle(output_dir)
                had_previous = True

        staging = Path(
            tempfile.mkdtemp(prefix=f".{output_dir.name}.staging-", dir=output_dir.parent)
        )
        log_name = f"workflow-{run_id}.log"
        log_path = staging / log_name
        logger = logging.Logger(f"reliable_data_workflow.{uuid.uuid4().hex}", level=logging.INFO)
        logger.propagate = False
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
            key = {
                "orders": "order_id",
                "payments": "transaction_id",
                "fulfillment": "shipment_id",
            }[name]
            normalized_by_row = {
                record["_source_row"]: _normalize_record(
                    record, name, config["sources"][name], exceptions
                )
                for record in raw
            }
            accepted, duplicate_conflict, counts = _classify(raw, name, key, normalized_by_row)
            exceptions.extend(duplicate_conflict)
            classified[name] = accepted
            counts["invalid"] += sum(value is None for value in normalized_by_row.values())
            counts["source_rows"] = len(raw)
            source_counts[name] = dict(counts)

        orders = classified["orders"]
        payments = classified["payments"]
        shipments = classified["fulfillment"]
        order_ids = {row["order_id"] for row in orders}
        for source, rows in (("payments", payments), ("fulfillment", shipments)):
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
                    source_counts[source]["unmatched"] = (
                        source_counts[source].get("unmatched", 0) + 1
                    )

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
        for order in orders:
            order_id = order["order_id"]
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

        totals_by_code = Counter(entry["reason_code"] for entry in exceptions)
        for name, counts in source_counts.items():
            for category in ("accepted", "duplicate", "invalid", "conflicting", "unmatched"):
                counts.setdefault(category, 0)
            counts["validation_failures"] = counts["invalid"]
            counts["accounted"] = sum(
                counts[key]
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
        outputs = write_outputs(staging, run_id, reconciled, exceptions, metrics, fixed_time)
        summary = {
            **_safe(metrics),
            "outputs": {key: path.name for key, path in outputs.items()},
        }
        summary["outputs"]["log"] = log_name
        (staging / "run_summary.json").write_text(
            json.dumps(summary, indent=2, sort_keys=True) + "\n", encoding="utf-8"
        )
        _validate_staged_outputs(staging, summary, log_name)

        logger.info(
            "Completed run %s: %s source rows, %s exceptions",
            run_id,
            sum(metrics["input_row_counts"].values()),
            len(exceptions),
        )
        handler.flush()
        logger.removeHandler(handler)
        handler.close()
        handler = None
        log_text = log_path.read_text(encoding="utf-8")
        if "Completed run " not in log_text or log_path.stat().st_size == 0:
            raise WorkflowError("Staged completion log did not validate.")
        retained_backup = _promote_staging(staging, output_dir, had_previous)
        staging = None
        if retained_backup is not None:
            warnings.warn(
                f"Run completed, but a previous managed output remains at {retained_backup}.",
                RuntimeWarning,
                stacklevel=2,
            )
        return summary
    except Exception as exc:
        if isinstance(exc, WorkflowError) and str(exc).startswith(f"Run {run_label} failed;"):
            raise
        raise WorkflowError(
            f"Run {run_label} failed; attempted outputs were not promoted. "
            f"Any previous completed outputs were preserved. Cause: {exc}"
        ) from exc
    finally:
        try:
            if logger is not None and handler is not None:
                logger.removeHandler(handler)
                try:
                    handler.flush()
                finally:
                    handler.close()
        finally:
            if staging is not None and staging.exists():
                shutil.rmtree(staging)

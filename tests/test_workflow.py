import json
import shutil
from decimal import Decimal
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

from reliable_data_workflow.config import ConfigurationError, load_config
from reliable_data_workflow.normalize import parse_date, parse_money
from reliable_data_workflow.reporting import safe_cell
from reliable_data_workflow.workflow import WorkflowError, run_workflow

ROOT = Path(__file__).parents[1]
CONFIG = ROOT / "examples/demo/config.yml"
INPUT = ROOT / "examples/demo/input"


def test_demo_accounts_for_all_rows_and_builds_expected_outputs(tmp_path):
    result = run_workflow(CONFIG, INPUT, tmp_path, "demo-test", "2026-12-01T12:00:00Z")
    assert sum(c["source_rows"] for c in result["source_counts"].values()) == 34
    for counts in result["source_counts"].values():
        assert counts["accounted"] == counts["source_rows"]
    assert result["source_counts"]["orders"]["duplicate"] == 1
    assert result["source_counts"]["orders"]["conflicting"] == 2
    assert result["source_counts"]["orders"]["invalid"] == 3
    assert result["source_counts"]["payments"]["unmatched"] == 5
    assert result["source_counts"]["payments"]["duplicate"] == 1
    assert result["source_counts"]["fulfillment"]["unmatched"] == 2
    assert result["source_counts"]["fulfillment"]["invalid"] == 1
    assert result["source_counts"]["fulfillment"]["duplicate"] == 1
    assert result["reconciliation"]["amount_mismatch"] == 1
    assert result["reconciliation"]["missing_fulfillment"] == 1
    assert (tmp_path / "normalized_orders.csv").exists()
    assert (tmp_path / "exceptions.csv").exists()
    assert (tmp_path / "workflow_report.xlsx").exists()
    assert (tmp_path / "run_summary.json").exists()
    assert (tmp_path / "workflow-demo-test.log").exists()


def test_demo_identifiers_decimal_and_formula_injection(tmp_path):
    run_workflow(CONFIG, INPUT, tmp_path, "stable")
    frame = pd.read_csv(tmp_path / "normalized_orders.csv", dtype=str, keep_default_na=False)
    assert "000101" in set(frame.order_id)
    formula = frame.loc[frame.order_id == "000108", "email"].iloc[0]
    assert formula.startswith("'=")
    assert parse_money("1.005") == Decimal("1.00")
    assert parse_money("0.005") == Decimal("0.00")
    assert parse_money("NaN") is None
    assert safe_cell("  =1+1") == "'  =1+1"


def test_source_bytes_are_unchanged_and_summary_accounting_totals_match(tmp_path):
    copies = {path.name: path.read_bytes() for path in INPUT.iterdir()}
    result = run_workflow(CONFIG, INPUT, tmp_path, "immutable")
    assert copies == {path.name: path.read_bytes() for path in INPUT.iterdir()}
    summary = json.loads((tmp_path / "run_summary.json").read_text())
    assert summary["outputs"]["workbook"] == "workflow_report.xlsx"
    assert result["orders_total"] == "81.44"
    assert result["paid_total"] == "77.25"


def test_expected_workbook_sheets_filters_freeze_and_stable_metadata(tmp_path):
    run_workflow(CONFIG, INPUT, tmp_path, "book", "2026-12-01T12:00:00Z")
    book = load_workbook(tmp_path / "workflow_report.xlsx", data_only=True)
    assert book.sheetnames == ["Summary", "Reconciled Orders", "Exceptions", "Run Metadata"]
    assert book["Exceptions"].freeze_panes == "A2"
    assert book["Exceptions"].auto_filter.ref
    assert book["Summary"]["A1"].font.bold
    assert book["Summary"]["B4"].number_format.startswith('"$"')
    assert book["Reconciled Orders"].max_row > 2
    headers = [cell.value for cell in book["Reconciled Orders"][1]]
    date_cell = book["Reconciled Orders"].cell(row=2, column=headers.index("order_date") + 1)
    assert date_cell.is_date
    assert date_cell.number_format == "yyyy-mm-dd"
    email_column = headers.index("email") + 1
    formula_row = next(
        row
        for row in book["Reconciled Orders"].iter_rows(min_row=2)
        if row[headers.index("order_id")].value == "000108"
    )
    assert formula_row[email_column - 1].value.startswith("'=")


def test_fixed_run_core_outputs_are_deterministic(tmp_path):
    one, two = tmp_path / "one", tmp_path / "two"
    run_workflow(CONFIG, INPUT, one, "same", "2026-12-01T12:00:00Z")
    run_workflow(CONFIG, INPUT, two, "same", "2026-12-01T12:00:00Z")
    for name in (
        "normalized_orders.csv",
        "exceptions.csv",
        "run_summary.json",
        "workflow_report.xlsx",
    ):
        assert (one / name).read_bytes() == (two / name).read_bytes()


def test_missing_file_and_required_columns_fail_without_success_workbook(tmp_path):
    with pytest.raises(WorkflowError, match="missing"):
        run_workflow(CONFIG, tmp_path / "empty", tmp_path / "out")
    shutil.copytree(INPUT, tmp_path / "input")
    (tmp_path / "input/orders.csv").write_text("id,date\n1,2026-11-30\n")
    with pytest.raises(WorkflowError, match="required columns missing"):
        run_workflow(CONFIG, tmp_path / "input", tmp_path / "bad")
    assert not (tmp_path / "bad/workflow_report.xlsx").exists()


def test_bad_configuration_fails_validation(tmp_path):
    path = tmp_path / "bad.yml"
    path.write_text("version: 9\nsources: []")
    with pytest.raises(ConfigurationError):
        load_config(path)


def test_alias_schema_drift_and_mixed_date_formats():
    assert parse_date("30-Nov-2026", ["%Y-%m-%d", "%d-%b-%Y"]) == "2026-11-30"
    assert parse_date("not a date", ["%Y-%m-%d"]) is None
    config = load_config(CONFIG)
    assert "order_number" in config["sources"]["orders"]["aliases"]["order_id"]


def test_xlsx_input_adapter_preserves_text_identifier(tmp_path):
    frame = pd.DataFrame({"Order ID": ["000007"], "Order Date": ["2026-11-30"]})
    source = tmp_path / "source.xlsx"
    frame.to_excel(source, index=False)
    original_bytes = source.read_bytes()
    from reliable_data_workflow.inputs import read_table

    assert read_table(source).iloc[0, 0] == "000007"
    assert source.read_bytes() == original_bytes

import csv
import json
import shutil
import time
from decimal import Decimal
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pandas as pd
import pytest
from openpyxl import load_workbook

from reliable_data_workflow.config import ConfigurationError, load_config
from reliable_data_workflow.inputs import InputError, read_table
from reliable_data_workflow.normalize import normalize_columns, parse_date, parse_money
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
    with (tmp_path / "exceptions.csv").open(encoding="utf-8-sig", newline="") as handle:
        payment_duplicates = [
            row
            for row in csv.DictReader(handle)
            if row["source"] == "payments" and row["reason_code"] == "EXACT_DUPLICATE"
        ]
    assert "after configured normalization" in payment_duplicates[0]["explanation"]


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
    summary_header = book["Summary"]["A8"]
    assert summary_header.font.bold
    assert summary_header.font.color.rgb.endswith("FFFFFF")
    assert summary_header.fill.fgColor.rgb.endswith("244A64")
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
    status_column = headers.index("fulfillment_result") + 1
    not_shipped_row = next(
        row
        for row in book["Reconciled Orders"].iter_rows(min_row=2)
        if row[status_column - 1].value == "not_shipped"
    )
    assert not_shipped_row[status_column - 1].fill.fgColor.rgb.endswith("FCE4D6")


def test_fixed_run_core_outputs_are_deterministic(tmp_path):
    one, two = tmp_path / "one", tmp_path / "two"
    start_second = int(time.time())
    run_workflow(CONFIG, INPUT, one, "same", "2026-12-01T12:00:00Z")
    time.sleep(1.1)
    run_workflow(CONFIG, INPUT, two, "same", "2026-12-01T12:00:00Z")
    assert int(time.time()) > start_second
    with ZipFile(one / "workflow_report.xlsx") as workbook_zip:
        core = ET.fromstring(workbook_zip.read("docProps/core.xml"))
    dcterms = "http://purl.org/dc/terms/"
    assert core.find(f"{{{dcterms}}}created").text == "2026-12-01T12:00:00Z"
    assert core.find(f"{{{dcterms}}}modified").text == "2026-12-01T12:00:00Z"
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
    assert read_table(source).iloc[0, 0] == "000007"
    assert source.read_bytes() == original_bytes


def _write_headers(path: Path, headers: list[object]) -> None:
    if path.suffix == ".csv":
        with path.open("w", encoding="utf-8", newline="") as handle:
            csv.writer(handle).writerow(headers)
    else:
        from openpyxl import Workbook

        workbook = Workbook()
        workbook.active.append(headers)
        workbook.save(path)
        workbook.close()


@pytest.mark.parametrize("extension", ["csv", "xlsx"])
@pytest.mark.parametrize(
    ("headers", "message"),
    [
        (["Order ID", "", "Date"], "blank"),
        (["Order ID", "Order ID", "Date"], "exact duplicate"),
    ],
)
def test_raw_headers_reject_blank_and_exact_duplicate_for_csv_and_xlsx(
    tmp_path, extension, headers, message
):
    path = tmp_path / f"input.{extension}"
    _write_headers(path, headers)
    with pytest.raises(InputError, match=message):
        read_table(path)


@pytest.mark.parametrize("extension", ["csv", "xlsx"])
def test_distinct_aliases_mapping_to_same_column_are_rejected(tmp_path, extension):
    path = tmp_path / f"input.{extension}"
    headers = ["Order ID", "order_number", "Ordered At", "Customer", "Email Address", "Order Total"]
    _write_headers(path, headers)
    with pytest.raises(ValueError, match="Multiple input columns map to order_id"):
        normalize_columns(read_table(path), load_config(CONFIG)["sources"]["orders"]["aliases"])


def test_invalid_sibling_blocks_valid_same_key_rows_from_reconciliation(tmp_path):
    input_copy = tmp_path / "input"
    shutil.copytree(INPUT, input_copy)
    with (input_copy / "orders.csv").open("a", encoding="utf-8") as handle:
        handle.write(
            "000101,2026-11-30,Mallow & Moss,orders@mallow-moss.example,broken,"
            '"1 Storybook Lane, Fern Hollow"\n'
        )
    output = tmp_path / "output"
    result = run_workflow(CONFIG, input_copy, output, "invalid-sibling")
    assert result["source_counts"]["orders"]["conflicting"] == 4
    assert result["source_counts"]["orders"]["invalid"] == 4
    assert result["source_counts"]["orders"]["duplicate"] == 0
    with (output / "normalized_orders.csv").open(encoding="utf-8-sig", newline="") as handle:
        rows = list(csv.DictReader(handle))
    assert "000101" not in [row["order_id"] for row in rows]
    with (output / "exceptions.csv").open(encoding="utf-8-sig", newline="") as handle:
        exceptions = list(csv.DictReader(handle))
    keyed = [
        row for row in exceptions if row["source"] == "orders" and row["record_key"] == "000101"
    ]
    assert [row["reason_code"] for row in keyed].count("SAME_KEY_CONFLICT") == 2
    assert [row["reason_code"] for row in keyed].count("INVALID_MONEY") == 1
    assert all(
        counts["accounted"] == counts["source_rows"] for counts in result["source_counts"].values()
    )


def test_failed_reporting_discards_staging_and_preserves_previous_completed_run(
    tmp_path, monkeypatch, capsys
):
    import reliable_data_workflow.workflow as workflow_module
    from reliable_data_workflow.cli import main

    output = tmp_path / "managed-output"
    run_workflow(CONFIG, INPUT, output, "prior", "2026-12-01T12:00:00Z")
    before = {path.name: path.read_bytes() for path in output.iterdir()}
    real_writer = workflow_module.write_outputs

    def fail_after_writing(*args, **kwargs):
        real_writer(*args, **kwargs)
        raise OSError("simulated reporting failure")

    monkeypatch.setattr(workflow_module, "write_outputs", fail_after_writing)
    status = main(
        [
            "run",
            "--config",
            str(CONFIG),
            "--input",
            str(INPUT),
            "--output",
            str(output),
            "--run-id",
            "replacement",
            "--as-of",
            "2026-12-01T12:00:00Z",
        ]
    )
    captured = capsys.readouterr()
    assert status != 0
    assert "Run replacement failed" in captured.err
    assert "previous completed outputs were preserved" in captured.err
    assert "Completed run replacement" not in captured.out + captured.err
    assert before == {path.name: path.read_bytes() for path in output.iterdir()}
    assert not (output / "workflow-replacement.log").exists()
    assert not list(tmp_path.glob(".managed-output.staging-*"))
    assert not list(tmp_path.glob(".managed-output.backup-*"))


def test_failed_reporting_without_prior_output_leaves_no_partial_files(
    tmp_path, monkeypatch, capsys
):
    import reliable_data_workflow.workflow as workflow_module
    from reliable_data_workflow.cli import main

    output = tmp_path / "new-output"
    real_writer = workflow_module.write_outputs

    def fail_after_writing(*args, **kwargs):
        real_writer(*args, **kwargs)
        raise OSError("simulated reporting failure")

    monkeypatch.setattr(workflow_module, "write_outputs", fail_after_writing)
    status = main(
        [
            "run",
            "--config",
            str(CONFIG),
            "--input",
            str(INPUT),
            "--output",
            str(output),
            "--run-id",
            "fresh-failure",
        ]
    )
    captured = capsys.readouterr()
    assert status != 0
    assert "Run fresh-failure failed" in captured.err
    assert "previous completed outputs were preserved" in captured.err
    assert "Completed run fresh-failure" not in captured.out + captured.err
    assert not output.exists()
    assert not list(tmp_path.glob(".new-output.staging-*"))
    assert not list(tmp_path.glob("workflow-fresh-failure.log"))


def test_unmanaged_output_files_are_never_deleted(tmp_path):
    output = tmp_path / "user-output"
    output.mkdir()
    unrelated = output / "notes.txt"
    unrelated.write_text("keep this user file\n", encoding="utf-8")
    with pytest.raises(WorkflowError, match="refusing to replace"):
        run_workflow(CONFIG, INPUT, output, "managed-check")
    assert unrelated.read_text(encoding="utf-8") == "keep this user file\n"
    assert sorted(path.name for path in output.iterdir()) == ["notes.txt"]
    assert not list(tmp_path.glob(".user-output.staging-*"))

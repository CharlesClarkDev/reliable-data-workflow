"""CSV, JSON-adjacent, and readable Excel output writers."""

from datetime import UTC, datetime
from decimal import Decimal
from pathlib import Path
from typing import Any

# Trusted provenance: this parser is used only for metadata in the current run's generated workbook.
from xml.etree import ElementTree as ET  # nosec B405
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


def safe_cell(value: Any, numeric_money: bool = False) -> Any:
    """Prefix spreadsheet formula-like untrusted text while retaining numeric values."""
    if isinstance(value, str) and value.lstrip().startswith(("=", "+", "-", "@", "\t", "\r")):
        return "'" + value
    if isinstance(value, Decimal):
        return float(value) if numeric_money else format(value, ".2f")
    return value


def _clean_frame(frame: pd.DataFrame, numeric_money: bool = False) -> pd.DataFrame:
    return frame.map(lambda value: safe_cell(value, numeric_money=numeric_money))


def write_outputs(
    output_dir: Path,
    run_id: str,
    orders: list[dict[str, Any]],
    exceptions: list[dict[str, Any]],
    metrics: dict[str, Any],
    fixed_time: datetime,
) -> dict[str, Path]:
    output_dir.mkdir(parents=True, exist_ok=True)
    order_frame = pd.DataFrame(orders)
    exception_frame = pd.DataFrame(
        exceptions, columns=["source", "source_row", "record_key", "reason_code", "explanation"]
    )
    order_path = output_dir / "normalized_orders.csv"
    exception_path = output_dir / "exceptions.csv"
    _clean_frame(order_frame).to_csv(order_path, index=False, encoding="utf-8-sig")
    _clean_frame(exception_frame).to_csv(exception_path, index=False, encoding="utf-8-sig")

    workbook_path = output_dir / "workflow_report.xlsx"
    with pd.ExcelWriter(workbook_path, engine="openpyxl") as writer:
        writer.book.properties.created = fixed_time.replace(tzinfo=None)
        writer.book.properties.modified = fixed_time.replace(tzinfo=None)
        summary_rows = [
            ["Reliable Data Workflow", "Synthetic demonstration run"],
            ["Run ID", metrics["run_id"]],
            ["As of (UTC)", metrics["timestamp_utc"]],
            ["Orders total", float(metrics["orders_total"])],
            ["Paid total", float(metrics["paid_total"])],
            ["Accepted orders", metrics["accepted_order_count"]],
            ["Exceptions", len(exceptions)],
            ["Source", "Rows", "Accepted", "Duplicates", "Invalid", "Conflicting", "Unmatched"],
        ]
        for source, counts in metrics["source_counts"].items():
            summary_rows.append(
                [
                    source.title(),
                    counts["source_rows"],
                    counts["accepted"],
                    counts["duplicate"],
                    counts["invalid"],
                    counts["conflicting"],
                    counts["unmatched"],
                ]
            )
        summary_rows = [row + [""] * (7 - len(row)) for row in summary_rows]
        pd.DataFrame(summary_rows).to_excel(writer, index=False, header=False, sheet_name="Summary")
        excel_orders = order_frame.copy()
        for column in ("order_date",):
            if column in excel_orders:
                excel_orders[column] = pd.to_datetime(
                    excel_orders[column], format="%Y-%m-%d"
                ).dt.date
        _clean_frame(excel_orders, numeric_money=True).to_excel(
            writer, index=False, sheet_name="Reconciled Orders"
        )
        _clean_frame(exception_frame).to_excel(writer, index=False, sheet_name="Exceptions")
        metadata = pd.DataFrame(
            [
                ["Run ID", metrics["run_id"]],
                ["Timestamp UTC", metrics["timestamp_utc"]],
                ["Input rows", sum(metrics["input_row_counts"].values())],
                ["Deterministic inputs", "Yes when run ID and source files are fixed"],
            ],
            columns=["Property", "Value"],
        )
        metadata.to_excel(writer, index=False, sheet_name="Run Metadata")
        workbook = writer.book
        for sheet in workbook.worksheets:
            sheet.freeze_panes = "A2" if sheet.title != "Summary" else "A8"
            sheet.auto_filter.ref = sheet.dimensions if sheet.title != "Summary" else "A8:G11"
            for cell in sheet[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="244A64")
                cell.alignment = Alignment(vertical="center")
            for column_cells in sheet.columns:
                letter = get_column_letter(column_cells[0].column)
                width = min(
                    48,
                    max(
                        12,
                        max((len(str(cell.value or "")) for cell in column_cells[:100]), default=10)
                        + 2,
                    ),
                )
                sheet.column_dimensions[letter].width = width
            if sheet.title == "Summary":
                sheet["A1"].font = Font(bold=True, size=16, color="FFFFFF")
                sheet.row_dimensions[1].height = 28
                for cell in sheet[8]:
                    cell.font = Font(bold=True, color="FFFFFF")
                    cell.fill = PatternFill("solid", fgColor="244A64")
                    cell.alignment = Alignment(vertical="center")
                for cell in ("B4", "B5"):
                    sheet[cell].number_format = '"$"#,##0.00;[Red]("$"#,##0.00)'
            if sheet.title == "Reconciled Orders":
                headers = [cell.value for cell in sheet[1]]
                if "order_date" in headers:
                    date_column = headers.index("order_date") + 1
                    for cells in sheet.iter_cols(
                        min_col=date_column, max_col=date_column, min_row=2
                    ):
                        for cell in cells:
                            cell.number_format = "yyyy-mm-dd"
                for row in sheet.iter_rows(min_row=2):
                    for cell in row:
                        if cell.value in {
                            "amount_mismatch",
                            "missing_fulfillment",
                            "no_payment",
                            "not_shipped",
                        }:
                            cell.fill = PatternFill("solid", fgColor="FCE4D6")
                for col in ("total", "paid_total"):
                    if col in [cell.value for cell in sheet[1]]:
                        idx = [cell.value for cell in sheet[1]].index(col) + 1
                        for cells in sheet.iter_cols(min_col=idx, max_col=idx, min_row=2):
                            for cell in cells:
                                cell.number_format = '"$"#,##0.00;[Red]("$"#,##0.00)'
    # XLSX is a ZIP container; normalize member timestamps so a fixed run is byte-stable.
    normalized_path = workbook_path.with_suffix(".normalized.xlsx")
    timestamp = fixed_time.astimezone(UTC).isoformat().replace("+00:00", "Z")
    namespaces = {
        "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
        "dc": "http://purl.org/dc/elements/1.1/",
        "dcterms": "http://purl.org/dc/terms/",
        "dcmitype": "http://purl.org/dc/dcmitype/",
        "xsi": "http://www.w3.org/2001/XMLSchema-instance",
    }
    for prefix, namespace in namespaces.items():
        ET.register_namespace(prefix, namespace)
    with (
        ZipFile(workbook_path, "r") as source,
        ZipFile(normalized_path, "w", compression=ZIP_DEFLATED, compresslevel=9) as target,
    ):
        for name in sorted(source.namelist()):
            info = ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0))
            info.compress_type = ZIP_DEFLATED
            info.external_attr = source.getinfo(name).external_attr
            content = source.read(name)
            if name == "docProps/core.xml":
                # Trusted provenance: content is core.xml from the workbook generated above.
                root = ET.fromstring(content)  # nosec B314
                for field in ("created", "modified"):
                    element = root.find(f"{{{namespaces['dcterms']}}}{field}")
                    if element is None:
                        raise ValueError(f"Workbook core properties are missing {field} metadata.")
                    element.text = timestamp
                content = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            target.writestr(info, content, compress_type=ZIP_DEFLATED, compresslevel=9)
    normalized_path.replace(workbook_path)
    with ZipFile(workbook_path) as workbook_zip:
        if workbook_zip.testzip() is not None:
            raise ValueError("Generated workbook failed ZIP integrity validation.")
    return {
        "normalized_orders": order_path,
        "exceptions": exception_path,
        "workbook": workbook_path,
    }

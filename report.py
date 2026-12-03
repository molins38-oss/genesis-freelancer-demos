"""Consolidate the synthetic CSV and Excel fixtures into a reviewable workbook."""
import argparse
import csv
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill


FIELDS = ["Order ID", "Order Date", "Category", "Amount"]


def read_input(path):
    if path.suffix.lower() == ".csv":
        with path.open(encoding="utf-8-sig", newline="") as stream:
            yield from csv.reader(stream)
    elif path.suffix.lower() == ".xlsx":
        book = load_workbook(path, read_only=True, data_only=True)
        try:
            yield from book.active.values
        finally:
            book.close()
    else:
        raise ValueError(f"Unsupported input format: {path.suffix}")


def normalize_date(value):
    if isinstance(value, datetime):
        return value.date()
    for pattern in ("%Y-%m-%d", "%m/%d/%Y"):
        try:
            return datetime.strptime(str(value).strip(), pattern).date()
        except ValueError:
            continue
    raise ValueError("Invalid order date")


def consolidate(paths):
    orders = {}
    log = []
    for path in paths:
        records = iter(read_input(path))
        if list(next(records, ())) != FIELDS:
            raise ValueError(f"Unexpected headers in {path.name}")
        for line, row in enumerate(records, 2):
            if not any(v is not None and v != "" for v in row):
                continue
            key = str(row[0] or "").strip()
            location = (key, path.name, line)
            try:
                if len(row) != 4 or not key:
                    raise ValueError("Missing order ID or invalid column count")
                day = normalize_date(row[1])
                category = str(row[2] or "").strip()
                amount = Decimal(str(row[3]))
                if not amount.is_finite() or amount != amount.quantize(Decimal(".01")):
                    raise ValueError("Amount requires at most two decimal places")
            except (ValueError, InvalidOperation) as error:
                log.append((*location, "Excluded", str(error) if isinstance(error, ValueError) else "Invalid amount"))
                continue
            normalized = (day, category or "Unassigned", amount)
            if key in orders:
                duplicate = orders[key][:3] == normalized
                log.append((*location, "Removed" if duplicate else "Excluded",
                            "Exact duplicate after normalization" if duplicate else "Conflicting order ID"))
                continue
            orders[key] = (*normalized, path.name, line)
            if not category:
                log.append((*location, "Retained", "Blank category mapped to Unassigned"))
    return orders, log


def build_report(paths, output):
    orders, log = consolidate(paths)
    if not orders:
        raise ValueError("No valid orders to report")
    book = Workbook()
    summary = book.active
    summary.title = "Summary"
    master = book.create_sheet("Master orders")
    audit = book.create_sheet("Import log")
    summary.append(["Category", "Orders", "Sales (USD)"])
    master.append([*FIELDS[:3], "Amount (USD)", "Source file", "Source row"])
    audit.append(["Order ID", "Source file", "Source row", "Result", "Reason"])
    for key, record in sorted(orders.items(), key=lambda entry: (entry[1][0], entry[0])):
        master.append([key, *record])
    for entry in log:
        audit.append(entry)
    for category in sorted({item[1] for item in orders.values()}):
        row = summary.max_row + 1
        last = master.max_row
        summary.append([category, f"=COUNTIF('Master orders'!C2:C{last},A{row})",
                        f"=SUMIF('Master orders'!C2:C{last},A{row},'Master orders'!D2:D{last})"])
    last_category = summary.max_row
    summary.append(["Total", f"=SUM(B2:B{last_category})", f"=SUM(C2:C{last_category})"])
    chart = BarChart()
    chart.title = "Sales by category (USD)"
    chart.y_axis.title = "USD"
    chart.add_data(Reference(summary, min_col=3, min_row=1, max_row=last_category), titles_from_data=True)
    chart.set_categories(Reference(summary, min_col=1, min_row=2, max_row=last_category))
    chart.legend = None
    summary.add_chart(chart, "E2")
    for sheet, widths in ((summary, (20, 12, 17)), (master, (15, 17, 19, 16, 28, 14)),
                          (audit, (15, 28, 14, 14, 43))):
        sheet.sheet_view.showGridLines = False
        for cell, width in zip(sheet[1], widths):
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="233B50")
            sheet.column_dimensions[cell.column_letter].width = width
        if sheet != summary:
            sheet.auto_filter.ref = sheet.dimensions
            sheet.freeze_panes = "A2"
    for row in master.iter_rows(min_row=2):
        row[1].number_format = "yyyy-mm-dd"
        row[3].number_format = '"$"#,##0.00'
        for cell in (row[0], row[2], row[4]):
            cell.data_type = "s"
    for row in audit.iter_rows(min_row=2):
        for cell in (row[0], row[1], row[3], row[4]):
            cell.data_type = "s"
    for row in summary.iter_rows(min_row=2):
        row[0].data_type = "s"
        row[2].number_format = '"$"#,##0.00'
    output.parent.mkdir(parents=True, exist_ok=True)
    book.save(output)
    return len(orders), sum((row[2] for row in orders.values()), Decimal(0)), len(log)


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("inputs", type=Path, nargs="+")
    cli.add_argument("--output", required=True, type=Path)
    options = cli.parse_args()
    count, total, events = build_report(options.inputs, options.output)
    print(f"Generated report: {count} orders, USD {total:,.2f}, {events} import log entries")

"""Python migration of legacy_report.bas (BuildMonthlyReport).

Same behavior as the VBA macro -- reads a raw sheet, aggregates revenue and
units by month, writes a formatted summary sheet with a grand total -- but
testable, headless (no Excel install needed), and safe to run on a server.

Usage:
    python migrated.py workbook_with_rawdata.xlsx [--out monthly_report.xlsx]
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

RAW_SHEET = "RawData"
RPT_SHEET = "Report"
DATE_FORMATS = ("%Y-%m-%d", "%m/%d/%Y", "%d-%b-%Y")


@dataclass
class MonthTotals:
    units: int = 0
    revenue: float = 0.0


def _coerce_date(value: object) -> date | None:
    """VBA's IsDate/CDate equivalent for the values openpyxl hands back."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        for fmt in DATE_FORMATS:
            try:
                return datetime.strptime(value.strip(), fmt).date()
            except ValueError:
                continue
    return None


def _coerce_price(value: object) -> float:
    """Val(Replace(Replace(...,'$',''),',','')) equivalent."""
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        try:
            return float(value.replace("$", "").replace(",", "").strip())
        except ValueError:
            return 0.0
    return 0.0


def aggregate_months(rows: list[tuple]) -> dict[str, MonthTotals]:
    """Replicates the macro's row loop, including its skip rules."""
    totals: dict[str, MonthTotals] = {}
    for row in rows:
        order_date = _coerce_date(row[1] if len(row) > 1 else None)
        product = str(row[3] or "").strip() if len(row) > 3 else ""
        if order_date is None or not product:
            continue
        try:
            qty = int(row[4]) if len(row) > 4 and row[4] is not None else 0
        except (TypeError, ValueError):
            qty = 0
        price = _coerce_price(row[5] if len(row) > 5 else None)
        if qty <= 0 or price <= 0:
            continue
        key = order_date.strftime("%Y-%m")
        bucket = totals.setdefault(key, MonthTotals())
        bucket.units += qty
        bucket.revenue += price * qty
    return totals


def write_report(totals: dict[str, MonthTotals], wb: openpyxl.Workbook) -> None:
    if RPT_SHEET in wb.sheetnames:
        del wb[RPT_SHEET]
    ws = wb.create_sheet(RPT_SHEET)

    ws["A1"] = "Monthly Sales Summary"
    ws["A1"].font = Font(bold=True, size=14)

    header_fill = PatternFill("solid", fgColor="1F4E79")
    for col, name in enumerate(("Month", "Units", "Revenue"), start=1):
        cell = ws.cell(row=3, column=col, value=name)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill

    row = 4
    for month in sorted(totals):
        ws.cell(row=row, column=1, value=month)
        ws.cell(row=row, column=2, value=totals[month].units)
        rev = ws.cell(row=row, column=3, value=round(totals[month].revenue, 2))
        rev.number_format = "$#,##0.00"
        row += 1

    ws.cell(row=row, column=1, value="TOTAL").font = Font(bold=True)
    total_cell = ws.cell(row=row, column=3, value=f"=SUM(C4:C{row - 1})")
    total_cell.number_format = "$#,##0.00"
    double_top = Border(top=Side(style="double"))
    for col in range(1, 4):
        ws.cell(row=row, column=col).border = double_top

    for col in range(1, 4):
        ws.column_dimensions[get_column_letter(col)].width = 14


def main() -> None:
    parser = argparse.ArgumentParser(description="Build the monthly summary (VBA migration).")
    parser.add_argument("workbook", type=Path, help="Workbook containing a 'RawData' sheet")
    parser.add_argument("--out", type=Path, default=None, help="Output path (default: in place)")
    args = parser.parse_args()

    wb = openpyxl.load_workbook(args.workbook)
    raw = wb[RAW_SHEET]
    rows = [tuple(r) for r in raw.iter_rows(min_row=2, values_only=True)]
    totals = aggregate_months(rows)
    write_report(totals, wb)

    out = args.out or args.workbook
    wb.save(out)
    print(f"Report built: {len(totals)} months -> {out}")


if __name__ == "__main__":
    main()

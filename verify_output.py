"""Re-open the generated workbook with openpyxl and assert it matches the source data.

Independent read-back check: sheet inventory, KPI cell values recomputed from the
CSV, table presence, row counts, and embedded chart XML.
"""

from __future__ import annotations

import sys
import zipfile
from pathlib import Path

import openpyxl

from report_engine.analytics import compute_kpis
from report_engine.cleaning import clean_rows, load_config, read_raw_rows
from report_engine.workbook import (
    KPI_CELLS,
    SHEET_DATA,
    SHEET_MONTH,
    SHEET_PRODUCT,
    SHEET_QUALITY,
    SHEET_REGION,
    SHEET_SUMMARY,
)

EXPECTED_SHEETS = [SHEET_SUMMARY, SHEET_DATA, SHEET_MONTH, SHEET_REGION, SHEET_PRODUCT, SHEET_QUALITY]


def verify(csv_path: Path, config_path: Path, xlsx_path: Path) -> int:
    config = load_config(config_path)
    orders, issues = clean_rows(read_raw_rows(csv_path), config)
    kpis = compute_kpis(orders, top_n=config.get("top_n", 5))

    wb = openpyxl.load_workbook(xlsx_path)
    failures: list[str] = []

    def check(label: str, ok: bool, detail: str = "") -> None:
        print(f"  [{'PASS' if ok else 'FAIL'}] {label}" + (f" -- {detail}" if detail else ""))
        if not ok:
            failures.append(label)

    print(f"Verifying {xlsx_path}")
    check("sheet inventory", wb.sheetnames == EXPECTED_SHEETS, f"{wb.sheetnames}")

    summary = wb[SHEET_SUMMARY]
    check(
        "KPI: total revenue",
        abs(float(summary[KPI_CELLS["total_revenue"]].value) - kpis.total_revenue) < 0.01,
        f"cell={summary[KPI_CELLS['total_revenue']].value} expected={kpis.total_revenue}",
    )
    check(
        "KPI: order count",
        summary[KPI_CELLS["order_count"]].value == kpis.order_count,
        f"cell={summary[KPI_CELLS['order_count']].value} expected={kpis.order_count}",
    )
    check(
        "KPI: avg order value",
        abs(float(summary[KPI_CELLS["aov"]].value) - kpis.aov) < 0.01,
        f"cell={summary[KPI_CELLS['aov']].value} expected={kpis.aov}",
    )
    check(
        "KPI: best month",
        summary[KPI_CELLS["best_month"]].value == kpis.best_month,
        f"cell={summary[KPI_CELLS['best_month']].value}",
    )
    if kpis.mom_growth is not None:
        check(
            "KPI: MoM growth",
            abs(float(summary[KPI_CELLS["mom_growth"]].value) - kpis.mom_growth) < 0.0001,
            f"cell={summary[KPI_CELLS['mom_growth']].value} expected={kpis.mom_growth}",
        )

    data_ws = wb[SHEET_DATA]
    check(
        "Clean Data row count",
        data_ws.max_row == len(orders) + 1,
        f"rows={data_ws.max_row - 1} expected={len(orders)}",
    )
    check("Clean Data is an Excel table", "CleanData" in data_ws.tables)
    check("Quality log table present", "QualityLog" in wb[SHEET_QUALITY].tables)
    check("issues were logged", len(issues) > 0, f"{len(issues)} issues")

    with zipfile.ZipFile(xlsx_path) as zf:
        chart_parts = [n for n in zf.namelist() if n.startswith("xl/charts/chart")]
    check("embedded charts (>=2)", len(chart_parts) >= 2, f"{len(chart_parts)} chart XML parts")

    month_rev = sum(
        row[3].value for row in wb[SHEET_MONTH].iter_rows(min_row=2) if row[3].value is not None
    )
    check(
        "By Month revenue reconciles",
        abs(month_rev - kpis.total_revenue) < 0.05,
        f"pivot total={round(month_rev, 2)}",
    )

    if failures:
        print(f"\n{len(failures)} check(s) FAILED")
        return 1
    print("\nAll checks passed.")
    return 0


if __name__ == "__main__":
    root = Path(__file__).parent
    sys.exit(
        verify(
            root / "data" / "sample_sales_messy.csv",
            root / "report_config.json",
            root / "demo_output" / "sales_report.xlsx",
        )
    )

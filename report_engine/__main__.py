"""CLI entry point: python -m report_engine <input.csv> [--config X] [--out Y]"""

from __future__ import annotations

import argparse
from pathlib import Path

from .cleaning import clean_rows, load_config, read_raw_rows
from .workbook import build_workbook


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(
        prog="report_engine",
        description="Turn a messy sales CSV into a polished multi-sheet Excel report.",
    )
    parser.add_argument("csv_path", type=Path, help="Raw input CSV")
    parser.add_argument("--config", type=Path, default=Path("report_config.json"))
    parser.add_argument("--out", type=Path, default=Path("demo_output/sales_report.xlsx"))
    args = parser.parse_args(argv)

    config = load_config(args.config)
    raw_rows = read_raw_rows(args.csv_path)
    orders, issues = clean_rows(raw_rows, config)
    kpis = build_workbook(orders, issues, config, args.out)

    print(f"Read     : {len(raw_rows)} raw rows from {args.csv_path}")
    print(f"Cleaned  : {len(orders)} orders kept, {len(issues)} issues logged")
    print(f"Revenue  : ${kpis.total_revenue:,.2f}  |  AOV ${kpis.aov:,.2f}  |  best month {kpis.best_month}")
    print(f"Workbook : {args.out}")


if __name__ == "__main__":
    main()

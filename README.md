# excel-report-engine

[![tests](https://github.com/whaleclap/excel-report-engine/actions/workflows/ci.yml/badge.svg)](https://github.com/whaleclap/excel-report-engine/actions)

Turns a messy raw sales/transactions CSV into a polished, multi-sheet Excel
workbook â€” cleaned data, KPIs, native Excel charts, pivot-style breakdowns,
and a full audit trail of every data problem found and fixed.

Built as a reusable, config-driven tool: point it at any CSV, describe the
columns in a small JSON config, get a client-ready report.

## What you get

| Sheet | Contents |
|---|---|
| **Executive Summary** | Total revenue, orders, AOV, best month, MoM growth â€” formatted KPI cells with conditional formatting, top-products data bars, a native column chart (monthly revenue) and pie chart (region share) |
| **Clean Data** | The deduped/normalized dataset as a proper Excel table (filterable, frozen header) |
| **By Month / By Region / By Product** | Pivot-style breakdowns: orders, units, revenue, AOV, with revenue data bars |
| **Data Quality** | Issue-type counts plus a row-by-row log: what was wrong, where, and what the engine did about it |

## Quickstart

```
pip install -r requirements.txt

# 1. generate the synthetic demo CSV (~2,000 deliberately messy rows, fixed seed)
python generate_sample.py

# 2. build the workbook
python -m report_engine data\sample_sales_messy.csv --config report_config.json --out demo_output\sales_report.xlsx

# 3. independent read-back verification (openpyxl re-opens the file and checks it)
python verify_output.py

# 4. unit tests for the cleaning functions
python -m pytest -q
```

The committed `demo_output/sales_report.xlsx` is the artifact produced by
exactly these commands. All sample data is synthetic.

## What the Data Quality sheet catches

- **Exact duplicate rows** â€” dropped, first occurrence kept, source row logged
- **Dates in three formats** (`2025-03-14`, `03/14/2025`, `14-Mar-2025`) â€” normalized to real Excel dates; unparseable dates drop the row
- **Currency strings** (`"$1,234.56"`, `"USD 99.95"`, `"(45.00)"`) â€” parsed to numbers
- **Stray whitespace** and inconsistent casing (`" north "` â†’ `North`) â€” trimmed and canonicalized
- **Missing values** â€” missing region becomes `Unknown`; missing date/price drops the row (logged either way)
- **Impossible values** â€” negative quantities, absurd prices outside the configured plausible range â€” dropped and logged

Every action lands in the log with the CSV row number, the original value, and
what was done, so nothing is silently "fixed".

## Configuration

`report_config.json` maps your CSV's headers to the fields the engine needs,
and sets validation ranges â€” no code changes to point it at a new export:

```json
{
    "column_map": { "order_id": "Order ID", "order_date": "Date", "...": "..." },
    "date_formats": ["%Y-%m-%d", "%m/%d/%Y", "%d-%b-%Y"],
    "canonical_regions": ["North", "South", "East", "West"],
    "quantity_range": [1, 500],
    "unit_price_range": [0.01, 10000.0]
}
```

## VBA migration sample

`vba_migration/` contains a realistic legacy macro (`legacy_report.bas`), its
clean Python equivalent (`migrated.py`), and `MIGRATION_NOTES.md` with a
construct-by-construct mapping â€” a worked example of moving old Excel
automation to headless, testable, server-friendly Python.

## Screenshots

To capture portfolio images: open `demo_output/sales_report.xlsx` in Excel,
set zoom to 100%, and screenshot (Win+Shift+S) the Executive Summary (KPIs +
both charts in frame), the Data Quality sheet (counts block + top of the log),
and the Clean Data table. Crop to the sheet area; PNG.

## Project layout

```
report_engine/          the engine (cleaning, analytics, workbook writer, CLI)
generate_sample.py      deterministic messy-CSV generator (synthetic data)
report_config.json      column mapping + validation config
verify_output.py        read-back verification of the built workbook
tests/                  unit tests + CSV fixture for the cleaning pipeline
vba_migration/          legacy VBA macro + Python migration + notes
demo_output/            the generated demo workbook
```

## License

MIT â€” see [LICENSE](LICENSE).


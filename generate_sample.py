"""Generate a deterministic, deliberately messy sales CSV for demoing the report engine.

All data is SYNTHETIC — company, product, and order values are invented.
The same seed always produces the same file, so the demo workbook is reproducible.
"""

from __future__ import annotations

import csv
import json
import random
from datetime import date, timedelta
from pathlib import Path

SEED = 42
BASE_ROWS = 1_900
DUPLICATE_ROWS = 70
OUT_PATH = Path(__file__).parent / "data" / "sample_sales_messy.csv"
CONFIG_PATH = Path(__file__).parent / "report_config.json"

PRODUCTS: list[tuple[str, float]] = [
    ("Acme Widget", 24.99),
    ("Turbo Gasket", 12.50),
    ("Hyperflux Coil", 149.00),
    ("Mono Bracket", 8.75),
    ("Quantum Bearing", 63.20),
    ("Delta Valve", 41.00),
    ("Nano Sprocket", 5.99),
    ("Omega Spindle", 220.00),
    ("Pico Fastener Kit", 17.45),
    ("Vertex Manifold", 310.00),
]

REGIONS = ["North", "South", "East", "West"]

START = date(2025, 7, 1)
END = date(2026, 6, 30)


def _format_date(d: date, rng: random.Random) -> str:
    """Return the date in one of three real-world formats seen in exported data."""
    style = rng.randrange(3)
    if style == 0:
        return d.strftime("%Y-%m-%d")
    if style == 1:
        return d.strftime("%m/%d/%Y")
    return d.strftime("%d-%b-%Y")


def _format_price(value: float, rng: random.Random) -> str:
    if rng.random() < 0.55:
        return f"${value:,.2f}"
    return f"{value:.2f}"


def _mess_text(value: str, rng: random.Random) -> str:
    roll = rng.random()
    if roll < 0.04:
        return f"  {value}"
    if roll < 0.08:
        return f"{value}   "
    if roll < 0.11:
        return value.upper()
    if roll < 0.14:
        return value.lower()
    return value


def build_rows() -> list[dict[str, str]]:
    rng = random.Random(SEED)
    span = (END - START).days
    rows: list[dict[str, str]] = []

    for i in range(BASE_ROWS):
        d = START + timedelta(days=rng.randrange(span + 1))
        product, base_price = rng.choice(PRODUCTS)
        price = round(base_price * rng.uniform(0.9, 1.15), 2)
        qty = rng.randint(1, 20)
        rows.append(
            {
                "Order ID": f"SO-{10001 + i}",
                "Date": _format_date(d, rng),
                "Region": _mess_text(rng.choice(REGIONS), rng),
                "Product": _mess_text(product, rng),
                "Qty": str(qty),
                "Unit Price": _format_price(price, rng),
            }
        )

    # Targeted dirt: missing values
    for idx in rng.sample(range(BASE_ROWS), 20):
        rows[idx]["Region"] = ""
    for idx in rng.sample(range(BASE_ROWS), 15):
        rows[idx]["Unit Price"] = ""
    for idx in rng.sample(range(BASE_ROWS), 10):
        rows[idx]["Date"] = ""

    # Impossible values
    for idx in rng.sample(range(BASE_ROWS), 12):
        rows[idx]["Qty"] = str(-rng.randint(1, 9))
    for idx in rng.sample(range(BASE_ROWS), 8):
        rows[idx]["Unit Price"] = f"${rng.randint(100_000, 999_999):,}.00"

    # Unparseable dates
    bad_dates = ["2025-13-45", "31/31/2025", "99-Xyz-2025", "not a date", "2025/14/01", "00-00-0000"]
    for idx, bad in zip(rng.sample(range(BASE_ROWS), len(bad_dates)), bad_dates):
        rows[idx]["Date"] = bad

    # Exact duplicate rows sprinkled back in
    for idx in rng.sample(range(BASE_ROWS), DUPLICATE_ROWS):
        rows.append(dict(rows[idx]))
    rng.shuffle(rows)
    return rows


def main() -> None:
    config = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
    headers = list(config["column_map"].values())
    rows = build_rows()

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    with OUT_PATH.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=headers)
        writer.writeheader()
        writer.writerows(rows)

    print(f"Wrote {len(rows)} synthetic rows to {OUT_PATH}")


if __name__ == "__main__":
    main()

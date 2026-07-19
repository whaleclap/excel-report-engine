"""Data cleaning: parse, normalize, and validate raw CSV rows, logging every fix."""

from __future__ import annotations

import csv
import json
import re
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any

_WS_RE = re.compile(r"\s+")
_CURRENCY_STRIP_RE = re.compile(r"[$,\s]|USD", re.IGNORECASE)


@dataclass(frozen=True)
class QualityIssue:
    csv_row: int
    column: str
    issue: str
    original: str
    action: str


@dataclass(frozen=True)
class CleanOrder:
    order_id: str
    order_date: date
    region: str
    product: str
    quantity: int
    unit_price: float

    @property
    def revenue(self) -> float:
        return round(self.quantity * self.unit_price, 2)

    @property
    def month(self) -> str:
        return self.order_date.strftime("%Y-%m")


def load_config(path: str | Path) -> dict[str, Any]:
    return json.loads(Path(path).read_text(encoding="utf-8"))


def normalize_text(value: str) -> str:
    """Trim and collapse internal whitespace."""
    return _WS_RE.sub(" ", value.strip())


def normalize_date(raw: str, formats: list[str]) -> date | None:
    """Parse a date string against the configured formats; None if nothing matches."""
    cleaned = raw.strip()
    if not cleaned:
        return None
    for fmt in formats:
        try:
            return datetime.strptime(cleaned, fmt).date()
        except ValueError:
            continue
    return None


def parse_currency(raw: str) -> float | None:
    """Parse '$1,234.56', '1234.56', or '(45.00)' (negative). None if unparseable."""
    cleaned = _CURRENCY_STRIP_RE.sub("", raw)
    negative = cleaned.startswith("(") and cleaned.endswith(")")
    if negative:
        cleaned = cleaned[1:-1]
    if not cleaned:
        return None
    try:
        value = float(cleaned)
    except ValueError:
        return None
    return -value if negative else value


def canonicalize_region(raw: str, canonical: list[str]) -> str | None:
    """Case-insensitive match against the configured region list."""
    lowered = raw.lower()
    for name in canonical:
        if lowered == name.lower():
            return name
    return None


def read_raw_rows(csv_path: str | Path) -> list[tuple[int, dict[str, str]]]:
    """Read the CSV, keeping the original 1-based file row number with each record."""
    with Path(csv_path).open(newline="", encoding="utf-8-sig") as fh:
        reader = csv.DictReader(fh)
        return [(i, row) for i, row in enumerate(reader, start=2)]


def dedupe_rows(
    rows: list[tuple[int, dict[str, str]]],
) -> tuple[list[tuple[int, dict[str, str]]], list[QualityIssue]]:
    """Drop exact duplicate records, keeping the first occurrence."""
    seen: dict[tuple[str, ...], int] = {}
    kept: list[tuple[int, dict[str, str]]] = []
    issues: list[QualityIssue] = []
    for row_no, row in rows:
        key = tuple(v.strip() for v in row.values())
        first = seen.get(key)
        if first is None:
            seen[key] = row_no
            kept.append((row_no, row))
        else:
            issues.append(
                QualityIssue(
                    csv_row=row_no,
                    column="(all)",
                    issue="duplicate row",
                    original=row.get("Order ID", "") or "(exact copy)",
                    action=f"dropped; first seen at row {first}",
                )
            )
    return kept, issues


def clean_rows(
    rows: list[tuple[int, dict[str, str]]], config: dict[str, Any]
) -> tuple[list[CleanOrder], list[QualityIssue]]:
    """Run the full per-row pipeline. Returns clean orders plus the issue log."""
    col = config["column_map"]
    formats: list[str] = config["date_formats"]
    regions: list[str] = config["canonical_regions"]
    qty_lo, qty_hi = config["quantity_range"]
    price_lo, price_hi = config["unit_price_range"]

    rows, issues = dedupe_rows(rows)
    orders: list[CleanOrder] = []

    for row_no, row in rows:
        raw_date = row.get(col["order_date"], "")
        raw_region = row.get(col["region"], "")
        raw_product = row.get(col["product"], "")
        raw_qty = row.get(col["quantity"], "")
        raw_price = row.get(col["unit_price"], "")

        def log(column: str, issue: str, original: str, action: str) -> None:
            issues.append(QualityIssue(row_no, column, issue, original, action))

        # Dates: accept 3 formats, normalize to ISO, drop unparseable
        parsed_date = normalize_date(raw_date, formats)
        if parsed_date is None:
            reason = "missing date" if not raw_date.strip() else "unparseable date"
            log(col["order_date"], reason, raw_date, "row dropped")
            continue
        if raw_date.strip() != parsed_date.isoformat():
            log(col["order_date"], "non-ISO date format", raw_date, f"normalized to {parsed_date.isoformat()}")

        # Text fields: whitespace + casing
        product = normalize_text(raw_product)
        if product != raw_product:
            log(col["product"], "stray whitespace", repr(raw_product), "trimmed")
        if not product:
            log(col["product"], "missing product", raw_product, "row dropped")
            continue
        product = product.title()

        region_norm = normalize_text(raw_region)
        if region_norm != raw_region:
            log(col["region"], "stray whitespace", repr(raw_region), "trimmed")
        region = canonicalize_region(region_norm, regions)
        if region is None:
            if region_norm:
                log(col["region"], "unknown region", raw_region, "set to 'Unknown'")
            else:
                log(col["region"], "missing region", raw_region, "set to 'Unknown'")
            region = "Unknown"
        elif region != region_norm:
            log(col["region"], "inconsistent casing", raw_region, f"canonicalized to {region}")

        # Quantity: integer within plausible range
        try:
            quantity = int(raw_qty.strip())
        except ValueError:
            log(col["quantity"], "non-numeric quantity", raw_qty, "row dropped")
            continue
        if not qty_lo <= quantity <= qty_hi:
            log(col["quantity"], "impossible quantity", raw_qty, "row dropped")
            continue

        # Price: currency string within plausible range
        price = parse_currency(raw_price)
        if price is None:
            reason = "missing price" if not raw_price.strip() else "unparseable price"
            log(col["unit_price"], reason, raw_price, "row dropped")
            continue
        if not price_lo <= price <= price_hi:
            log(col["unit_price"], "impossible price", raw_price, "row dropped")
            continue
        if raw_price.strip() != f"{price:.2f}":
            log(col["unit_price"], "currency string", raw_price, f"parsed to {price:.2f}")

        orders.append(
            CleanOrder(
                order_id=row.get(col["order_id"], "").strip(),
                order_date=parsed_date,
                region=region,
                product=product,
                quantity=quantity,
                unit_price=price,
            )
        )

    orders.sort(key=lambda o: (o.order_date, o.order_id))
    return orders, issues

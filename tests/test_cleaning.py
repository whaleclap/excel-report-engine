"""Unit tests for the cleaning pipeline: dates, currency, dedup, and the full row pass."""

from __future__ import annotations

from datetime import date
from pathlib import Path

import pytest

from report_engine.cleaning import (
    canonicalize_region,
    clean_rows,
    dedupe_rows,
    load_config,
    normalize_date,
    normalize_text,
    parse_currency,
    read_raw_rows,
)

FIXTURES = Path(__file__).parent / "fixtures"
CONFIG = load_config(Path(__file__).parents[1] / "report_config.json")
FORMATS = CONFIG["date_formats"]


class TestNormalizeDate:
    @pytest.mark.parametrize(
        "raw",
        ["2025-03-14", "03/14/2025", "14-Mar-2025", "  2025-03-14  "],
    )
    def test_three_supported_formats(self, raw: str) -> None:
        assert normalize_date(raw, FORMATS) == date(2025, 3, 14)

    @pytest.mark.parametrize("raw", ["", "not a date", "2025-13-45", "31/31/2025", "99-Xyz-2025"])
    def test_unparseable_returns_none(self, raw: str) -> None:
        assert normalize_date(raw, FORMATS) is None


class TestParseCurrency:
    @pytest.mark.parametrize(
        ("raw", "expected"),
        [
            ("$1,234.56", 1234.56),
            ("1234.56", 1234.56),
            ("$0.99", 0.99),
            ("  $12,000.00 ", 12000.0),
            ("(45.00)", -45.0),
            ("USD 99.95", 99.95),
        ],
    )
    def test_parses_common_shapes(self, raw: str, expected: float) -> None:
        assert parse_currency(raw) == pytest.approx(expected)

    @pytest.mark.parametrize("raw", ["", "n/a", "$", "12.34.56"])
    def test_unparseable_returns_none(self, raw: str) -> None:
        assert parse_currency(raw) is None


class TestTextNormalization:
    def test_trims_and_collapses_whitespace(self) -> None:
        assert normalize_text("  Acme   Widget  ") == "Acme Widget"

    @pytest.mark.parametrize("raw", ["north", "NORTH", " North "])
    def test_region_canonicalization(self, raw: str) -> None:
        assert canonicalize_region(normalize_text(raw), CONFIG["canonical_regions"]) == "North"

    def test_unknown_region_returns_none(self) -> None:
        assert canonicalize_region("Atlantis", CONFIG["canonical_regions"]) is None


class TestDedupe:
    def test_exact_duplicates_dropped_first_kept(self) -> None:
        row = {"Order ID": "SO-4", "Qty": "4"}
        rows = [(2, dict(row)), (3, {"Order ID": "SO-5", "Qty": "1"}), (4, dict(row))]
        kept, issues = dedupe_rows(rows)
        assert [r[0] for r in kept] == [2, 3]
        assert len(issues) == 1
        assert issues[0].csv_row == 4
        assert issues[0].issue == "duplicate row"

    def test_near_duplicates_survive(self) -> None:
        rows = [
            (2, {"Order ID": "SO-4", "Qty": "4"}),
            (3, {"Order ID": "SO-4", "Qty": "5"}),
        ]
        kept, issues = dedupe_rows(rows)
        assert len(kept) == 2
        assert not issues


class TestCleanRowsEndToEnd:
    def test_fixture_pipeline(self) -> None:
        orders, issues = clean_rows(read_raw_rows(FIXTURES / "messy_sample.csv"), CONFIG)

        # 10 raw rows: 1 dup, 1 bad date, 1 impossible qty, 1 impossible price,
        # 1 missing price => 5 clean orders survive
        assert len(orders) == 5
        assert [o.order_id for o in orders] == ["SO-1", "SO-2", "SO-3", "SO-4", "SO-6"]

        by_id = {o.order_id: o for o in orders}
        assert by_id["SO-1"].unit_price == pytest.approx(1234.56)
        assert by_id["SO-1"].revenue == pytest.approx(2469.12)
        assert by_id["SO-2"].region == "South"
        assert by_id["SO-2"].order_date == date(2025, 3, 15)
        assert by_id["SO-3"].order_date == date(2025, 3, 16)
        assert by_id["SO-3"].product == "Hyperflux Coil"
        assert by_id["SO-6"].region == "Unknown"

        issue_types = {i.issue for i in issues}
        assert "duplicate row" in issue_types
        assert "unparseable date" in issue_types
        assert "impossible quantity" in issue_types
        assert "impossible price" in issue_types
        assert "missing price" in issue_types
        assert "missing region" in issue_types
        assert "stray whitespace" in issue_types

    def test_dropped_rows_never_reach_output(self) -> None:
        orders, _ = clean_rows(read_raw_rows(FIXTURES / "messy_sample.csv"), CONFIG)
        ids = {o.order_id for o in orders}
        assert {"SO-5", "SO-7", "SO-8", "SO-9"}.isdisjoint(ids)

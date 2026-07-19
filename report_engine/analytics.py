"""KPI computation and pivot-style aggregations over cleaned orders."""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass

from .cleaning import CleanOrder


@dataclass(frozen=True)
class PivotRow:
    key: str
    orders: int
    units: int
    revenue: float

    @property
    def aov(self) -> float:
        return round(self.revenue / self.orders, 2) if self.orders else 0.0


@dataclass(frozen=True)
class Kpis:
    total_revenue: float
    order_count: int
    aov: float
    best_month: str
    mom_growth: float | None  # latest full month vs previous, as a fraction
    top_products: list[tuple[str, float]]
    top_regions: list[tuple[str, float]]


def _pivot(orders: list[CleanOrder], key_fn) -> list[PivotRow]:
    buckets: dict[str, list[CleanOrder]] = defaultdict(list)
    for order in orders:
        buckets[key_fn(order)].append(order)
    return [
        PivotRow(
            key=key,
            orders=len(group),
            units=sum(o.quantity for o in group),
            revenue=round(sum(o.revenue for o in group), 2),
        )
        for key, group in sorted(buckets.items())
    ]


def pivot_by_month(orders: list[CleanOrder]) -> list[PivotRow]:
    return _pivot(orders, lambda o: o.month)


def pivot_by_region(orders: list[CleanOrder]) -> list[PivotRow]:
    rows = _pivot(orders, lambda o: o.region)
    return sorted(rows, key=lambda r: r.revenue, reverse=True)


def pivot_by_product(orders: list[CleanOrder]) -> list[PivotRow]:
    rows = _pivot(orders, lambda o: o.product)
    return sorted(rows, key=lambda r: r.revenue, reverse=True)


def compute_kpis(orders: list[CleanOrder], top_n: int = 5) -> Kpis:
    monthly = pivot_by_month(orders)
    by_product = pivot_by_product(orders)
    by_region = pivot_by_region(orders)

    total_revenue = round(sum(o.revenue for o in orders), 2)
    order_count = len(orders)
    aov = round(total_revenue / order_count, 2) if order_count else 0.0
    best_month = max(monthly, key=lambda r: r.revenue).key if monthly else "n/a"

    mom_growth: float | None = None
    if len(monthly) >= 2:
        prev, last = monthly[-2].revenue, monthly[-1].revenue
        if prev:
            mom_growth = round((last - prev) / prev, 4)

    return Kpis(
        total_revenue=total_revenue,
        order_count=order_count,
        aov=aov,
        best_month=best_month,
        mom_growth=mom_growth,
        top_products=[(r.key, r.revenue) for r in by_product[:top_n]],
        top_regions=[(r.key, r.revenue) for r in by_region[:top_n]],
    )

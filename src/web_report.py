"""Turn the audited tables into the numbers and sentences on the website and in the deck.

Every figure is summed here in Python. The page and the slides only display them.
"""

from __future__ import annotations

from datetime import date
from pathlib import Path
from typing import Any

import duckdb
import pandas as pd

from src.agents.handoffs import OrchestratorRunResult
from src.tools.data_tools import JoinAuditError, split_weeks
from src.tools.file_checks import FileCheck

ALL = "All retailers"
STEADY_PCT = 0.5
NUMBER_WORDS = ["zero", "one", "two", "three", "four", "five", "six", "seven", "eight", "nine", "ten"]


def _pct(part: float, whole: float, places: int = 1) -> float | None:
    return round(float(part) * 100 / float(whole), places) if whole else None


def _sums(pos: pd.DataFrame, ship: pd.DataFrame) -> dict[str, Any]:
    """Add up one slice of the sales and shipment tables."""
    before = float(pos.loc[pos["half"] == "before", "Dollar_Sales"].sum())
    after = float(pos.loc[pos["half"] == "after", "Dollar_Sales"].sum())
    units, ship_units = round(float(pos["Unit_Sales"].sum())), round(float(ship["Shipped_Units"].sum()))
    return {
        "sales": round(float(pos["Dollar_Sales"].sum()), 2),
        "units": units,
        "ship_dollars": round(float(ship["Shipment_Dollars"].sum()), 2),
        "ship_units": ship_units,
        # Kept nearly exact: rounding here and again on screen could show the wrong whole number.
        "sold_per_100": _pct(units, ship_units, 6),
        "before": round(before, 2),
        "after": round(after, 2),
        "change": round(after - before, 2),
        "change_pct": _pct(after - before, before),
    }


def _group(pos: pd.DataFrame, ship: pd.DataFrame, column: str) -> list[dict[str, Any]]:
    """Add up every value of `column`, largest sales first. No tables are joined."""
    pos_parts, ship_parts = dict(list(pos.groupby(column))), dict(list(ship.groupby(column)))
    rows = [
        {"name": str(name), **_sums(pos_parts.get(name, pos.iloc[:0]), ship_parts.get(name, ship.iloc[:0]))}
        for name in {**pos_parts, **ship_parts}
    ]
    return sorted(rows, key=lambda r: (-r["sales"], r["name"]))


def _promo(pos: pd.DataFrame) -> dict[str, Any]:
    """Average units per row (one product, region and week) with and without promotion."""
    on, off = pos[pos["Promo_Flag"] == "Y"], pos[pos["Promo_Flag"] == "N"]
    with_units = float(on["Unit_Sales"].mean()) if len(on) else 0.0
    without_units = float(off["Unit_Sales"].mean()) if len(off) else 0.0
    comparable = bool(with_units and without_units)
    return {
        "with_units": round(with_units, 6),
        "without_units": round(without_units, 6),
        "lift_pct": _pct(with_units - without_units, without_units) if comparable else None,
        "with_price": round(float(on["Dollar_Sales"].sum() / on["Unit_Sales"].sum()), 2) if comparable else None,
        "without_price": round(float(off["Dollar_Sales"].sum() / off["Unit_Sales"].sum()), 2)
        if comparable
        else None,
        "with_rows": len(on),
        "without_rows": len(off),
    }


def _products(pos: pd.DataFrame, ship: pd.DataFrame) -> list[dict[str, Any]]:
    details = pd.concat([pos, ship])[["SKU_ID", "Product_Description", "Category"]]
    names = details.drop_duplicates("SKU_ID").set_index("SKU_ID")
    promoted = pos[pos["Promo_Flag"] == "Y"].groupby(["SKU_ID", "half"]).size().to_dict()
    return [
        {
            **row,
            "sku": row["name"],
            "name": str(names.at[row["name"], "Product_Description"]),
            "category": str(names.at[row["name"], "Category"]),
            "promo_before": int(promoted.get((row["name"], "before"), 0)),
            "promo_after": int(promoted.get((row["name"], "after"), 0)),
        }
        for row in _group(pos, ship, "SKU_ID")
    ]


def _headline(totals: dict[str, Any], categories: list[dict[str, Any]], weeks: int) -> list[str]:
    """Say what happened to sales, then which categories drove it."""
    if totals["change_pct"] is None:
        return [f"Sales came to ${totals['sales']:,.0f}."]

    half = weeks // 2
    count = NUMBER_WORDS[half] if half < len(NUMBER_WORDS) else str(half)
    period = "in the last week" if half == 1 else f"in the last {count} weeks"
    change = totals["change_pct"]
    best = max(categories, key=lambda c: c["change"])
    worst = min(categories, key=lambda c: c["change"])
    up, down = best["change"] > 0, worst["change"] < 0

    if abs(change) < STEADY_PCT:
        lead = f"Sales held steady {period}."
        detail = f"{best['name']} grew while {worst['name']} slipped." if up and down else ""
    elif change > 0:
        lead = f"Sales grew {change:.1f}% {period}."
        detail = f"{best['name']} added the most" + (f", while {worst['name']} slipped." if down else ".")
    else:
        lead = f"Sales fell {-change:.1f}% {period}."
        detail = f"{worst['name']} lost the most" + (f", while {best['name']} grew." if up else ".")
    return [lead, detail] if detail and len(categories) > 1 else [lead]


def _promo_note(product: dict[str, Any], rose: bool) -> str:
    """Compare how often a product was promoted, without claiming a cause."""
    before, after = product["promo_before"], product["promo_after"]
    if before == after:
        return "It was promoted equally often in both halves." if after else "It wasn't promoted."
    direction = "up" if after > before else "down"
    often = "more" if after > before else "less"
    unit = "market-week" if after == 1 else "market-weeks"
    counts = f"({after or 'no'} {unit}, {direction} from {before})"
    if (after > before) == rose:
        return f"It was promoted {often} often {counts}, which may be part of the reason."
    return f"That's despite being promoted {often} often {counts}."


def _insights(products: list[dict[str, Any]], categories: list[dict[str, Any]]) -> list[dict[str, str]]:
    """Pick the biggest gain, the biggest drop and the stock level to watch."""
    found: list[dict[str, str]] = []
    best = max(products, key=lambda p: p["change"], default=None)
    worst = min(products, key=lambda p: p["change"], default=None)
    for kind, product, verb in (("up", best, "gained"), ("down", worst, "lost")):
        rose = kind == "up"
        if product is None or product["change"] == 0 or (product["change"] > 0) != rose:
            continue
        pct = f" ({abs(product['change_pct']):.1f}%)" if product["change_pct"] is not None else ""
        found.append(
            {
                "kind": kind,
                "title": f"{product['name']} {verb} the most",
                "text": f"Sales went from ${product['before']:,.0f} to ${product['after']:,.0f}, "
                f"{kind} ${abs(product['change']):,.0f}{pct}. {_promo_note(product, rose)}",
            }
        )

    shipped = [c for c in categories if c["sold_per_100"] is not None]
    if shipped:
        top = max(shipped, key=lambda c: c["sold_per_100"])
        fast = top["sold_per_100"] > 100
        pick = top if fast else min(shipped, key=lambda c: c["sold_per_100"])
        found.append(
            {
                "kind": "stock",
                "title": f"Stores {'sold' if fast else 'received'} more {pick['name']} "
                f"than they {'received' if fast else 'sold'}",
                "text": f"Stores sold {pick['units']:,} units and were shipped {pick['ship_units']:,}. "
                + (
                    "Store stock is shrinking, so check the next order covers it."
                    if fast
                    else "Store stock is building up, so check before shipping more."
                ),
            }
        )
    return found


def _view(pos: pd.DataFrame, ship: pd.DataFrame, halves: dict[str, str]) -> dict[str, Any]:
    """Build everything the page shows for one retailer, or for all of them."""
    totals = _sums(pos, ship)
    categories, products = _group(pos, ship, "Category"), _products(pos, ship)
    week_sums = {row["name"]: row for row in _group(pos, ship, "Week_Ending")}
    weeks = [
        {
            "week": week,
            "day": _day(week),
            "half": halves.get(week, "none"),
            **{k: row[k] for k in ("sales", "units", "ship_units")},
        }
        for week, row in sorted(week_sums.items())
    ]
    for label, rows in (("weeks", weeks), ("categories", categories), ("products", products)):
        gap = sum(r["sales"] for r in rows) - totals["sales"]
        if abs(gap) > 0.005 * (len(rows) + 1):
            raise JoinAuditError(f"Page totals by {label} are off by ${gap:,.2f}.")

    promo_parts = dict(list(pos.groupby("Category")))
    return {
        "headline": _headline(totals, categories, len(halves)),
        "totals": totals,
        "weeks": weeks,
        "categories": categories,
        "retailers": _group(pos, ship, "Retailer"),
        "products": products,
        "promo": {
            "overall": _promo(pos),
            "categories": [
                {"name": c["name"], **_promo(promo_parts[c["name"]])}
                for c in categories
                if c["name"] in promo_parts
            ],
        },
        "insights": _insights(products, categories),
    }


def _day(text: str) -> str:
    day = date.fromisoformat(text)
    return f"{day:%b} {day.day}, {day.year}"


def load_tables(db_path: str | Path) -> tuple[pd.DataFrame, pd.DataFrame, dict[str, str]]:
    """Read the audited sales and shipments, and label each week 'before', 'middle' or 'after'."""
    with duckdb.connect(str(db_path), read_only=True) as con:
        pos = con.execute("SELECT * FROM final_merged_pos").df()
        ship = con.execute("SELECT * FROM shipments_enriched").df()
    halves = split_weeks(pos["Week_Ending"].unique().tolist())
    pos["half"] = pos["Week_Ending"].map(halves)
    return pos, ship, halves


def _period(pos: pd.DataFrame, halves: dict[str, str]) -> dict[str, Any]:
    weeks = sorted(halves)
    return {
        "start": _day(weeks[0]),
        "end": _day(weeks[-1]),
        "weeks": len(weeks),
        "weeks_per_half": len(weeks) // 2,
        "rows": len(pos),
    }


def build_overview(db_path: str | Path) -> dict[str, Any]:
    """Return the period and the all-retailers view, for the slides."""
    pos, ship, halves = load_tables(db_path)
    return {"period": _period(pos, halves), "view": _view(pos, ship, halves)}


def build_web_report(result: OrchestratorRunResult, checks: list[FileCheck]) -> dict[str, Any]:
    """Return the whole page as plain JSON-ready data."""
    pos, ship, halves = load_tables(result.db_path)

    audited = result.join_audits[-1]
    page_rows, page_dollars = len(pos), round(float(pos["Dollar_Sales"].sum()), 2)
    if (page_rows, page_dollars) != (audited["after_rows"], audited["after_dollars"]):
        raise JoinAuditError(
            f"The page read {page_rows} rows and ${page_dollars:,.2f}, but the audit passed "
            f"{audited['after_rows']} rows and ${audited['after_dollars']:,.2f}."
        )

    everything = _view(pos, ship, halves)
    retailers = [r["name"] for r in everything["retailers"]]
    views = {ALL: everything}
    for name in retailers:
        views[name] = _view(pos[pos["Retailer"] == name], ship[ship["Retailer"] == name], halves)

    return {
        "period": _period(pos, halves),
        "retailers": retailers,
        "views": views,
        "audits": [
            {
                "step": label,
                "rows_before": a["before_left_rows"],
                "rows_after": a["after_rows"],
                "dollars_before": a["before_left_dollars"],
                "dollars_after": a["after_dollars"],
            }
            for a, label in zip(
                result.join_audits, ("Add product details", "Add shipments"), strict=True
            )
        ],
        "claims_checked": result.claim_verification["total_numeric_claims_checked"],
        "checks": [{"level": c.level, "file": c.file, "title": c.title, "detail": c.detail} for c in checks],
        "new_retailers": result.newly_registered_retailers,
        "seconds": result.elapsed_seconds,
    }

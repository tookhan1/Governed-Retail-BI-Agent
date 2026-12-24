"""Tests for the Excel workbook: right numbers, live formulas, and safe handling of odd data."""

from __future__ import annotations

import datetime as dt
import io
from pathlib import Path
from typing import Any, Callable

import openpyxl
import pandas as pd
import pytest

from src.web_report import ALL
from src.web_session import build_review, check_files

CONFIG = Path("configs/retailer_rules.json")
SALES, PRODUCTS, SHIPMENTS = "pos_weekly_sales.csv", "product_master.csv", "client_shipments.csv"
TABS = ["Summary", "Scorecard", "Products", "Sales data", "Shipment data"]
Frames = dict[str, pd.DataFrame]


class Book:
    """The workbook opened twice: `formulas` as written, and `values` as Excel shows them."""

    def __init__(self, tmp_path: Path, edit: Callable[[Frames], None] | None = None) -> None:
        frames = {n: pd.read_csv(Path("raw_data", n), dtype=str) for n in (SALES, PRODUCTS, SHIPMENTS)}
        if edit:
            edit(frames)
        files = {n: df.to_csv(index=False).encode("utf-8") for n, df in frames.items()}
        checked = check_files(files, tmp_path, CONFIG)
        assert checked["status"] != "blocked", checked["checks"]
        built = build_review(checked["workspace"])
        content = built["files"]["qbr_workbook.xlsx"]
        self.view = built["report"]["views"][ALL]
        self.formulas = openpyxl.load_workbook(io.BytesIO(content))
        self.values = openpyxl.load_workbook(io.BytesIO(content), data_only=True)

    def rows(self, tab: str) -> list[tuple[Any, ...]]:
        return list(self.values[tab].iter_rows(values_only=True))

    def row(self, tab: str, name: str) -> list[Any]:
        """Return the first row that contains `name`, starting from that cell."""
        for row in self.rows(tab):
            if name in row:
                return list(row[row.index(name) :])
        raise AssertionError(f"{name!r} is not on {tab}")

    def column(self, tab: str, header: str) -> list[Any]:
        head, *body = self.rows(tab)
        return [r[head.index(header)] for r in body]


def _one_week(f: Frames) -> None:
    for name in (SALES, SHIPMENTS):
        f[name] = f[name][f[name]["Week_Ending"] == "2026-11-07"]


def _no_promotions(f: Frames) -> None:
    f[SALES]["Promo_Flag"] = "N"


def _no_kroger_shipments(f: Frames) -> None:
    f[SHIPMENTS] = f[SHIPMENTS][f[SHIPMENTS]["Retailer_Abbrev"] != "KR"]


def _blank_sales(f: Frames) -> None:
    f[SALES].loc[:9, ["Dollar_Sales", "Unit_Sales"]] = None


CASES = [None, _one_week, _no_promotions, _no_kroger_shipments, _blank_sales]


@pytest.mark.parametrize("edit", CASES)
def test_every_formula_has_a_value_and_none_is_an_error(
    tmp_path: Path, edit: Callable[[Frames], None] | None
) -> None:
    book = Book(tmp_path, edit)
    assert book.formulas.sheetnames == TABS
    count = 0
    for tab in TABS:
        for written, shown in zip(book.formulas[tab].iter_rows(), book.values[tab].iter_rows(), strict=True):
            for formula, value in zip(written, shown, strict=True):
                assert not str(value.value).startswith("#"), (tab, value.coordinate, value.value)
                if formula.data_type == "f":
                    count += 1
                    assert value.value is not None, (tab, formula.coordinate, formula.value)
    assert count > 100


def test_workbook_matches_the_website(tmp_path: Path) -> None:
    book = Book(tmp_path)
    for row in (*book.view["retailers"], *book.view["categories"]):
        _, sales, _, first, second, change, pct, units, shipped, per_100 = book.row("Scorecard", row["name"])[:10]
        assert (sales, first, second, change) == pytest.approx((row["sales"], row["before"], row["after"], row["change"]), abs=0.02)
        assert (units, shipped) == (row["units"], row["ship_units"])
        assert pct * 100 == pytest.approx(row["change_pct"], abs=0.051)
        assert per_100 == pytest.approx(row["sold_per_100"], abs=0.051)
    for product in book.view["products"]:
        values = book.row("Products", product["sku"])
        assert values[1] == product["name"] and values[3] == pytest.approx(product["sales"], abs=0.02)
    assert book.view["headline"][0] in " ".join(str(v) for r in book.rows("Summary") for v in r)


def test_data_tabs_add_up_without_counting_shipments_twice(tmp_path: Path) -> None:
    """Shipments used to repeat once per region, so summing them gave almost three times too many."""
    book = Book(tmp_path)
    totals = book.view["totals"]
    assert sum(book.column("Sales data", "Dollar_Sales")) == pytest.approx(totals["sales"], abs=0.01)
    assert sum(book.column("Shipment data", "Shipped_Units")) == totals["ship_units"] == 299006
    assert not [h for h in book.rows("Sales data")[0] if "Ship" in h]


def test_totals_are_live_formulas_over_the_data_tabs(tmp_path: Path) -> None:
    book = Book(tmp_path)
    text = " ".join(str(c.value) for r in book.formulas["Scorecard"].iter_rows() for c in r if c.data_type == "f")
    assert "SUMIFS(Sales[Dollar_Sales],Sales[Retailer]" in text
    assert "SUMIFS(Shipments[Shipped_Units],Shipments[Category]" in text
    assert set(book.formulas["Sales data"].tables) == {"Sales"}
    assert set(book.formulas["Shipment data"].tables) == {"Shipments"}


def test_upcs_stay_text_and_weeks_are_real_dates(tmp_path: Path) -> None:
    book = Book(tmp_path)
    for tab in ("Sales data", "Shipment data"):
        upcs = book.column(tab, "UPC")
        assert all(isinstance(u, str) and len(u) == 12 for u in upcs)
        assert any(u.startswith("0") for u in upcs)
        assert all(isinstance(w, dt.datetime) for w in book.column(tab, "Week_Ending"))


def test_text_from_a_csv_never_becomes_a_formula(tmp_path: Path) -> None:
    def edit(f: Frames) -> None:
        f[PRODUCTS]["Product_Description"] = f[PRODUCTS]["Product_Description"].replace(
            "Peak Crunch Sea Salt Kettle Chips 8oz", '=HYPERLINK("http://example.com","Chips")'
        )

    book = Book(tmp_path, edit)
    cells = [
        c
        for tab in TABS
        for r in book.formulas[tab].iter_rows()
        for c in r
        if "example.com" in str(c.value)
    ]
    assert cells and all(c.data_type == "s" for c in cells)


def test_names_excel_would_mix_up_use_values_instead_of_formulas(tmp_path: Path) -> None:
    """SUMIFS ignores capitals, so 'SNACKS' and 'Snacks' would each show both categories' sales."""

    def edit(f: Frames) -> None:
        f[PRODUCTS] = f[PRODUCTS].drop_duplicates("SKU_ID").reset_index(drop=True)
        f[PRODUCTS].loc[0, "Category"] = "SALTY SNACKS"

    book = Book(tmp_path, edit)
    names = {c["name"]: c["sales"] for c in book.view["categories"]}
    assert {"SALTY SNACKS", "Salty Snacks"} <= set(names)
    sheet = book.formulas["Scorecard"]
    for row in sheet.iter_rows():
        for i, cell in enumerate(row):
            if cell.value in ("SALTY SNACKS", "Salty Snacks"):
                assert row[i + 1].data_type == "n"
    assert book.row("Scorecard", "SALTY SNACKS")[1] == pytest.approx(names["SALTY SNACKS"])


def test_one_week_shows_no_growth_figures(tmp_path: Path) -> None:
    book = Book(tmp_path, _one_week)
    assert book.row("Scorecard", "Walmart")[6] == "n/a"

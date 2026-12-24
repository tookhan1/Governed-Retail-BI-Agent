"""Tests for the PowerPoint deck: right numbers, readable text, and nothing off the slide."""

from __future__ import annotations

import io
from pathlib import Path
from typing import Any, Callable, Iterator

import pandas as pd
import pytest
from pptx import Presentation
from pptx.util import Pt

from src.deck_builder import text_width
from src.web_report import ALL
from src.web_session import build_review, check_files

CONFIG = Path("configs/retailer_rules.json")
SALES, PRODUCTS, SHIPMENTS = "pos_weekly_sales.csv", "product_master.csv", "client_shipments.csv"
Frames = dict[str, pd.DataFrame]


def _build(tmp_path: Path, edit: Callable[[Frames], None] | None = None) -> tuple[Any, dict[str, Any]]:
    frames = {n: pd.read_csv(Path("raw_data", n), dtype=str) for n in (SALES, PRODUCTS, SHIPMENTS)}
    if edit:
        edit(frames)
    files = {n: df.to_csv(index=False).encode("utf-8") for n, df in frames.items()}
    checked = check_files(files, tmp_path, CONFIG)
    assert checked["status"] != "blocked", checked["checks"]
    built = build_review(checked["workspace"])
    deck = Presentation(io.BytesIO(built["files"]["qbr_presentation.pptx"]))
    return deck, built["report"]["views"][ALL]


def _shapes(shapes: Any) -> Iterator[Any]:
    for shape in shapes:
        yield shape
        if shape.shape_type == 6:  # A group: look inside it as well.
            yield from _shapes(shape.shapes)


def _text(slide: Any) -> str:
    parts = []
    for shape in _shapes(slide.shapes):
        if shape.has_text_frame:
            parts.append(shape.text_frame.text)
        elif getattr(shape, "has_table", False) and shape.has_table:
            parts += [cell.text for row in shape.table.rows for cell in row.cells]
    return "\n".join(parts)


def _many(f: Frames) -> None:
    """Eight retailers and 15 categories with long names."""
    names = ["Walmart", "Kroger", "Target", "Aldi", "Costco", "Meijer", "Albertsons", "Dollar General"]
    f[SALES]["Retailer"] = [names[i % 8] for i in range(len(f[SALES]))]
    f[SALES] = f[SALES].drop_duplicates(["Week_Ending", "Retailer", "Region", "SKU_ID"])
    f[PRODUCTS] = f[PRODUCTS].drop_duplicates("SKU_ID")
    f[PRODUCTS]["Category"] = [f"Household Cleaning Supplies {i:02d}" for i in range(len(f[PRODUCTS]))]


def _one_week(f: Frames) -> None:
    for name in (SALES, SHIPMENTS):
        f[name] = f[name][f[name]["Week_Ending"] == "2026-11-07"]


def _no_promotions(f: Frames) -> None:
    f[SALES]["Promo_Flag"] = "N"


def _one_product(f: Frames) -> None:
    for name in f:
        f[name] = f[name][f[name]["SKU_ID"] == "SKU-2001"]


def _odd_promo_flags(f: Frames) -> None:
    f[SALES].loc[:40, "Promo_Flag"] = [f"Type {i}" for i in range(41)]


CASES = [None, _many, _one_week, _no_promotions, _one_product, _odd_promo_flags]


@pytest.mark.parametrize("edit", CASES)
def test_every_slide_has_a_title_and_nothing_runs_off_it(
    tmp_path: Path, edit: Callable[[Frames], None] | None
) -> None:
    deck, _ = _build(tmp_path, edit)
    assert len(deck.slides) == 6
    for number, slide in enumerate(deck.slides, start=1):
        assert slide.shapes.title is not None and slide.shapes.title.text_frame.text.strip()
        for shape in _shapes(slide.shapes):
            height = shape.height
            if getattr(shape, "has_table", False) and shape.has_table:
                height = sum(row.height for row in shape.table.rows)
            where = f"slide {number}: {shape.name}"
            assert shape.left >= 0 and shape.top >= 0, where
            assert shape.left + shape.width <= deck.slide_width + 10, where
            assert shape.top + height <= deck.slide_height + 10, where


@pytest.mark.parametrize("edit", CASES)
def test_no_text_is_too_small_to_read(
    tmp_path: Path, edit: Callable[[Frames], None] | None
) -> None:
    deck, _ = _build(tmp_path, edit)
    for number, slide in enumerate(deck.slides, start=1):
        for shape in _shapes(slide.shapes):
            if shape.has_text_frame:
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        assert run.font.size is None or run.font.size >= Pt(11), (number, run.text)


@pytest.mark.parametrize("edit", CASES)
def test_table_and_tag_text_stays_on_one_line(
    tmp_path: Path, edit: Callable[[Frames], None] | None
) -> None:
    """A wrapped name would push a table into the footer, or cover a tag's number."""
    deck, _ = _build(tmp_path, edit)
    for number, slide in enumerate(deck.slides, start=1):
        for shape in _shapes(slide.shapes):
            if getattr(shape, "has_table", False) and shape.has_table:
                for r, row in enumerate(shape.table.rows):
                    for column, cell in zip(shape.table.columns, row.cells, strict=True):
                        assert text_width(cell.text, 12, r == 0) <= column.width.inches, (number, cell.text)
            elif shape.name == "Tag name":
                assert text_width(shape.text_frame.text, 14, True) <= shape.width.inches, (number, shape.text_frame.text)


def test_deck_says_the_same_as_the_website(tmp_path: Path) -> None:
    deck, view = _build(tmp_path)
    slides = [_text(s) for s in deck.slides]
    assert deck.slides[1].shapes.title.text_frame.text == view["headline"][0].rstrip(".")
    assert f"${view['totals']['sales']:,.0f}" in slides[1]
    for insight in view["insights"]:
        assert insight["title"] in slides[1] and insight["text"] in slides[1]
    for category in view["categories"]:
        assert f"{category['change_pct']:+.1f}%" in slides[2]
    for row in (*view["retailers"], *view["categories"]):
        assert row["name"] in slides[3] and f"${row['sales']:,.0f}" in slides[3]
    assert f"{view['promo']['overall']['lift_pct']:+.1f}%" in slides[4]


def test_charts_hold_the_real_numbers_so_they_can_be_edited(tmp_path: Path) -> None:
    deck, view = _build(tmp_path)
    charts = {
        shape.name: shape.chart
        for slide in deck.slides
        for shape in slide.shapes
        if getattr(shape, "has_chart", False) and shape.has_chart
    }
    assert set(charts) == {"Sales by week", "Units by retailer", "Units by category", "Units on promotion"}
    weekly = [sum(v or 0 for v in values) for values in zip(*(s.values for s in charts["Sales by week"].plots[0].series))]
    assert weekly == [w["sales"] for w in view["weeks"]]
    shipped, sold = charts["Units by retailer"].plots[0].series
    assert list(shipped.values) == [r["ship_units"] for r in view["retailers"]]
    assert list(sold.values) == [r["units"] for r in view["retailers"]]


def test_long_lists_say_how_much_is_shown(tmp_path: Path) -> None:
    deck, _ = _build(tmp_path, _many)
    text = "\n".join(_text(s) for s in deck.slides)
    assert "Top 5 of 8 retailers by sales" in text
    assert "Top 5 of 15 categories by sales" in text
    assert "4 of 15 categories" in text


def test_one_week_never_claims_to_know_what_changed(tmp_path: Path) -> None:
    deck, _ = _build(tmp_path, _one_week)
    text = "\n".join(_text(s) for s in deck.slides)
    assert "between the two halves" not in text
    assert "One week of sales can't show this" in text
    assert "Week ending Nov 7, 2026" in text


def test_fixed_labels_are_never_cut_short(tmp_path: Path) -> None:
    deck, _ = _build(tmp_path)
    assert "…" not in "\n".join(_text(s) for s in deck.slides)

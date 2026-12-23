"""Tests for the numbers and sentences shown on the website."""

from __future__ import annotations

import io
import json
import re
import shutil
from pathlib import Path
from typing import Any

import pandas as pd
import pytest
from pptx import Presentation
from pptx.util import Inches

from src.agents.orchestrator import AgenticBIOrchestrator
from src.web_report import ALL, build_web_report
from src.web_session import build_review, check_files

CONFIG = Path("configs/retailer_rules.json")
NAMES = ["pos_weekly_sales.csv", "product_master.csv", "client_shipments.csv"]


def _files(folder: str = "raw_data") -> dict[str, bytes]:
    return {name: Path(folder, name).read_bytes() for name in NAMES}


def _edit(files: dict[str, bytes], name: str, change: Any) -> dict[str, bytes]:
    df = change(pd.read_csv(io.BytesIO(files[name]), dtype=str))
    return {**files, name: df.to_csv(index=False).encode("utf-8")}


def _report(tmp_path: Path, files: dict[str, bytes]) -> dict[str, Any]:
    checked = check_files(files, tmp_path, CONFIG)
    assert checked["status"] != "blocked", checked
    return build_review(checked["workspace"])["report"]


@pytest.fixture(scope="module")
def sample(tmp_path_factory: pytest.TempPathFactory) -> dict[str, Any]:
    return _report(tmp_path_factory.mktemp("sample"), _files())


def test_page_matches_the_deck_and_workbook(tmp_path: Path) -> None:
    shutil.copytree("raw_data", tmp_path / "raw_data")
    shutil.copytree("configs", tmp_path / "configs")
    result = AgenticBIOrchestrator(base_dir=tmp_path).run()
    view = build_web_report(result, [])["views"][ALL]

    deck = result.analysis
    assert view["totals"]["sales"] == deck.totals["total_pos_dollars"]
    assert view["totals"]["units"] == deck.totals["total_pos_units"]
    assert view["totals"]["ship_units"] == deck.totals["total_ship_units"]
    movers = {r["SKU_ID"]: (r["h1_dollars"], r["h2_dollars"]) for r in deck.all_sku_movers}
    assert {p["sku"]: (p["before"], p["after"]) for p in view["products"]} == movers
    by_category = {r["Category"]: r["sell_through_pct"] for r in deck.category_rows}
    assert {c["name"]: c["sold_per_100"] for c in view["categories"]} == by_category


def test_every_view_adds_up(sample: dict[str, Any]) -> None:
    views = sample["views"]
    assert list(views) == [ALL, "Walmart", "Kroger", "Target"]
    for view in views.values():
        for part in ("weeks", "categories", "products"):
            assert sum(r["sales"] for r in view[part]) == pytest.approx(view["totals"]["sales"], abs=0.1)
            assert sum(r["ship_units"] for r in view[part]) == view["totals"]["ship_units"]
    parts = [views[name]["totals"]["sales"] for name in sample["retailers"]]
    assert sum(parts) == pytest.approx(views[ALL]["totals"]["sales"], abs=0.05)


def test_every_number_in_the_sentences_comes_from_the_data(sample: dict[str, Any]) -> None:
    for view in sample["views"].values():
        known = [abs(float(n)) for n in re.findall(r"-?\d+(?:\.\d+)?", json.dumps(view["totals"]))]
        for row in (*view["categories"], *view["products"]):
            known += [abs(float(v)) for v in row.values() if isinstance(v, (int, float))]
        for insight in view["insights"]:
            for token in re.findall(r"\d[\d,]*(?:\.\d+)?", insight["text"].replace("per 100", "")):
                places = len(token.split(".")[1]) if "." in token else 0
                value = float(token.replace(",", ""))
                assert any(round(n, places) == value for n in known), (token, insight["text"])


def test_sample_headline_and_insights(sample: dict[str, Any]) -> None:
    view = sample["views"][ALL]
    assert view["headline"][0].startswith("Sales grew ")
    assert "in the last two weeks" in view["headline"][0]
    assert [i["kind"] for i in view["insights"]] == ["up", "down", "stock"]
    assert "SunSip Blood Orange Sparkling Water 8pk" in view["insights"][0]["title"]
    assert "2 market-weeks, down from 5" in view["insights"][0]["text"]


def test_report_is_plain_json(sample: dict[str, Any]) -> None:
    json.dumps(sample, allow_nan=False)


@pytest.mark.parametrize(("weeks", "in_each_half"), [(1, 0), (2, 1), (3, 1), (4, 2)])
def test_growth_compares_the_same_number_of_weeks(
    tmp_path: Path, weeks: int, in_each_half: int
) -> None:
    keep = ["2026-11-07", "2026-11-14", "2026-11-21", "2026-11-28"][:weeks]
    files = _files()
    for name in (NAMES[0], NAMES[2]):
        files = _edit(files, name, lambda df: df[df["Week_Ending"].isin(keep)])
    checked = check_files(files, tmp_path, CONFIG)
    built = build_review(checked["workspace"])
    halves = [w["half"] for w in built["report"]["views"][ALL]["weeks"]]
    assert halves.count("before") == halves.count("after") == in_each_half

    pos = pd.read_csv(io.BytesIO(files[NAMES[0]]))
    late = pos[pos["Week_Ending"].isin(keep[weeks - in_each_half :] if in_each_half else [])]
    totals = built["report"]["views"][ALL]["totals"]
    assert totals["after"] == pytest.approx(late["Dollar_Sales"].sum(), abs=0.01)
    if weeks == 1:
        assert totals["change_pct"] is None
        assert built["report"]["views"][ALL]["insights"][0]["kind"] == "stock"


def test_missing_shipments_are_blank_not_zero_percent(tmp_path: Path) -> None:
    files = _edit(_files(), NAMES[2], lambda df: df[df["Retailer_Abbrev"] != "KR"])
    report = _report(tmp_path, files)
    kroger = next(r for r in report["views"][ALL]["retailers"] if r["name"] == "Kroger")
    assert kroger["sold_per_100"] is None
    assert "stock" not in [i["kind"] for i in report["views"]["Kroger"]["insights"]]


def test_no_promotions_at_all(tmp_path: Path) -> None:
    files = _edit(_files(), NAMES[0], lambda df: df.assign(Promo_Flag="N"))
    promo = _report(tmp_path, files)["views"][ALL]["promo"]
    assert promo["overall"]["lift_pct"] is None


def test_check_files_sorts_problems_into_three_outcomes(tmp_path: Path) -> None:
    assert check_files(_files(), tmp_path, CONFIG)["status"] == "ready"

    repeated = _edit(_files(), NAMES[0], lambda df: pd.concat([df, df.head(2)]))
    assert check_files(repeated, tmp_path, CONFIG)["status"] == "confirm"

    broken = _edit(_files(), NAMES[0], lambda df: df.drop(columns=["TDPs"]))
    checked = check_files(broken, tmp_path, CONFIG)
    assert checked["status"] == "blocked"
    assert any("TDPs" in c["title"] for c in checked["checks"])


def test_review_includes_the_downloads(tmp_path: Path) -> None:
    stages: list[str] = []
    checked = check_files(_files("sample_aldi_dropin"), tmp_path, CONFIG)
    built = build_review(checked["workspace"], stages.append)
    assert stages == ["Triage", "Audit", "Analyst", "Deliverables", "Page"]
    assert sorted(built["files"]) == [
        "final_merged_pos.csv",
        "qbr_presentation.pptx",
        "qbr_results.zip",
        "qbr_summary.md",
        "qbr_workbook.xlsx",
    ]
    assert built["report"]["new_retailers"] == {"ALDI": "Aldi"}


def test_deck_tables_stay_on_the_slide_with_many_retailers_and_categories(tmp_path: Path) -> None:
    files = _files()
    retailers = ["Walmart", "Kroger", "Target", "Aldi", "Costco", "Meijer", "Albertsons", "Publix"]
    pos = pd.read_csv(io.BytesIO(files[NAMES[0]]), dtype=str)
    pos["Retailer"] = [retailers[i % len(retailers)] for i in range(len(pos))]
    pos = pos.drop_duplicates(["Week_Ending", "Retailer", "Region", "SKU_ID"])
    master = pd.read_csv(io.BytesIO(files[NAMES[1]]), dtype=str).drop_duplicates("SKU_ID")
    master["Category"] = [f"Category {i:02d}" for i in range(len(master))]
    files[NAMES[0]] = pos.to_csv(index=False).encode("utf-8")
    files[NAMES[1]] = master.to_csv(index=False).encode("utf-8")
    checked = check_files(files, tmp_path, CONFIG)
    built = build_review(checked["workspace"])

    deck = Presentation(io.BytesIO(built["files"]["qbr_presentation.pptx"]))
    text = []
    for slide in deck.slides:
        for shape in slide.shapes:
            if shape.has_table:
                bottom = shape.top + sum(row.height for row in shape.table.rows)
                assert bottom <= Inches(7.05), f"{bottom / Inches(1):.2f} inches"
            elif shape.has_text_frame:
                text.append(shape.text_frame.text)
    assert "RETAILER SCORECARD (TOP 5 OF 8 BY SALES)" in text
    assert "CATEGORY SCORECARD (TOP 5 OF 15 BY SALES)" in text

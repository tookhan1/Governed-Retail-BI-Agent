"""Tests for the plain-English file checks that run before the pipeline."""

from __future__ import annotations

import shutil
from pathlib import Path
from typing import Callable

import pandas as pd
import pytest

from src.agents.orchestrator import AgenticBIOrchestrator
from src.tools.data_tools import SchemaContractError, load_governance_rules
from src.tools.file_checks import FileCheck, run_file_checks

POS = "pos_weekly_sales.csv"
MASTER = "product_master.csv"
SHIP = "client_shipments.csv"
RULES = load_governance_rules(Path("configs/retailer_rules.json"))
Frames = dict[str, pd.DataFrame]


def _workspace(tmp_path: Path, edit: Callable[[Frames], None] | None = None) -> Path:
    ws = tmp_path / "ws"
    shutil.copytree("raw_data", ws / "raw_data")
    shutil.copytree("configs", ws / "configs")
    if edit:
        frames = {f: pd.read_csv(ws / "raw_data" / f, dtype=str) for f in (POS, MASTER, SHIP)}
        edit(frames)
        for name, df in frames.items():
            df.to_csv(ws / "raw_data" / name, index=False)
    return ws


def _find(checks: list[FileCheck], level: str, text: str) -> list[FileCheck]:
    return [c for c in checks if c.level == level and text in f"{c.title} {c.detail}"]


def test_sample_data_has_no_warnings_or_blockers() -> None:
    for folder in ("raw_data", "sample_aldi_dropin"):
        checks = run_file_checks(Path(folder), RULES)
        assert [c for c in checks if c.level != "ok"] == []


def _dup_pos(f: Frames) -> None:
    f[POS] = pd.concat([f[POS], f[POS].head(20)])


def _blank_sales(f: Frames) -> None:
    f[POS].loc[:4, "Dollar_Sales"] = None


def _no_kroger_shipments(f: Frames) -> None:
    f[SHIP] = f[SHIP][f[SHIP]["Retailer_Abbrev"] != "KR"]


def _unknown_code(f: Frames) -> None:
    f[SHIP].loc[0, "Retailer_Abbrev"] = "ZZZ"


def _conflicting_master(f: Frames) -> None:
    extra = f[MASTER].head(1).assign(Category="Something Else")
    f[MASTER] = pd.concat([f[MASTER], extra])


def _odd_promo(f: Frames) -> None:
    f[POS].loc[0, "Promo_Flag"] = "Yes"


def _one_week(f: Frames) -> None:
    for name in (POS, SHIP):
        f[name] = f[name][f[name]["Week_Ending"] == "2026-11-07"]


@pytest.mark.parametrize(
    ("edit", "expected"),
    [
        (_dup_pos, "20 repeated sales rows"),
        (_blank_sales, "5 blank values in Dollar_Sales"),
        (_no_kroger_shipments, "Kroger"),
        (_unknown_code, "ZZZ"),
        (_conflicting_master, "SKU-1001"),
        (_odd_promo, "Promo_Flag"),
        (_one_week, "one week"),
    ],
)
def test_suspicious_files_warn_but_can_still_run(
    tmp_path: Path, edit: Callable[[Frames], None], expected: str
) -> None:
    ws = _workspace(tmp_path, edit)
    checks = run_file_checks(ws / "raw_data", RULES)
    assert _find(checks, "warning", expected), checks
    assert not [c for c in checks if c.level == "blocker"]

    result = AgenticBIOrchestrator(base_dir=ws).run()
    assert any(expected in w for w in result.warnings)


def test_repeated_sales_rows_report_the_dollar_overstatement(tmp_path: Path) -> None:
    ws = _workspace(tmp_path, _dup_pos)
    check = _find(run_file_checks(ws / "raw_data", RULES), "warning", "repeated sales rows")[0]
    assert "$65,699.37" in check.detail


def _dollar_signs(f: Frames) -> None:
    f[POS]["Dollar_Sales"] = "$" + f[POS]["Dollar_Sales"]


def _missing_product(f: Frames) -> None:
    f[MASTER] = f[MASTER][f[MASTER]["SKU_ID"] != "SKU-1001"]


def _excel_dates(f: Frames) -> None:
    f[POS]["Week_Ending"] = pd.to_datetime(f[POS]["Week_Ending"]).dt.strftime("%m/%d/%Y")


def _scientific_upc(f: Frames) -> None:
    f[MASTER].loc[0, "UPC"] = "4.12E+10"


def _short_pos_upc(f: Frames) -> None:
    f[POS]["UPC"] = f[POS]["UPC"].str.lstrip("0")


def _dup_shipments(f: Frames) -> None:
    f[SHIP] = pd.concat([f[SHIP], f[SHIP].head(3)])


def _blank_retailer(f: Frames) -> None:
    f[POS].loc[0, "Retailer"] = None


def _missing_column(f: Frames) -> None:
    f[POS] = f[POS].drop(columns=["TDPs"])


def _no_rows(f: Frames) -> None:
    f[POS] = f[POS].head(0)


@pytest.mark.parametrize(
    ("edit", "expected"),
    [
        (_dollar_signs, "Dollar_Sales"),
        (_missing_product, "SKU-1001"),
        (_excel_dates, "2026-11-07"),
        (_scientific_upc, "4.12E+10"),
        (_short_pos_upc, "UPC"),
        (_dup_shipments, "3 repeated shipment rows"),
        (_blank_retailer, "Retailer"),
        (_missing_column, "TDPs"),
        (_no_rows, "no data rows"),
    ],
)
def test_broken_files_block_the_run_with_a_clear_message(
    tmp_path: Path, edit: Callable[[Frames], None], expected: str
) -> None:
    ws = _workspace(tmp_path, edit)
    assert _find(run_file_checks(ws / "raw_data", RULES), "blocker", expected)

    with pytest.raises(SchemaContractError, match=expected.replace("+", r"\+")):
        AgenticBIOrchestrator(base_dir=ws).run()


@pytest.mark.parametrize("content", [b"", b"SKU_ID,UPC\n\xe9\xff,1\n"])
def test_unreadable_file_is_explained(tmp_path: Path, content: bytes) -> None:
    ws = _workspace(tmp_path)
    (ws / "raw_data" / MASTER).write_bytes(content)
    blockers = [c for c in run_file_checks(ws / "raw_data", RULES) if c.level == "blocker"]
    assert [c.file for c in blockers] == [MASTER]
    assert "CSV UTF-8" in blockers[0].detail


def test_file_that_passes_the_checks_also_loads_for_the_joins(tmp_path: Path) -> None:
    """Pasting two exports together can mix Windows and Unix line endings."""
    ws = _workspace(tmp_path)
    path = ws / "raw_data" / POS
    lines = path.read_bytes().replace(b"\r\n", b"\n").rstrip(b"\n").split(b"\n")
    path.write_bytes(b"\r\n".join(lines[:400]) + b"\r\n" + b"\n".join(lines[400:]) + b"\n")
    assert not [c for c in run_file_checks(ws / "raw_data", RULES) if c.level == "blocker"]

    result = AgenticBIOrchestrator(base_dir=ws).run()
    assert result.analysis.totals["total_pos_dollars"] == 1762681.87
    assert result.analysis.totals["pos_rows"] == 500

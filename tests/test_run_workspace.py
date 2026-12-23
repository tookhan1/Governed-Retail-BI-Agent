"""Tests for per-import folders, progress updates and the results ZIP."""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

import pytest

from src.agents.orchestrator import AgenticBIOrchestrator
from src.run_workspace import build_results_zip, create_run_workspace

CONFIG = Path("configs/retailer_rules.json")


def _files(folder: str) -> dict[str, bytes]:
    return {p.name: p.read_bytes() for p in Path(folder).glob("*.csv")}


def test_each_import_gets_its_own_folder_and_leaves_the_project_alone(tmp_path: Path) -> None:
    config_before = CONFIG.read_bytes()
    raw_before = _files("raw_data")

    first = create_run_workspace(tmp_path, _files("sample_aldi_dropin"), CONFIG)
    second = create_run_workspace(tmp_path, _files("sample_aldi_dropin"), CONFIG)
    assert first != second
    assert _files(str(first / "raw_data")) == _files("sample_aldi_dropin")

    result = AgenticBIOrchestrator(base_dir=first).run()
    assert result.newly_registered_retailers == {"ALDI": "Aldi"}
    assert Path(result.pptx_path).is_relative_to(first)
    assert CONFIG.read_bytes() == config_before
    assert _files("raw_data") == raw_before


def test_only_the_three_expected_file_names_are_written(tmp_path: Path) -> None:
    with pytest.raises(ValueError, match="evil.csv"):
        create_run_workspace(tmp_path, {**_files("raw_data"), "../evil.csv": b"x"}, CONFIG)
    assert list(tmp_path.iterdir()) == []


def test_run_reports_each_stage_in_order_and_returns_the_analysis(tmp_path: Path) -> None:
    ws = create_run_workspace(tmp_path, _files("raw_data"), CONFIG)
    stages: list[str] = []

    result = AgenticBIOrchestrator(base_dir=ws).run(on_stage=stages.append)

    assert stages == ["Triage", "Audit", "Analyst", "Deliverables"]
    assert result.warnings == []
    assert result.analysis is not None
    assert result.analysis.totals["total_pos_dollars"] == 1762681.87


def test_results_zip_holds_every_deliverable(tmp_path: Path) -> None:
    ws = create_run_workspace(tmp_path, _files("raw_data"), CONFIG)
    result = AgenticBIOrchestrator(base_dir=ws).run()

    with zipfile.ZipFile(io.BytesIO(build_results_zip(result))) as archive:
        assert sorted(archive.namelist()) == [
            "agent_run_audit.json",
            "final_merged_pos.csv",
            "qbr_presentation.pptx",
            "qbr_summary.md",
            "qbr_workbook.xlsx",
        ]
        assert archive.testzip() is None

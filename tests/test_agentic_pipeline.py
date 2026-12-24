"""Data governance, schema contract, multi-agent, and Office deliverable tests."""

from __future__ import annotations

import hashlib
import json
import shutil
from pathlib import Path

import openpyxl
import pandas as pd
from pptx import Presentation
import pytest

import run_agentic_pipeline
from src.agents.analyst_agent import verify_claims_against_evidence
from src.agents.orchestrator import AgenticBIOrchestrator
from src.llm_client import ToolCallingClient
from src.tools.data_tools import (
    JoinAuditError,
    SchemaContractError,
    clean_product_master,
    load_governance_rules,
    run_audited_duckdb_pipeline,
    standardize_client_shipments,
)


def _file_sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _copy_workspace(tmp_path: Path, raw_source: str = "raw_data") -> Path:
    workspace = tmp_path / "ws"
    shutil.copytree(raw_source, workspace / "raw_data")
    shutil.copytree("configs", workspace / "configs")
    return workspace


def test_raw_data_remains_immutable_and_upcs_stay_12_digits(tmp_path: Path) -> None:
    """Verify raw_data/ files are untouched and 12-digit UPC leading zeros survive end-to-end."""
    workspace = _copy_workspace(tmp_path, "raw_data")
    before_hashes = {
        p.name: _file_sha256(p) for p in sorted((workspace / "raw_data").glob("*.csv"))
    }

    result = AgenticBIOrchestrator(base_dir=workspace, mode="offline").run(simulate_fault=False)

    after_hashes = {
        p.name: _file_sha256(p) for p in sorted((workspace / "raw_data").glob("*.csv"))
    }
    assert before_hashes == after_hashes, "raw_data/ files must never be modified."
    assert result.elapsed_seconds < 10.0

    merged = pd.read_csv(result.merged_pos_path, dtype={"SKU_ID": str, "UPC": str})
    assert len(merged) == 500
    assert (merged["UPC"].str.len() == 12).all()
    assert round(float(merged["Dollar_Sales"].sum()), 2) == 1762681.87
    assert any(merged["UPC"].str.startswith("0"))


def test_duckdb_sql_guardrail_blocks_duplicate_key_fanout(tmp_path: Path) -> None:
    """Verify SQL join audit catches duplicate SKU_ID fan-out inflation."""
    workspace = _copy_workspace(tmp_path, "raw_data")

    clean_product_master(
        raw_path=workspace / "raw_data" / "product_master.csv",
        clean_path=workspace / "clean_data" / "product_master_clean.csv",
        deduplicate=False,
    )
    rules = load_governance_rules(workspace / "configs" / "retailer_rules.json")
    standardize_client_shipments(
        raw_path=workspace / "raw_data" / "client_shipments.csv",
        clean_path=workspace / "clean_data" / "client_shipments_clean.csv",
        retailer_map=rules["retailer_abbrev_map"],
    )

    with pytest.raises(JoinAuditError, match="right_duplicate_keys=1"):
        run_audited_duckdb_pipeline(
            pos_path=workspace / "raw_data" / "pos_weekly_sales.csv",
            master_clean_path=workspace / "clean_data" / "product_master_clean.csv",
            shipments_clean_path=workspace / "clean_data" / "client_shipments_clean.csv",
            merged_out_path=workspace / "outputs" / "final_merged_pos.csv",
            db_path=workspace / "outputs" / "cpg_bi.duckdb",
        )


def test_self_healing_loop_recovers_from_uncleaned_master(tmp_path: Path) -> None:
    """Verify the 4-agent reflection loop catches JoinAuditError, remediates, and passes."""
    workspace = _copy_workspace(tmp_path, "raw_data")

    result = AgenticBIOrchestrator(base_dir=workspace, mode="offline").run(simulate_fault=True)

    assert result.self_healed is True
    assert all(
        a["status"] == "PASSED" and a["row_delta"] == 0 and a["dollar_delta"] == 0.0
        for a in result.join_audits
    )
    assert result.claim_verification["passed"] is True


def test_claim_verifier_flags_hallucinated_numbers() -> None:
    """Verify claim verification rejects figures absent from SQL evidence."""
    evidence = {"top_sku": {"h2_vs_h1_dollars": 30689.03, "h2_vs_h1_pct": 58.4}}
    bad_narrative = "Sales surged by $99,999.00 (+142.5%) in the final two weeks."
    check = verify_claims_against_evidence(bad_narrative, evidence)

    assert check["passed"] is False
    assert "$99,999.00" in check["unverified_claims"]
    assert "142.5%" in check["unverified_claims"]


def test_schema_contract_error_reports_missing_vs_found_columns(tmp_path: Path) -> None:
    """Verify missing required columns halt cleanly with missing vs. found column details."""
    workspace = _copy_workspace(tmp_path, "raw_data")
    pos_path = workspace / "raw_data" / "pos_weekly_sales.csv"
    df = pd.read_csv(pos_path, dtype=str).drop(columns=["Dollar_Sales"])
    df.to_csv(pos_path, index=False)

    with pytest.raises(SchemaContractError) as exc_info:
        AgenticBIOrchestrator(base_dir=workspace, mode="offline").run()

    msg = str(exc_info.value)
    assert "pos_weekly_sales.csv" in msg
    assert "Dollar_Sales" in msg
    assert "Found column(s):" in msg


def test_aldi_dropin_registers_dynamically_and_reconciles(tmp_path: Path) -> None:
    """Verify sample_aldi_dropin/ (Aldi / ALDI) runs dynamically without manual edits."""
    workspace = _copy_workspace(tmp_path, "sample_aldi_dropin")

    result = AgenticBIOrchestrator(base_dir=workspace, mode="offline").run()

    assert result.newly_registered_retailers == {"ALDI": "Aldi"}
    assert all(
        a["status"] == "PASSED" and a["row_delta"] == 0 and a["dollar_delta"] == 0.0
        for a in result.join_audits
    )

    updated_rules = load_governance_rules(workspace / "configs" / "retailer_rules.json")
    assert updated_rules["retailer_abbrev_map"]["ALDI"] == "Aldi"

    audit_log = json.loads(Path(result.audit_log_path).read_text(encoding="utf-8"))
    assert audit_log["newly_registered_retailers"] == {"ALDI": "Aldi"}
    assert "Aldi" in Path(result.qbr_path).read_text(encoding="utf-8")


def test_office_deliverables_and_excel_upc_text_format(tmp_path: Path) -> None:
    """Verify PPTX (6 slides) and XLSX (4 tabs + '@' UPC text cells) generate accurately."""
    workspace = _copy_workspace(tmp_path, "raw_data")

    result = AgenticBIOrchestrator(base_dir=workspace, mode="offline").run()

    pptx_path = Path(result.pptx_path)
    xlsx_path = Path(result.xlsx_path)
    assert pptx_path.exists()
    assert xlsx_path.exists()

    prs = Presentation(str(pptx_path))
    assert len(prs.slides) == 6
    cover = [s.text_frame.text for s in prs.slides[0].shapes if s.has_text_frame]
    assert "Retail QBR Builder\nExecutive Performance Brief" in [t.replace("\x0b", "\n") for t in cover]

    wb = openpyxl.load_workbook(str(xlsx_path))
    assert wb.sheetnames == [
        "Executive_Summary",
        "Retailer_Scorecard",
        "SKU_Drivers",
        "Clean_Merged_POS",
    ]

    ws_pos = wb["Clean_Merged_POS"]
    headers = [ws_pos.cell(row=1, column=c).value for c in range(1, ws_pos.max_column + 1)]
    upc_col = headers.index("UPC") + 1

    upc_values: list[str] = []
    for r in range(2, ws_pos.max_row + 1):
        cell = ws_pos.cell(row=r, column=upc_col)
        assert cell.number_format == "@"
        assert cell.data_type == "s"
        assert isinstance(cell.value, str) and len(cell.value) == 12
        upc_values.append(cell.value)

    assert any(u.startswith("0") for u in upc_values)


def test_default_run_stays_offline_even_when_gemini_key_is_set(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Verify a saved GEMINI_API_KEY never triggers API calls unless a Gemini mode is requested."""
    monkeypatch.setenv("GEMINI_API_KEY", "not-a-real-key")
    monkeypatch.setattr("sys.argv", ["run_agentic_pipeline.py"])

    assert run_agentic_pipeline.parse_args().mode == "offline"
    assert AgenticBIOrchestrator(base_dir=tmp_path).client.use_live_llm is False
    assert ToolCallingClient().use_live_llm is False
    assert ToolCallingClient(mode="auto").use_live_llm is True

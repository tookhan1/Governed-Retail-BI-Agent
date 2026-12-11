"""Data governance and agentic workflow tests for the CPG BI pipeline."""

from __future__ import annotations

import hashlib
import shutil
from pathlib import Path

import pandas as pd
import pytest

from src.agents.pipeline_agent import AgenticBIPipeline, verify_claims_against_evidence
from src.tools.data_tools import JoinAuditError, clean_product_master, run_audited_duckdb_pipeline


def _file_sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def test_raw_data_remains_immutable_and_upcs_stay_12_digits(tmp_path: Path) -> None:
    """Verify raw_data/ files are untouched and 12-digit UPC leading zeros survive end-to-end."""
    workspace = tmp_path / "ws"
    shutil.copytree("raw_data", workspace / "raw_data")
    shutil.copytree("configs", workspace / "configs")

    before_hashes = {
        p.name: _file_sha256(p) for p in sorted((workspace / "raw_data").glob("*.csv"))
    }

    result = AgenticBIPipeline(base_dir=workspace, mode="offline").run(simulate_fault=False)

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
    workspace = tmp_path / "ws"
    shutil.copytree("raw_data", workspace / "raw_data")
    shutil.copytree("configs", workspace / "configs")

    # Intentionally skip deduplication to test guardrail rejection
    clean_product_master(
        raw_path=workspace / "raw_data" / "product_master.csv",
        clean_path=workspace / "clean_data" / "product_master_clean.csv",
        deduplicate=False,
    )
    # Use clean shipments from main workspace or standardize via pipeline helper
    from src.tools.data_tools import load_governance_rules, standardize_client_shipments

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
    """Verify the agentic reflection loop catches JoinAuditError, remediates, and passes."""
    workspace = tmp_path / "ws"
    shutil.copytree("raw_data", workspace / "raw_data")
    shutil.copytree("configs", workspace / "configs")

    result = AgenticBIPipeline(base_dir=workspace, mode="offline").run(simulate_fault=True)

    assert result.self_healed is True
    assert all(a["status"] == "PASSED" and a["row_delta"] == 0 and a["dollar_delta"] == 0.0 for a in result.join_audits)
    assert result.claim_verification["passed"] is True


def test_claim_verifier_flags_hallucinated_numbers() -> None:
    """Verify claim verification rejects figures absent from SQL evidence."""
    evidence = {"top_sku": {"h2_vs_h1_dollars": 30689.03, "h2_vs_h1_pct": 58.4}}
    bad_narrative = "Sales surged by $99,999.00 (+142.5%) in the final two weeks."
    check = verify_claims_against_evidence(bad_narrative, evidence)

    assert check["passed"] is False
    assert "$99,999.00" in check["unverified_claims"]
    assert "142.5%" in check["unverified_claims"]

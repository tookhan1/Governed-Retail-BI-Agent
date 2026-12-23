"""CLI entry point for the 4-Agent Governed CPG Retail BI & SQL Audit Pipeline."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from src.agents.orchestrator import AgenticBIOrchestrator
from src.tools.data_tools import SchemaContractError


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Run the 4-agent Python/DuckDB CPG BI pipeline and build Office deliverables."
    )
    parser.add_argument(
        "--mode",
        choices=["auto", "offline", "gemini"],
        default="offline",
        help="LLM mode: 'offline' (default) never calls an API; 'auto' uses Gemini when GEMINI_API_KEY is set.",
    )
    parser.add_argument(
        "--simulate-fault",
        action="store_true",
        help="Skip initial SKU deduplication to demonstrate self-healing SQL join recovery.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    orchestrator = AgenticBIOrchestrator(base_dir=Path("."), mode=args.mode)

    try:
        result = orchestrator.run(simulate_fault=args.simulate_fault)
    except SchemaContractError as exc:
        print("\n[DATA CONTRACT HALTED]")
        print(str(exc))
        sys.exit(1)

    print("=== 4-AGENT BI PIPELINE COMPLETE ===")
    print(f"Provider / Mode : {result.provider} ({result.model})")
    print(f"Elapsed Time    : {result.elapsed_seconds:.3f}s")
    print(f"Self-Healed     : {result.self_healed}")
    if result.newly_registered_retailers:
        print(f"New Retailers   : {result.newly_registered_retailers} (saved to configs/retailer_rules.json)")
    for warning in result.warnings:
        print(f"[WARNING] {warning}")
    for audit in result.join_audits:
        print(
            f"[PASS] {audit['step']} | "
            f"Rows: {audit['before_left_rows']} -> {audit['after_rows']} (delta {audit['row_delta']:+d}) | "
            f"Dollars: ${audit['before_left_dollars']:,.2f} -> ${audit['after_dollars']:,.2f} "
            f"(delta ${audit['dollar_delta']:+,.2f})"
        )
    print(
        f"Claim Verifier  : passed={result.claim_verification['passed']} "
        f"({result.claim_verification['total_numeric_claims_checked']} claims verified)"
    )
    print(f"Markdown Brief  : {result.qbr_path}")
    print(f"PowerPoint Deck : {result.pptx_path}")
    print(f"Excel Workbook  : {result.xlsx_path}")
    print(f"Merged POS CSV  : {result.merged_pos_path}")
    print(f"Audit Log       : {result.audit_log_path}")


if __name__ == "__main__":
    main()

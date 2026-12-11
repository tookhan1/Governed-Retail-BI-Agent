"""CLI entry point for the governed Agentic CPG Retail BI & SQL Audit Pipeline."""

from __future__ import annotations

import argparse
from pathlib import Path

from src.agents.pipeline_agent import AgenticBIPipeline


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Run the governed Python/DuckDB agentic CPG BI pipeline."
    )
    parser.add_argument(
        "--mode",
        choices=["auto", "offline", "gemini"],
        default="auto",
        help="LLM mode: 'auto' uses Gemini when GEMINI_API_KEY is set, else offline policy.",
    )
    parser.add_argument(
        "--simulate-fault",
        action="store_true",
        help="Skip initial SKU deduplication to demonstrate the self-healing SQL audit loop.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    pipeline = AgenticBIPipeline(base_dir=Path("."), mode=args.mode)
    result = pipeline.run(simulate_fault=args.simulate_fault)

    print("=== AGENTIC BI PIPELINE COMPLETE ===")
    print(f"Provider / Mode : {result.provider} ({result.model})")
    print(f"Elapsed Time    : {result.elapsed_seconds:.3f}s")
    print(f"Self-Healed     : {result.self_healed}")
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
    print(f"QBR Brief       : {result.qbr_path}")
    print(f"Audit Log       : {result.audit_log_path}")


if __name__ == "__main__":
    main()

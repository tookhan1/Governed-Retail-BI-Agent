"""Governed Agentic BI Orchestrator combining LLM tool-calling with DuckDB SQL guardrails."""

from __future__ import annotations

import json
import re
import time
from dataclasses import asdict, dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from src.llm_client import ToolCallingClient
from src.tools.data_tools import (
    JoinAuditError,
    clean_product_master,
    load_governance_rules,
    profile_raw_tables,
    query_duckdb_bi,
    run_audited_duckdb_pipeline,
    standardize_client_shipments,
)


@dataclass
class TraceEvent:
    """Single auditable step in the agentic BI workflow."""

    stage: str
    action: str
    detail: dict[str, Any]


@dataclass
class AgentRunResult:
    """Complete execution result and governance audit summary."""

    elapsed_seconds: float
    provider: str
    model: str
    self_healed: bool
    join_audits: list[dict[str, Any]]
    claim_verification: dict[str, Any]
    qbr_path: str
    merged_pos_path: str
    audit_log_path: str
    trace: list[TraceEvent] = field(default_factory=list)


def _format_markdown_table(headers: list[str], rows: list[list[str]]) -> str:
    """Render a clean GitHub-flavored Markdown table."""
    lines = [
        "| " + " | ".join(headers) + " |",
        "| " + " | ".join(["---"] * len(headers)) + " |",
    ]
    for row in rows:
        lines.append("| " + " | ".join(row) + " |")
    return "\n".join(lines)


def verify_claims_against_evidence(
    narrative: str,
    evidence_blob: dict[str, Any],
) -> dict[str, Any]:
    """Ensure every dollar figure and percentage in AI narrative exists in SQL evidence."""
    evidence_text = json.dumps(evidence_blob)
    evidence_numbers = {
        float(m.replace(",", ""))
        for m in re.findall(r"-?\d+(?:,\d{3})*(?:\.\d+)?", evidence_text)
    }

    cited_tokens = re.findall(r"\$?\-?\d+(?:,\d{3})*(?:\.\d+)?%?", narrative)
    unverified: list[str] = []
    for token in cited_tokens:
        numeric_str = token.replace("$", "").replace("%", "").replace(",", "")
        val = float(numeric_str)
        # Allow small integer references like "2" (weeks) or exact/abs matches in SQL outputs
        if abs(val) not in {abs(n) for n in evidence_numbers} and val not in {1.0, 2.0, 3.0, 4.0}:
            unverified.append(token)

    return {
        "total_numeric_claims_checked": len(cited_tokens),
        "unverified_claims": unverified,
        "passed": len(unverified) == 0,
    }


def _build_local_root_cause_narrative(
    top_sku: dict[str, Any],
    top_drill: list[dict[str, Any]],
    bot_sku: dict[str, Any],
    bot_drill: list[dict[str, Any]],
    cat_rows: list[dict[str, Any]],
) -> str:
    """Synthesize a strictly grounded QBR anomaly narrative from DuckDB SQL drill-downs."""
    top_h1_promo = sum(int(r["promo_obs"]) for r in top_drill if r["half"] == "H1")
    top_h2_promo = sum(int(r["promo_obs"]) for r in top_drill if r["half"] == "H2")
    bot_h1_promo = sum(int(r["promo_obs"]) for r in bot_drill if r["half"] == "H1")
    bot_h2_promo = sum(int(r["promo_obs"]) for r in bot_drill if r["half"] == "H2")

    # Find highest sell-through category from SQL results
    top_st_cat = max(cat_rows, key=lambda r: float(r["sell_through_pct"]))

    return (
        f"- **Top Growth Driver ({top_sku['SKU_ID']} — {top_sku['Product_Description']}):** "
        f"POS sales rose **${top_sku['h2_vs_h1_dollars']:,.2f}** (**{top_sku['h2_vs_h1_pct']:+.1f}%**) "
        f"from ${top_sku['h1_dollars']:,.2f} (Wks 1-2) to ${top_sku['h2_dollars']:,.2f} (Wks 3-4), "
        f"supported by promo observations shifting from {top_h1_promo} in H1 to {top_h2_promo} in H2.\n"
        f"- **Steepest Underperformer ({bot_sku['SKU_ID']} — {bot_sku['Product_Description']}):** "
        f"POS sales declined **${abs(bot_sku['h2_vs_h1_dollars']):,.2f}** (**{bot_sku['h2_vs_h1_pct']:+.1f}%**) "
        f"from ${bot_sku['h1_dollars']:,.2f} (Wks 1-2) to ${bot_sku['h2_dollars']:,.2f} (Wks 3-4), "
        f"coinciding with promo observations moving from {bot_h1_promo} in H1 to {bot_h2_promo} in H2.\n"
        f"- **Inventory Sell-Through Watch ({top_st_cat['Category']}):** "
        f"Unit sell-through reached **{top_st_cat['sell_through_pct']:.1f}%** "
        f"({top_st_cat['pos_units']:,} POS units vs. {top_st_cat['ship_units']:,} shipped units), "
        f"signaling potential retail inventory drawdown if replenishment lags."
    )


class AgenticBIPipeline:
    """Orchestrates metadata triage, self-healing SQL joins, and verified QBR reporting."""

    def __init__(self, base_dir: Path, mode: str = "auto") -> None:
        self.base_dir = base_dir
        self.raw_dir = base_dir / "raw_data"
        self.clean_dir = base_dir / "clean_data"
        self.outputs_dir = base_dir / "outputs"
        self.logs_dir = base_dir / "logs"
        self.rules = load_governance_rules(base_dir / "configs" / "retailer_rules.json")
        self.client = ToolCallingClient(mode=mode)
        self.trace: list[TraceEvent] = []

    def _log(self, stage: str, action: str, detail: dict[str, Any]) -> None:
        self.trace.append(TraceEvent(stage=stage, action=action, detail=detail))

    def _triage_and_clean(self, simulate_fault: bool) -> dict[str, Any]:
        """Stage 1: Profile metadata only, then plan & execute cleaning tool calls."""
        profile = profile_raw_tables(
            self.raw_dir, expected_upc_len=int(self.rules["expected_upc_length"])
        )
        self._log("Stage 1: Triage", "profile_raw_tables", profile)

        # Tool declarations exposed for LLM function-calling
        tool_decls = [
            {
                "name": "clean_product_master",
                "description": "Zero-pad short UPC strings to 12 digits and deduplicate SKU_ID rows.",
                "parameters": {
                    "type": "OBJECT",
                    "properties": {
                        "expected_upc_len": {"type": "INTEGER"},
                        "deduplicate": {"type": "BOOLEAN"},
                    },
                    "required": ["expected_upc_len", "deduplicate"],
                },
            },
            {
                "name": "standardize_client_shipments",
                "description": "Map messy retailer abbreviations to canonical names and preserve 12-digit UPCs.",
                "parameters": {
                    "type": "OBJECT",
                    "properties": {"expected_upc_len": {"type": "INTEGER"}},
                    "required": ["expected_upc_len"],
                },
            },
        ]

        if self.client.use_live_llm and not simulate_fault:
            decision = self.client.request_gemini(
                system_prompt=(
                    "You are a CPG Data Governance Agent. Inspect metadata anomalies and call "
                    "the required cleaning tools. Never modify raw_data."
                ),
                user_prompt=(
                    f"Metadata profile (no raw rows): {json.dumps(profile)}. "
                    f"Governance rules: {json.dumps(self.rules)}. "
                    "Select cleaning tool calls to remediate all anomalies."
                ),
                tool_declarations=tool_decls,
            )
            planned_calls = decision.tool_calls
        else:
            planned_calls = []
            pm_meta = profile["product_master"]
            if pm_meta["short_upc_count"] > 0 or pm_meta["duplicate_row_count"] > 0:
                planned_calls.append(
                    {
                        "name": "clean_product_master",
                        "args": {
                            "expected_upc_len": self.rules["expected_upc_length"],
                            # If simulate_fault=True, omit deduplication on attempt 1 so Stage 2 catches it
                            "deduplicate": not simulate_fault,
                        },
                    }
                )
            ship_meta = profile["client_shipments"]
            if set(ship_meta["distinct_retailer_abbrevs"]) & set(self.rules["retailer_abbrev_map"]):
                planned_calls.append(
                    {
                        "name": "standardize_client_shipments",
                        "args": {"expected_upc_len": self.rules["expected_upc_length"]},
                    }
                )

        self._log("Stage 1: Triage", "planned_tool_calls", {"calls": planned_calls})

        results: dict[str, Any] = {}
        for call in planned_calls:
            if call["name"] == "clean_product_master":
                res = clean_product_master(
                    raw_path=self.raw_dir / "product_master.csv",
                    clean_path=self.clean_dir / "product_master_clean.csv",
                    expected_upc_len=int(call["args"].get("expected_upc_len", 12)),
                    deduplicate=bool(call["args"].get("deduplicate", True)),
                )
                results["product_master"] = res
                self._log("Stage 1: Execute", "clean_product_master", res)
            elif call["name"] == "standardize_client_shipments":
                res = standardize_client_shipments(
                    raw_path=self.raw_dir / "client_shipments.csv",
                    clean_path=self.clean_dir / "client_shipments_clean.csv",
                    retailer_map=self.rules["retailer_abbrev_map"],
                    expected_upc_len=int(call["args"].get("expected_upc_len", 12)),
                )
                results["client_shipments"] = res
                self._log("Stage 1: Execute", "standardize_client_shipments", res)
        return results

    def _run_self_healing_sql_joins(self) -> tuple[list[dict[str, Any]], bool, Path]:
        """Stage 2: Execute DuckDB SQL joins with reflection retry if fan-out occurs."""
        db_path = self.outputs_dir / "cpg_bi.duckdb"
        merged_path = self.outputs_dir / "final_merged_pos.csv"
        self_healed = False

        for attempt in (1, 2):
            try:
                audits, actual_merged_path = run_audited_duckdb_pipeline(
                    pos_path=self.raw_dir / "pos_weekly_sales.csv",
                    master_clean_path=self.clean_dir / "product_master_clean.csv",
                    shipments_clean_path=self.clean_dir / "client_shipments_clean.csv",
                    merged_out_path=merged_path,
                    db_path=db_path,
                )
                self._log("Stage 2: SQL Audit", f"attempt_{attempt}_passed", {"audits": audits})
                return audits, self_healed, actual_merged_path
            except JoinAuditError as exc:
                self._log("Stage 2: Guardrail Catch", f"attempt_{attempt}_failed", {"error": str(exc)})
                if attempt == 2:
                    raise
                # Reflection remediation: deduplicate product master and retry
                remediation = clean_product_master(
                    raw_path=self.raw_dir / "product_master.csv",
                    clean_path=self.clean_dir / "product_master_clean.csv",
                    expected_upc_len=int(self.rules["expected_upc_length"]),
                    deduplicate=True,
                )
                self_healed = True
                self._log("Stage 2: Self-Heal", "clean_product_master_deduplicate", remediation)

        raise RuntimeError("Unreachable state in self-healing join loop.")

    def _run_qbr_analyst_agent(self, join_audits: list[dict[str, Any]]) -> tuple[Path, dict[str, Any]]:
        """Stage 3: Run DuckDB BI SQL queries, investigate SKU anomalies, and verify claims."""
        db_path = self.outputs_dir / "cpg_bi.duckdb"

        totals = query_duckdb_bi(db_path, "executive_totals")[0]
        ret_rows = query_duckdb_bi(db_path, "retailer_sell_through")
        cat_rows = query_duckdb_bi(db_path, "category_sell_through")
        promo_rows = query_duckdb_bi(db_path, "promo_lift")
        movers = query_duckdb_bi(db_path, "sku_h2_vs_h1_movers")

        top_3 = movers[:3]
        bottom_3 = sorted(movers[-3:], key=lambda r: float(r["h2_vs_h1_dollars"]))

        # Autonomous drill-down on the #1 growth driver and #1 declining SKU
        top_sku = top_3[0]
        bot_sku = bottom_3[0]
        top_drill = query_duckdb_bi(db_path, "sku_retailer_half_drilldown", sku_id=top_sku["SKU_ID"])
        bot_drill = query_duckdb_bi(db_path, "sku_retailer_half_drilldown", sku_id=bot_sku["SKU_ID"])

        evidence = {
            "executive_totals": totals,
            "retailer_sell_through": ret_rows,
            "category_sell_through": cat_rows,
            "promo_lift": promo_rows,
            "top_3_skus": top_3,
            "bottom_3_skus": bottom_3,
            "top_sku_drilldown": top_drill,
            "bottom_sku_drilldown": bot_drill,
        }
        self._log(
            "Stage 3: QBR Analyst",
            "duckdb_sql_investigations",
            {"investigated_skus": [top_sku["SKU_ID"], bot_sku["SKU_ID"]], "queries_executed": 7},
        )

        # Build verified narrative (local grounded synthesis by default; Gemini optional)
        narrative = _build_local_root_cause_narrative(top_sku, top_drill, bot_sku, bot_drill, cat_rows)
        if self.client.use_live_llm:
            decision = self.client.request_gemini(
                system_prompt=(
                    "You are a CPG BI Analyst. Write 3 concise bullet points explaining the top growth SKU, "
                    "steepest declining SKU, and highest category sell-through using ONLY numbers from the JSON."
                ),
                user_prompt=f"Verified DuckDB SQL evidence: {json.dumps(evidence)}",
                tool_declarations=[
                    {
                        "name": "publish_qbr_narrative",
                        "description": "Submit grounded QBR bullet commentary using only verified numbers.",
                        "parameters": {
                            "type": "OBJECT",
                            "properties": {"markdown_bullets": {"type": "STRING"}},
                            "required": ["markdown_bullets"],
                        },
                    }
                ],
            )
            if decision.tool_calls:
                candidate = decision.tool_calls[0]["args"].get("markdown_bullets", "")
                check = verify_claims_against_evidence(candidate, evidence)
                if check["passed"] and candidate.strip():
                    narrative = candidate.strip()

        claim_check = verify_claims_against_evidence(narrative, evidence)
        self._log("Stage 3: Claim Verifier", "verify_claims_against_evidence", claim_check)
        if not claim_check["passed"]:
            raise ValueError(f"Unverified AI claims detected: {claim_check['unverified_claims']}")

        # Promo lift metrics
        non_promo = next(r for r in promo_rows if r["Promo_Flag"] == "N")
        promo = next(r for r in promo_rows if r["Promo_Flag"] == "Y")
        unit_lift = ((promo["avg_units_per_obs"] / non_promo["avg_units_per_obs"]) - 1) * 100
        dollar_lift = ((promo["avg_dollars_per_obs"] / non_promo["avg_dollars_per_obs"]) - 1) * 100
        tdp_lift = ((promo["avg_tdps"] / non_promo["avg_tdps"]) - 1) * 100

        ret_table = _format_markdown_table(
            ["Retailer", "POS Dollars", "POS Units", "Ship Dollars", "Ship Units", "Unit Sell-Through %", "POS / Ship $"],
            [
                [
                    r["Retailer"],
                    f"${r['pos_dollars']:,.2f}",
                    f"{r['pos_units']:,}",
                    f"${r['ship_dollars']:,.2f}",
                    f"{r['ship_units']:,}",
                    f"{r['sell_through_pct']:.1f}%",
                    f"{r['pos_to_ship_ratio']:.2f}x",
                ]
                for r in ret_rows
            ],
        )
        cat_table = _format_markdown_table(
            ["Category", "POS Dollars", "POS Units", "Ship Dollars", "Ship Units", "Unit Sell-Through %", "POS / Ship $"],
            [
                [
                    r["Category"],
                    f"${r['pos_dollars']:,.2f}",
                    f"{r['pos_units']:,}",
                    f"${r['ship_dollars']:,.2f}",
                    f"{r['ship_units']:,}",
                    f"{r['sell_through_pct']:.1f}%",
                    f"{r['pos_to_ship_ratio']:.2f}x",
                ]
                for r in cat_rows
            ],
        )
        promo_table = _format_markdown_table(
            ["Promo", "Obs", "Total POS $", "Total Units", "Avg $ / Obs", "Avg Units / Obs", "Avg Retail Price", "Avg TDPs"],
            [
                [
                    r["Promo_Flag"],
                    f"{r['obs']:,}",
                    f"${r['total_pos_dollars']:,.2f}",
                    f"{r['total_pos_units']:,}",
                    f"${r['avg_dollars_per_obs']:,.2f}",
                    f"{r['avg_units_per_obs']:,.1f}",
                    f"${r['avg_retail_price']:.2f}",
                    f"{r['avg_tdps']:.1f}",
                ]
                for r in promo_rows
            ],
        )

        def fmt_sku_rows(items: list[dict[str, Any]]) -> list[list[str]]:
            return [
                [
                    r["SKU_ID"],
                    r["Product_Description"],
                    r["Category"],
                    f"${r['total_pos_dollars']:,.2f}",
                    f"${r['h1_dollars']:,.2f}",
                    f"${r['h2_dollars']:,.2f}",
                    f"{'+' if r['h2_vs_h1_dollars'] >= 0 else '-'}${abs(r['h2_vs_h1_dollars']):,.2f}",
                    f"{r['h2_vs_h1_pct']:+.1f}%",
                ]
                for r in items
            ]

        sku_headers = ["SKU_ID", "Description", "Category", "4-Wk POS $", "Wks 1-2 $", "Wks 3-4 $", "H2 vs H1 $", "H2 vs H1 %"]
        top_table = _format_markdown_table(sku_headers, fmt_sku_rows(top_3))
        bot_table = _format_markdown_table(sku_headers, fmt_sku_rows(bottom_3))

        report = f"""# QBR Exception Brief — 4-Week Synthetic CPG Performance

**Period Covered:** {totals['start_week']} through {totals['end_week']} (4 weeks)  
**Data Governance Audit:** {totals['pos_rows']:,} POS rows audited in DuckDB SQL; zero fan-out inflation; `Dollar_Sales` verified at **${totals['total_pos_dollars']:,.2f}** ({len(join_audits)} SQL join gates passed; {claim_check['total_numeric_claims_checked']} AI narrative claims verified).

---

## Executive Snapshot
- **Total POS Dollar Sales:** ${totals['total_pos_dollars']:,.2f}
- **Total POS Unit Sales:** {totals['total_pos_units']:,} units
- **Total Client Shipments:** ${totals['total_ship_dollars']:,.2f} ({totals['total_ship_units']:,} units)
- **Overall Unit Sell-Through (POS Units / Shipped Units):** {totals['overall_sell_through_pct']:.1f}%
- **Promo Velocity Lift:** Promotional observations averaged **{unit_lift:+.1f}%** more units and **{dollar_lift:+.1f}%** more dollars per market-week than non-promo observations (**{tdp_lift:+.1f}%** TDP lift).

---

## Agentic Root-Cause Insights (Verified Against DuckDB SQL)
{narrative}

---

## 1. Retailer Performance & Shipments vs. POS Sell-Through
{ret_table}

---

## 2. Category Performance & Shipments vs. POS Sell-Through
{cat_table}

---

## 3. Promo vs. Non-Promo Lift
{promo_table}

---

## 4. SKU Exception Flags (Weeks 3–4 vs. Weeks 1–2 Dollar Growth)

### Top 3 Growth Drivers
{top_table}

### Bottom 3 Underperforming SKUs
{bot_table}
"""
        qbr_path = self.outputs_dir / "qbr_summary.md"
        qbr_path.write_text(report, encoding="utf-8")
        return qbr_path, claim_check

    def run(self, simulate_fault: bool = False) -> AgentRunResult:
        """Execute all three agentic stages and persist a structured JSON audit log."""
        start = time.perf_counter()

        self._triage_and_clean(simulate_fault=simulate_fault)
        join_audits, self_healed, actual_merged_path = self._run_self_healing_sql_joins()
        qbr_path, claim_check = self._run_qbr_analyst_agent(join_audits)

        elapsed = round(time.perf_counter() - start, 3)
        self.logs_dir.mkdir(parents=True, exist_ok=True)
        audit_log_path = self.logs_dir / "agent_run_audit.json"

        payload = {
            "timestamp_utc": datetime.now(timezone.utc).isoformat(),
            "elapsed_seconds": elapsed,
            "provider": self.client.provider,
            "model": self.client.model,
            "self_healed": self_healed,
            "join_audits": join_audits,
            "claim_verification": claim_check,
            "trace": [asdict(t) for t in self.trace],
        }
        audit_log_path.write_text(json.dumps(payload, indent=2), encoding="utf-8")

        return AgentRunResult(
            elapsed_seconds=elapsed,
            provider=self.client.provider,
            model=self.client.model,
            self_healed=self_healed,
            join_audits=join_audits,
            claim_verification=claim_check,
            qbr_path=str(qbr_path),
            merged_pos_path=str(actual_merged_path),
            audit_log_path=str(audit_log_path),
            trace=self.trace,
        )

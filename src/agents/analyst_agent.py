"""Agent 3: DuckDB BI Analytics, Root-Cause Investigation, Claim Verification & Markdown Brief."""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any, Callable

from src.agents.handoffs import AnalystHandoff, AuditHandoff
from src.llm_client import ToolCallingClient
from src.tools.data_tools import query_duckdb_bi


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
        if abs(val) not in {abs(n) for n in evidence_numbers} and val not in {1.0, 2.0, 3.0, 4.0}:
            unverified.append(token)

    return {
        "total_numeric_claims_checked": len(cited_tokens),
        "unverified_claims": unverified,
        "passed": len(unverified) == 0,
    }


def _build_local_root_cause_narrative(
    top_sku: dict[str, Any],
    top_h1_promo: int,
    top_h2_promo: int,
    bot_sku: dict[str, Any],
    bot_h1_promo: int,
    bot_h2_promo: int,
    cat_rows: list[dict[str, Any]],
) -> str:
    """Synthesize a strictly grounded QBR anomaly narrative from DuckDB SQL drill-downs."""
    top_st_cat = max(cat_rows, key=lambda r: float(r["sell_through_pct"]))

    return (
        f"- **Top Growth Driver ({top_sku['SKU_ID']} — {top_sku['Product_Description']}):** "
        f"POS sales rose **${top_sku['h2_vs_h1_dollars']:,.2f}** (**{top_sku['h2_vs_h1_pct']:+.1f}%**) "
        f"from ${top_sku['h1_dollars']:,.2f} (H1) to ${top_sku['h2_dollars']:,.2f} (H2), "
        f"with promo observations shifting from {top_h1_promo} in H1 to {top_h2_promo} in H2.\n"
        f"- **Steepest Underperformer ({bot_sku['SKU_ID']} — {bot_sku['Product_Description']}):** "
        f"POS sales moved **${bot_sku['h2_vs_h1_dollars']:,.2f}** (**{bot_sku['h2_vs_h1_pct']:+.1f}%**) "
        f"from ${bot_sku['h1_dollars']:,.2f} (H1) to ${bot_sku['h2_dollars']:,.2f} (H2), "
        f"with promo observations moving from {bot_h1_promo} in H1 to {bot_h2_promo} in H2.\n"
        f"- **Inventory Sell-Through Watch ({top_st_cat['Category']}):** "
        f"Unit sell-through reached **{top_st_cat['sell_through_pct']:.1f}%** "
        f"({top_st_cat['pos_units']:,} POS units vs. {top_st_cat['ship_units']:,} shipped units), "
        f"signaling potential retail inventory drawdown if replenishment lags."
    )


class AnalystAgent:
    """Runs DuckDB BI queries, investigates SKU exceptions, and publishes verified Markdown."""

    def __init__(
        self,
        base_dir: Path,
        client: ToolCallingClient,
        log_fn: Callable[[str, str, dict[str, Any]], None] | None = None,
    ) -> None:
        self.outputs_dir = base_dir / "outputs"
        self.client = client
        self._log_fn = log_fn

    def _log(self, action: str, detail: dict[str, Any]) -> None:
        if self._log_fn:
            self._log_fn("Agent 3 (AnalystAgent)", action, detail)

    def run(self, audit: AuditHandoff) -> AnalystHandoff:
        """Query DuckDB BI views, verify AI claims, and write outputs/qbr_summary.md."""
        db_path = Path(audit.db_path)

        totals = query_duckdb_bi(db_path, "executive_totals")[0]
        ret_rows = query_duckdb_bi(db_path, "retailer_sell_through")
        cat_rows = query_duckdb_bi(db_path, "category_sell_through")
        promo_rows = query_duckdb_bi(db_path, "promo_lift")
        movers = query_duckdb_bi(db_path, "sku_h2_vs_h1_movers")

        top_3 = movers[:3]
        bottom_3 = sorted(movers[-3:], key=lambda r: float(r["h2_vs_h1_dollars"]))

        top_sku = top_3[0]
        bot_sku = bottom_3[0]
        top_drill = query_duckdb_bi(db_path, "sku_retailer_half_drilldown", sku_id=top_sku["SKU_ID"])
        bot_drill = query_duckdb_bi(db_path, "sku_retailer_half_drilldown", sku_id=bot_sku["SKU_ID"])
        promo_obs_summary = {
            "top_h1_promo_obs": sum(int(r["promo_obs"]) for r in top_drill if r["half"] == "H1"),
            "top_h2_promo_obs": sum(int(r["promo_obs"]) for r in top_drill if r["half"] == "H2"),
            "bot_h1_promo_obs": sum(int(r["promo_obs"]) for r in bot_drill if r["half"] == "H1"),
            "bot_h2_promo_obs": sum(int(r["promo_obs"]) for r in bot_drill if r["half"] == "H2"),
        }

        evidence = {
            "executive_totals": totals,
            "retailer_sell_through": ret_rows,
            "category_sell_through": cat_rows,
            "promo_lift": promo_rows,
            "top_3_skus": top_3,
            "bottom_3_skus": bottom_3,
            "top_sku_drilldown": top_drill,
            "bottom_sku_drilldown": bot_drill,
            "promo_obs_summary": promo_obs_summary,
        }
        self._log(
            "duckdb_sql_investigations",
            {"investigated_skus": [top_sku["SKU_ID"], bot_sku["SKU_ID"]], "queries_executed": 7},
        )

        narrative = _build_local_root_cause_narrative(
            top_sku=top_sku,
            top_h1_promo=promo_obs_summary["top_h1_promo_obs"],
            top_h2_promo=promo_obs_summary["top_h2_promo_obs"],
            bot_sku=bot_sku,
            bot_h1_promo=promo_obs_summary["bot_h1_promo_obs"],
            bot_h2_promo=promo_obs_summary["bot_h2_promo_obs"],
            cat_rows=cat_rows,
        )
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
        self._log("verify_claims_against_evidence", claim_check)
        if not claim_check["passed"]:
            raise ValueError(f"Unverified AI claims detected: {claim_check['unverified_claims']}")

        # Compute promo lift safely even if a custom drop-in dataset lacks one promo group
        promo_by_flag = {r["Promo_Flag"]: r for r in promo_rows}
        if "Y" in promo_by_flag and "N" in promo_by_flag:
            promo_r, non_promo_r = promo_by_flag["Y"], promo_by_flag["N"]
            unit_lift = ((promo_r["avg_units_per_obs"] / non_promo_r["avg_units_per_obs"]) - 1) * 100
            dollar_lift = ((promo_r["avg_dollars_per_obs"] / non_promo_r["avg_dollars_per_obs"]) - 1) * 100
            tdp_lift = ((promo_r["avg_tdps"] / non_promo_r["avg_tdps"]) - 1) * 100
        else:
            unit_lift, dollar_lift, tdp_lift = 0.0, 0.0, 0.0

        promo_lifts = {
            "unit_lift_pct": round(float(unit_lift), 1),
            "dollar_lift_pct": round(float(dollar_lift), 1),
            "tdp_lift_pct": round(float(tdp_lift), 1),
        }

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

        report = f"""# QBR Exception Brief — {totals['week_count']}-Week Synthetic CPG Performance

**Period Covered:** {totals['start_week']} through {totals['end_week']} ({totals['week_count']} weeks)  
**Data Governance Audit:** {totals['pos_rows']:,} POS rows audited in DuckDB SQL; zero fan-out inflation; `Dollar_Sales` verified at **${totals['total_pos_dollars']:,.2f}** ({len(audit.join_audits)} SQL join gates passed; {claim_check['total_numeric_claims_checked']} AI narrative claims verified).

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

## 4. SKU Exception Flags (H2 vs. H1 Dollar Growth)

### Top 3 Growth Drivers
{top_table}

### Bottom 3 Underperforming SKUs
{bot_table}
"""
        qbr_path = self.outputs_dir / "qbr_summary.md"
        qbr_path.parent.mkdir(parents=True, exist_ok=True)
        qbr_path.write_text(report, encoding="utf-8")

        return AnalystHandoff(
            totals=totals,
            retailer_rows=ret_rows,
            category_rows=cat_rows,
            promo_rows=promo_rows,
            promo_lifts=promo_lifts,
            top_3_skus=top_3,
            bottom_3_skus=bottom_3,
            all_sku_movers=movers,
            narrative=narrative,
            claim_verification=claim_check,
            qbr_summary_path=str(qbr_path),
        )

"""Agent 1: Schema Contract Validation, Metadata Triage, and Dynamic Retailer Registration."""

from __future__ import annotations

import json
from dataclasses import asdict
from pathlib import Path
from typing import Any, Callable

from src.agents.handoffs import TraceEvent, TriageHandoff
from src.llm_client import ToolCallingClient
from src.tools.data_tools import (
    SchemaContractError,
    clean_product_master,
    detect_and_register_retailers,
    load_governance_rules,
    profile_raw_tables,
    standardize_client_shipments,
    validate_raw_schemas,
)
from src.tools.file_checks import run_file_checks


class TriageAgent:
    """Validates CSV contracts, inspects metadata only, registers new retailers, and cleans."""

    def __init__(
        self,
        base_dir: Path,
        client: ToolCallingClient,
        log_fn: Callable[[str, str, dict[str, Any]], None] | None = None,
    ) -> None:
        self.base_dir = base_dir
        self.raw_dir = base_dir / "raw_data"
        self.clean_dir = base_dir / "clean_data"
        self.config_path = base_dir / "configs" / "retailer_rules.json"
        self.client = client
        self._log_fn = log_fn
        self.local_trace: list[TraceEvent] = []

    def _log(self, action: str, detail: dict[str, Any]) -> None:
        stage = "Agent 1 (TriageAgent)"
        if self._log_fn:
            self._log_fn(stage, action, detail)
        self.local_trace.append(TraceEvent(stage=stage, action=action, detail=detail))

    def run(self, simulate_fault: bool = False) -> TriageHandoff:
        """Execute schema check, metadata profiling, retailer detection, and staging."""
        rules = load_governance_rules(self.config_path)
        checks = run_file_checks(self.raw_dir, rules)
        self._log("file_checks", {"checks": [asdict(c) for c in checks]})
        blockers = [str(c) for c in checks if c.level == "blocker"]
        if blockers:
            raise SchemaContractError("\n".join(blockers))

        schemas = validate_raw_schemas(self.raw_dir)
        self._log("validate_raw_schemas", {"validated_files": list(schemas.keys())})

        expected_upc_len = int(rules.get("expected_upc_length", 12))

        profile = profile_raw_tables(self.raw_dir, expected_upc_len=expected_upc_len)
        self._log("profile_raw_tables", profile)

        # Dynamically detect and register any unmapped retailer codes (e.g., ALDI -> Aldi)
        rules, newly_registered = detect_and_register_retailers(
            pos_retailers=profile["pos_weekly_sales"]["retailers"],
            shipment_abbrevs=profile["client_shipments"]["distinct_retailer_abbrevs"],
            rules=rules,
            config_path=self.config_path,
        )
        if newly_registered:
            self._log(
                "register_new_retailers",
                {
                    "newly_registered_retailers": newly_registered,
                    "human_review_required": True,
                    "config_updated": str(self.config_path),
                },
            )

        tool_decls = [
            {
                "name": "clean_product_master",
                "description": "Stage product_master.csv with 12-digit UPCs and deduplicated SKU_IDs.",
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
                "description": "Map retailer abbreviations to canonical names and preserve 12-digit UPCs.",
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
                    "You are a CPG Data Governance Triage Agent. Inspect metadata anomalies and call "
                    "clean_product_master and standardize_client_shipments. Never modify raw_data."
                ),
                user_prompt=(
                    f"Metadata profile (no raw rows): {json.dumps(profile)}. "
                    f"Governance rules: {json.dumps(rules)}."
                ),
                tool_declarations=tool_decls,
            )
            planned_calls = decision.tool_calls
        else:
            planned_calls = [
                {
                    "name": "clean_product_master",
                    "args": {
                        "expected_upc_len": expected_upc_len,
                        # If simulate_fault=True, omit deduplication on pass 1 so AuditAgent catches it
                        "deduplicate": not simulate_fault,
                    },
                },
                {
                    "name": "standardize_client_shipments",
                    "args": {"expected_upc_len": expected_upc_len},
                },
            ]

        self._log("planned_tool_calls", {"calls": planned_calls})

        master_clean_path = self.clean_dir / "product_master_clean.csv"
        shipments_clean_path = self.clean_dir / "client_shipments_clean.csv"
        cleaning_results: dict[str, Any] = {}

        for call in planned_calls:
            if call["name"] == "clean_product_master":
                res = clean_product_master(
                    raw_path=self.raw_dir / "product_master.csv",
                    clean_path=master_clean_path,
                    expected_upc_len=int(call["args"].get("expected_upc_len", expected_upc_len)),
                    deduplicate=bool(call["args"].get("deduplicate", True)),
                )
                cleaning_results["product_master"] = res
                self._log("clean_product_master", res)
            elif call["name"] == "standardize_client_shipments":
                res = standardize_client_shipments(
                    raw_path=self.raw_dir / "client_shipments.csv",
                    clean_path=shipments_clean_path,
                    retailer_map=rules["retailer_abbrev_map"],
                    expected_upc_len=int(call["args"].get("expected_upc_len", expected_upc_len)),
                )
                cleaning_results["client_shipments"] = res
                self._log("standardize_client_shipments", res)

        # Ensure both staging tables exist even if a live LLM omitted one tool call
        if "product_master" not in cleaning_results:
            res = clean_product_master(
                raw_path=self.raw_dir / "product_master.csv",
                clean_path=master_clean_path,
                expected_upc_len=expected_upc_len,
                deduplicate=not simulate_fault,
            )
            cleaning_results["product_master"] = res
        if "client_shipments" not in cleaning_results:
            res = standardize_client_shipments(
                raw_path=self.raw_dir / "client_shipments.csv",
                clean_path=shipments_clean_path,
                retailer_map=rules["retailer_abbrev_map"],
                expected_upc_len=expected_upc_len,
            )
            cleaning_results["client_shipments"] = res

        return TriageHandoff(
            schemas_validated=schemas,
            profile=profile,
            newly_registered_retailers=newly_registered,
            cleaning_results=cleaning_results,
            pos_raw_path=str(self.raw_dir / "pos_weekly_sales.csv"),
            master_clean_path=str(master_clean_path),
            shipments_clean_path=str(shipments_clean_path),
            warnings=[str(c) for c in checks if c.level == "warning"],
        )

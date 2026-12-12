"""Agent 2: DuckDB SQL Join Execution, Parity Guardrails, and Self-Healing Recovery."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Callable

from src.agents.handoffs import AuditHandoff, TriageHandoff
from src.tools.data_tools import (
    JoinAuditError,
    clean_product_master,
    load_governance_rules,
    run_audited_duckdb_pipeline,
)


class AuditAgent:
    """Executes SQL LEFT JOINs in DuckDB and self-heals duplicate-key fan-out faults."""

    def __init__(
        self,
        base_dir: Path,
        log_fn: Callable[[str, str, dict[str, Any]], None] | None = None,
    ) -> None:
        self.base_dir = base_dir
        self.outputs_dir = base_dir / "outputs"
        self.config_path = base_dir / "configs" / "retailer_rules.json"
        self._log_fn = log_fn

    def _log(self, action: str, detail: dict[str, Any]) -> None:
        if self._log_fn:
            self._log_fn("Agent 2 (AuditAgent)", action, detail)

    def run(self, triage: TriageHandoff) -> AuditHandoff:
        """Run audited DuckDB SQL joins with a reflection retry loop on fan-out errors."""
        rules = load_governance_rules(self.config_path)
        expected_upc_len = int(rules.get("expected_upc_length", 12))
        db_path = self.outputs_dir / "cpg_bi.duckdb"
        merged_path = self.outputs_dir / "final_merged_pos.csv"
        self_healed = False

        for attempt in (1, 2):
            try:
                audits, actual_merged_path = run_audited_duckdb_pipeline(
                    pos_path=Path(triage.pos_raw_path),
                    master_clean_path=Path(triage.master_clean_path),
                    shipments_clean_path=Path(triage.shipments_clean_path),
                    merged_out_path=merged_path,
                    db_path=db_path,
                )
                self._log(f"sql_audit_attempt_{attempt}_passed", {"audits": audits})
                return AuditHandoff(
                    join_audits=audits,
                    self_healed=self_healed,
                    db_path=str(db_path),
                    merged_pos_path=str(actual_merged_path),
                )
            except JoinAuditError as exc:
                self._log(f"sql_guardrail_caught_attempt_{attempt}", {"error": str(exc)})
                if attempt == 2:
                    raise
                remediation = clean_product_master(
                    raw_path=self.base_dir / "raw_data" / "product_master.csv",
                    clean_path=Path(triage.master_clean_path),
                    expected_upc_len=expected_upc_len,
                    deduplicate=True,
                )
                self_healed = True
                self._log("self_heal_clean_product_master", remediation)

        raise RuntimeError("Unreachable state in AuditAgent self-healing loop.")

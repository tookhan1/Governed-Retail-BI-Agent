"""Four-Agent BI Orchestrator coordinating Triage -> Audit -> Analyst -> Deliverable."""

from __future__ import annotations

import json
import time
from dataclasses import asdict
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Callable

from src.agents.analyst_agent import AnalystAgent
from src.agents.audit_agent import AuditAgent
from src.agents.deliverable_agent import DeliverableAgent
from src.agents.handoffs import OrchestratorRunResult, TraceEvent
from src.agents.triage_agent import TriageAgent
from src.llm_client import ToolCallingClient


class AgenticBIOrchestrator:
    """Coordinates the four specialized CPG BI agents with JSON handoffs and audit logs."""

    def __init__(self, base_dir: Path, mode: str = "offline") -> None:
        self.base_dir = base_dir
        self.logs_dir = base_dir / "logs"
        self.client = ToolCallingClient(mode=mode)
        self.trace: list[TraceEvent] = []

    def _record(self, stage: str, action: str, detail: dict[str, Any]) -> None:
        self.trace.append(TraceEvent(stage=stage, action=action, detail=detail))

    def run(
        self,
        simulate_fault: bool = False,
        on_stage: Callable[[str], None] | None = None,
    ) -> OrchestratorRunResult:
        """Execute all four agents sequentially and persist logs/agent_run_audit.json.

        `on_stage` is called with each agent's name just before that agent starts.
        """
        start = time.perf_counter()
        announce = on_stage or (lambda _stage: None)

        triage_agent = TriageAgent(self.base_dir, self.client, log_fn=self._record)
        audit_agent = AuditAgent(self.base_dir, log_fn=self._record)
        analyst_agent = AnalystAgent(self.base_dir, self.client, log_fn=self._record)
        deliverable_agent = DeliverableAgent(self.base_dir, log_fn=self._record)

        announce("Triage")
        triage_handoff = triage_agent.run(simulate_fault=simulate_fault)
        announce("Audit")
        audit_handoff = audit_agent.run(triage_handoff)
        announce("Analyst")
        analyst_handoff = analyst_agent.run(audit_handoff)
        announce("Deliverables")
        deliverable_handoff = deliverable_agent.run(audit_handoff, analyst_handoff)

        elapsed = round(time.perf_counter() - start, 3)
        self.logs_dir.mkdir(parents=True, exist_ok=True)
        audit_log_path = self.logs_dir / "agent_run_audit.json"

        payload = {
            "timestamp_utc": datetime.now(timezone.utc).isoformat(),
            "elapsed_seconds": elapsed,
            "provider": self.client.provider,
            "model": self.client.model,
            "newly_registered_retailers": triage_handoff.newly_registered_retailers,
            "warnings": triage_handoff.warnings,
            "self_healed": audit_handoff.self_healed,
            "join_audits": audit_handoff.join_audits,
            "claim_verification": analyst_handoff.claim_verification,
            "deliverables": {
                "qbr_summary_md": analyst_handoff.qbr_summary_path,
                "qbr_presentation_pptx": deliverable_handoff.pptx_path,
                "qbr_workbook_xlsx": deliverable_handoff.xlsx_path,
                "merged_pos_csv": audit_handoff.merged_pos_path,
            },
            "handoffs": {
                "triage_to_audit": asdict(triage_handoff),
                "audit_to_analyst": asdict(audit_handoff),
                "deliverable": asdict(deliverable_handoff),
            },
            "trace": [asdict(t) for t in self.trace],
        }
        audit_log_path.write_text(json.dumps(payload, indent=2), encoding="utf-8")

        return OrchestratorRunResult(
            elapsed_seconds=elapsed,
            provider=self.client.provider,
            model=self.client.model,
            newly_registered_retailers=triage_handoff.newly_registered_retailers,
            self_healed=audit_handoff.self_healed,
            join_audits=audit_handoff.join_audits,
            claim_verification=analyst_handoff.claim_verification,
            qbr_path=analyst_handoff.qbr_summary_path,
            pptx_path=deliverable_handoff.pptx_path,
            xlsx_path=deliverable_handoff.xlsx_path,
            merged_pos_path=audit_handoff.merged_pos_path,
            audit_log_path=str(audit_log_path),
            trace=self.trace,
            warnings=triage_handoff.warnings,
            analysis=analyst_handoff,
            db_path=audit_handoff.db_path,
        )

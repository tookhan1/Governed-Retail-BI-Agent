"""Typed JSON-serializable handoff contracts passed between the four BI agents."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any


@dataclass
class TraceEvent:
    """Single auditable step emitted by any agent in the pipeline."""

    stage: str
    action: str
    detail: dict[str, Any]


@dataclass
class TriageHandoff:
    """Structured output passed from TriageAgent to AuditAgent."""

    schemas_validated: dict[str, list[str]]
    profile: dict[str, Any]
    newly_registered_retailers: dict[str, str]
    cleaning_results: dict[str, Any]
    pos_raw_path: str
    master_clean_path: str
    shipments_clean_path: str
    warnings: list[str] = field(default_factory=list)


@dataclass
class AuditHandoff:
    """Structured output passed from AuditAgent to AnalystAgent & DeliverableAgent."""

    join_audits: list[dict[str, Any]]
    self_healed: bool
    db_path: str
    merged_pos_path: str


@dataclass
class AnalystHandoff:
    """Structured output passed from AnalystAgent to DeliverableAgent."""

    totals: dict[str, Any]
    retailer_rows: list[dict[str, Any]]
    category_rows: list[dict[str, Any]]
    promo_rows: list[dict[str, Any]]
    promo_lifts: dict[str, float]
    top_3_skus: list[dict[str, Any]]
    bottom_3_skus: list[dict[str, Any]]
    all_sku_movers: list[dict[str, Any]]
    narrative: str
    claim_verification: dict[str, Any]
    qbr_summary_path: str


@dataclass
class DeliverableHandoff:
    """Structured output returned by DeliverableAgent."""

    pptx_path: str
    xlsx_path: str


@dataclass
class OrchestratorRunResult:
    """Complete execution summary across all four specialized agents."""

    elapsed_seconds: float
    provider: str
    model: str
    newly_registered_retailers: dict[str, str]
    self_healed: bool
    join_audits: list[dict[str, Any]]
    claim_verification: dict[str, Any]
    qbr_path: str
    pptx_path: str
    xlsx_path: str
    merged_pos_path: str
    audit_log_path: str
    trace: list[TraceEvent] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    analysis: AnalystHandoff | None = None
    db_path: str = ""

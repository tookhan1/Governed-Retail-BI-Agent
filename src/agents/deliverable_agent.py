"""Agent 4: Client-Ready PowerPoint (.pptx) and Excel (.xlsx) Deliverable Builder."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Callable

from src.agents.handoffs import AnalystHandoff, AuditHandoff, DeliverableHandoff
from src.deck_builder import build_deck
from src.web_report import build_overview, load_tables
from src.workbook_builder import build_workbook


def _safe_save(save_fn: Callable[[Path], Any], target_path: Path) -> Path:
    """Save Office deliverable, falling back to a _latest sibling if locked by a viewer."""
    target_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        save_fn(target_path)
        return target_path
    except PermissionError:
        fallback = target_path.with_name(f"{target_path.stem}_latest{target_path.suffix}")
        save_fn(fallback)
        return fallback


class DeliverableAgent:
    """Generates executive PowerPoint (.pptx) and Excel (.xlsx) deliverables."""

    def __init__(
        self,
        base_dir: Path,
        log_fn: Callable[[str, str, dict[str, Any]], None] | None = None,
    ) -> None:
        self.outputs_dir = base_dir / "outputs"
        self._log_fn = log_fn

    def _log(self, action: str, detail: dict[str, Any]) -> None:
        if self._log_fn:
            self._log_fn("Agent 4 (DeliverableAgent)", action, detail)

    def _build_pptx(self, audit: AuditHandoff, analyst: AnalystHandoff) -> Path:
        deck = build_deck(
            overview=build_overview(audit.db_path),
            promo_rows=analyst.promo_rows,
            audits=audit.join_audits,
            claims=analyst.claim_verification["total_numeric_claims_checked"],
        )
        return _safe_save(lambda p: deck.save(str(p)), self.outputs_dir / "qbr_presentation.pptx")

    def _build_xlsx(self, audit: AuditHandoff, analyst: AnalystHandoff) -> Path:
        pos, ship, _ = load_tables(audit.db_path)
        content = build_workbook(
            overview=build_overview(audit.db_path),
            pos=pos,
            ship=ship,
            audits=audit.join_audits,
            claims=analyst.claim_verification["total_numeric_claims_checked"],
        )
        return _safe_save(lambda p: p.write_bytes(content), self.outputs_dir / "qbr_workbook.xlsx")

    def run(self, audit: AuditHandoff, analyst: AnalystHandoff) -> DeliverableHandoff:
        """Build PowerPoint and Excel deliverables from verified SQL outputs."""
        pptx_path = self._build_pptx(audit, analyst)
        xlsx_path = self._build_xlsx(audit, analyst)
        self._log(
            "build_office_deliverables",
            {"pptx_path": str(pptx_path), "xlsx_path": str(xlsx_path)},
        )
        return DeliverableHandoff(pptx_path=str(pptx_path), xlsx_path=str(xlsx_path))

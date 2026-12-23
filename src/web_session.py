"""The two steps the website asks Python for: check the files, then build the review."""

from __future__ import annotations

from dataclasses import asdict
from pathlib import Path
from typing import Any, Callable

from src.agents.orchestrator import AgenticBIOrchestrator
from src.run_workspace import build_results_zip, create_run_workspace
from src.tools.data_tools import load_governance_rules
from src.tools.file_checks import run_file_checks
from src.web_report import build_web_report


def check_files(files: dict[str, bytes], runs_root: Path, config_path: Path) -> dict[str, Any]:
    """Save the three CSVs in their own folder and report what was found.

    `status` is 'ready', 'confirm' (warnings to accept first) or 'blocked'.
    """
    workspace = create_run_workspace(runs_root, files, config_path)
    checks = run_file_checks(workspace / "raw_data", load_governance_rules(config_path))
    levels = {c.level for c in checks}
    status = "blocked" if "blocker" in levels else "confirm" if "warning" in levels else "ready"
    return {"workspace": str(workspace), "status": status, "checks": [asdict(c) for c in checks]}


def build_review(
    workspace: str | Path, on_stage: Callable[[str], None] | None = None
) -> dict[str, Any]:
    """Run the pipeline offline and return the page data plus the files to download."""
    base_dir = Path(workspace)
    announce = on_stage or (lambda _stage: None)
    checks = run_file_checks(
        base_dir / "raw_data", load_governance_rules(base_dir / "configs" / "retailer_rules.json")
    )
    result = AgenticBIOrchestrator(base_dir=base_dir, mode="offline").run(on_stage=announce)
    announce("Page")
    return {
        "report": build_web_report(result, checks),
        "files": {
            "qbr_presentation.pptx": Path(result.pptx_path).read_bytes(),
            "qbr_workbook.xlsx": Path(result.xlsx_path).read_bytes(),
            "qbr_summary.md": Path(result.qbr_path).read_bytes(),
            "final_merged_pos.csv": Path(result.merged_pos_path).read_bytes(),
            "qbr_results.zip": build_results_zip(result),
        },
    }

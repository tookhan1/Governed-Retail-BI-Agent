"""Keep every import in its own folder, and bundle its results for download."""

from __future__ import annotations

import io
import shutil
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path

from src.agents.handoffs import OrchestratorRunResult
from src.tools.data_tools import REQUIRED_SCHEMAS


def create_run_workspace(runs_root: Path, files: dict[str, bytes], config_path: Path) -> Path:
    """Save the CSVs and a copy of the retailer rules in a new folder under `runs_root`."""
    unexpected = sorted(set(files) - set(REQUIRED_SCHEMAS))
    if unexpected:
        raise ValueError(f"Unexpected file name(s): {', '.join(unexpected)}")

    runs_root.mkdir(parents=True, exist_ok=True)
    prefix = datetime.now().strftime("%Y%m%d-%H%M%S-")
    workspace = Path(tempfile.mkdtemp(prefix=prefix, dir=runs_root))
    (workspace / "raw_data").mkdir()
    (workspace / "configs").mkdir()
    for name, content in files.items():
        (workspace / "raw_data" / name).write_bytes(content)
    shutil.copyfile(config_path, workspace / "configs" / "retailer_rules.json")
    return workspace


def build_results_zip(result: OrchestratorRunResult) -> bytes:
    """Bundle the deliverables, merged data and audit log into one ZIP."""
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
        for path in (
            result.pptx_path,
            result.xlsx_path,
            result.qbr_path,
            result.merged_pos_path,
            result.audit_log_path,
        ):
            archive.write(path, Path(path).name)
    return buffer.getvalue()

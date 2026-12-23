"""Retail QBR Builder: import CSVs, check them, run the pipeline, download the results.

Start it with run_ui.bat, or: python -m streamlit run app.py
"""

from __future__ import annotations

import hashlib
import os
import re
from pathlib import Path

import streamlit as st

from src.agents.handoffs import OrchestratorRunResult
from src.agents.orchestrator import AgenticBIOrchestrator
from src.run_workspace import build_results_zip, create_run_workspace
from src.tools.data_tools import load_governance_rules
from src.tools.file_checks import FileCheck, run_file_checks

ROOT = Path(__file__).resolve().parent
RUNS_DIR = Path(os.environ.get("QBR_RUNS_DIR", ROOT / "runs"))
CONFIG_PATH = ROOT / "configs" / "retailer_rules.json"

SLOTS = {
    "pos_weekly_sales.csv": "Sales",
    "product_master.csv": "Products",
    "client_shipments.csv": "Shipments",
}
SAMPLES = {"sample": ROOT / "raw_data", "aldi": ROOT / "sample_aldi_dropin"}
STAGES = {
    "Triage": "Triage: cleaning the files",
    "Audit": "Audit: joining tables and checking the totals",
    "Analyst": "Analyst: finding what moved and writing it up",
    "Deliverables": "Deliverables: building PowerPoint and Excel",
}
ICONS = {"blocker": "🛑", "warning": "⚠️", "ok": "✅"}

SALES_COLUMNS = {
    "pos_dollars": st.column_config.NumberColumn("Sales $", format="dollar"),
    "pos_units": st.column_config.NumberColumn("Units sold", format="localized"),
    "ship_dollars": st.column_config.NumberColumn("Shipments $", format="dollar"),
    "ship_units": st.column_config.NumberColumn("Units shipped", format="localized"),
    "sell_through_pct": st.column_config.NumberColumn("Sell-through", format="%.1f%%"),
    "pos_to_ship_ratio": st.column_config.NumberColumn("Sales / shipments", format="%.2fx"),
}
PRODUCT_COLUMNS = {
    "SKU_ID": "Product ID",
    "Product_Description": "Product",
    "total_pos_dollars": st.column_config.NumberColumn("Sales $", format="dollar"),
    "h1_dollars": st.column_config.NumberColumn("H1 $", format="dollar"),
    "h2_dollars": st.column_config.NumberColumn("H2 $", format="dollar"),
    "h2_vs_h1_dollars": st.column_config.NumberColumn("Change $", format="dollar"),
    "h2_vs_h1_pct": st.column_config.NumberColumn("Change %", format="%.1f%%"),
}


def plain(text: str) -> str:
    """Escape Markdown so file contents, $ amounts and column_names show exactly as written."""
    return re.sub(r"([\\`*_{}\[\]()#+\-!$<>|~:])", r"\\\1", text)


def use_sample(name: str) -> None:
    """Switch to a built-in sample and empty the upload boxes."""
    st.session_state.source = name
    st.session_state.upload_round = st.session_state.get("upload_round", 0) + 1


def use_uploads() -> None:
    st.session_state.source = "upload"


def choose_files() -> dict[str, bytes]:
    """Draw the import step and return the chosen files by their expected names."""
    st.subheader("1. Import")
    upload_round = st.session_state.get("upload_round", 0)
    uploads = {}
    for column, (name, label) in zip(st.columns(3), SLOTS.items(), strict=True):
        uploads[name] = column.file_uploader(
            f"{label} CSV",
            type="csv",
            key=f"{name}-{upload_round}",
            on_change=use_uploads,
            help=f"Any file name works. It needs the same columns as {name}.",
        )
    left, right, _ = st.columns([1, 1, 2])
    left.button("Use sample data", on_click=use_sample, args=("sample",), width="stretch")
    right.button("Use Aldi sample", on_click=use_sample, args=("aldi",), width="stretch")
    st.caption("Use synthetic or public data only. Files stay on this computer.")

    source = st.session_state.get("source")
    if source in SAMPLES:
        st.info("Using the Aldi sample." if source == "aldi" else "Using the sample data.")
        return {name: (SAMPLES[source] / name).read_bytes() for name in SLOTS}

    chosen = {name: f.getvalue() for name, f in uploads.items() if f is not None}
    missing = [label for name, label in SLOTS.items() if name not in chosen]
    if chosen and missing:
        st.info(f"Still needed: {', '.join(missing)}")
    return chosen


def prepare(files: dict[str, bytes]) -> None:
    """Give a new set of files its own folder and checks, and drop any earlier results."""
    digest = hashlib.sha256()
    for name, content in sorted(files.items()):
        digest.update(f"{name}:{len(content)}:".encode())
        digest.update(content)
    signature = digest.hexdigest()
    if st.session_state.get("signature") == signature:
        return

    st.session_state.signature = signature
    st.session_state.result = None
    st.session_state.workspace = None
    st.session_state.checks = []
    if len(files) == len(SLOTS):
        workspace = create_run_workspace(RUNS_DIR, files, CONFIG_PATH)
        st.session_state.workspace = workspace
        st.session_state.checks = run_file_checks(
            workspace / "raw_data", load_governance_rules(CONFIG_PATH)
        )


def show_checks(checks: list[FileCheck]) -> bool:
    """Draw the check step and return True when the run may start."""
    st.subheader("2. Check")
    if not checks:
        st.write("Choose your files first.")
        return False

    order = list(ICONS)
    for check in sorted(checks, key=lambda c: order.index(c.level)):
        slot = SLOTS[check.file]
        detail = f"  \n{plain(check.detail)}" if check.detail else ""
        st.markdown(f"{ICONS[check.level]} **{slot}: {plain(check.title)}**{detail}")

    levels = {c.level for c in checks}
    if "blocker" in levels:
        st.error("Fix the items marked 🛑 and import the files again.")
        return False
    if "warning" in levels:
        return st.checkbox(
            "I've read the warnings and want to run anyway",
            key=f"accept-{st.session_state.signature}",
        )
    return True


def run_pipeline() -> None:
    """Run the four agents offline, listing each one as it starts."""
    problem = None
    with st.status("Building your report...", expanded=True) as status:
        try:
            pipeline = AgenticBIOrchestrator(base_dir=st.session_state.workspace, mode="offline")
            st.session_state.result = pipeline.run(on_stage=lambda s: st.write(STAGES[s]))
        except Exception as exc:  # Last line of defence: explain it instead of a traceback.
            st.session_state.result = None
            problem = str(exc) or type(exc).__name__
            status.update(label="The run stopped", state="error")
        else:
            status.update(label="Report ready", state="complete", expanded=False)
    if problem:
        st.error(plain(problem))


def show_downloads(result: OrchestratorRunResult) -> None:
    downloads = [
        ("PowerPoint", Path(result.pptx_path).read_bytes(), "qbr_presentation.pptx"),
        ("Excel", Path(result.xlsx_path).read_bytes(), "qbr_workbook.xlsx"),
        ("Summary", Path(result.qbr_path).read_bytes(), "qbr_summary.md"),
        ("Download all (ZIP)", build_results_zip(result), "qbr_results.zip"),
    ]
    for column, (label, data, file_name) in zip(st.columns(4), downloads, strict=True):
        column.download_button(
            label,
            data,
            file_name=file_name,
            on_click="ignore",
            icon=":material/download:",
            type="primary" if file_name.endswith(".zip") else "secondary",
            width="stretch",
        )


def show_audit(result: OrchestratorRunResult) -> None:
    for audit, label in zip(result.join_audits, ("Sales + products", "+ shipments"), strict=True):
        st.markdown(
            f"✅ **{label}:** {audit['before_left_rows']:,} rows before, "
            f"{audit['after_rows']:,} after. "
            f"\\${audit['before_left_dollars']:,.2f} before, \\${audit['after_dollars']:,.2f} after."
        )
    checked = result.claim_verification["total_numeric_claims_checked"]
    st.markdown(f"✅ **Written summary:** {checked} numbers checked against the data.")
    for warning in result.warnings:
        st.markdown(f"⚠️ You accepted this warning: {plain(warning)}")


def show_results(result: OrchestratorRunResult) -> None:
    """Draw headline numbers, tables, the audit and downloads."""
    st.subheader("4. Results")
    analysis = result.analysis
    totals = analysis.totals
    st.caption(f"Weeks ending {totals['start_week']} to {totals['end_week']}")
    metrics = {
        "Sales": f"${totals['total_pos_dollars']:,.0f}",
        "Units sold": f"{totals['total_pos_units']:,}",
        "Shipments": f"${totals['total_ship_dollars']:,.0f}",
        "Sell-through": f"{totals['overall_sell_through_pct']:.1f}%",
    }
    for column, (label, value) in zip(st.columns(4), metrics.items(), strict=True):
        column.metric(label, value, border=True)

    summary, retailers, categories, products, audit = st.tabs(
        ["What moved", "Retailers", "Categories", "Products", "Audit"]
    )
    summary.markdown(analysis.narrative.replace("$", "\\$"))
    summary.caption("H1 is the first half of the weeks and H2 is the second half.")
    retailers.dataframe(analysis.retailer_rows, column_config=SALES_COLUMNS, hide_index=True)
    categories.dataframe(analysis.category_rows, column_config=SALES_COLUMNS, hide_index=True)
    products.dataframe(analysis.all_sku_movers, column_config=PRODUCT_COLUMNS, hide_index=True)
    with audit:
        show_audit(result)
    show_downloads(result)


def main() -> None:
    st.set_page_config(page_title="Retail QBR Builder", page_icon="📊", layout="wide")
    st.title("Retail QBR Builder")
    st.write("Turn three CSVs into a checked PowerPoint deck and Excel workbook.")

    prepare(choose_files())
    ready = show_checks(st.session_state.checks)

    st.subheader("3. Run")
    if st.button("Run", type="primary", disabled=not ready):
        run_pipeline()

    if st.session_state.result:
        show_results(st.session_state.result)


main()

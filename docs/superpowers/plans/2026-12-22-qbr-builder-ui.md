# Retail QBR Builder UI Implementation Plan

> Executed natively in one session, test-first.

**Goal:** a local Streamlit app that imports, checks, runs and downloads the QBR pipeline.
**Architecture:** `file_checks.py` finds problems, `run_workspace.py` isolates each import, the orchestrator reports progress, and `app.py` only displays.
**Tech Stack:** Python, pandas, DuckDB, Streamlit (`>=1.50`), pytest.
**Spec:** `docs/superpowers/specs/2026-12-22-qbr-builder-ui-design.md`

## Global Constraints
- UPCs are read as `str`; `raw_data/` is never written; synthetic data only.
- Row counts and dollar totals are logged before and after every join.

## Review Focus (each has a test)
- Excel-saved dates (`11/7/2026`) sort wrongly as text: blocker.
- UPCs in scientific notation (`4.12E+10`): blocker, never padded.
- Non-UTF-8 or empty file: readable message, not a traceback.
- New files imported after a run: old results must disappear.
- Duplicate shipment keys: blocker before the join fails.

## Tasks
- [x] **1. Checks:** `src/tools/file_checks.py` with `FileCheck(level, file, title, detail)` and `run_file_checks(raw_dir: Path, rules: dict) -> list[FileCheck]`; levels `ok`, `warning`, `blocker`. Extract `match_retailer_codes(...)` from `detect_and_register_retailers`. TriageAgent raises `SchemaContractError` on blockers and logs warnings. Tests: `tests/test_file_checks.py`.
- [x] **2. Progress and workspaces:** `AgenticBIOrchestrator.run(simulate_fault=False, on_stage=None)`; `OrchestratorRunResult.analysis` and `.warnings`; `src/run_workspace.py` with `create_run_workspace(runs_root, files, config_path) -> Path` and `build_results_zip(result) -> bytes`. Tests: `tests/test_run_workspace.py`.
- [x] **3. App:** `app.py`, `.streamlit/config.toml`, `run_ui.bat`, `requirements.txt`, `.gitignore`, README. Tests: `tests/test_app.py` using Streamlit's `AppTest`.
- [x] **4. Verify:** browser run with sample, Aldi and messy files; full test suite.

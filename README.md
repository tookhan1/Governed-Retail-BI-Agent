# Governed Agentic CPG Retail BI & SQL Audit Pipeline

A **100% synthetic** CPG retail reporting and Business Intelligence workflow combining **LLM tool-calling** with **deterministic Python + DuckDB SQL guardrails**. Designed to demonstrate how AI agents can automate data triage, self-heal join faults, and generate QBR executive briefs **without risking financial hallucinations or row fan-out inflation**.

> **Data Privacy Notice:** All datasets in `raw_data/` are **100% synthetic** (generated locally via `generate_dummy_data.py`). No real company, client, retailer, or proprietary POS data is used anywhere in this repository.

---

## Architecture

```text
raw_data/ (immutable CSVs)
  ├── pos_weekly_sales.csv     (500 POS rows, $1,762,681.87)
  ├── product_master.csv       (16 rows: 3 stripped UPCs + 1 duplicate SKU)
  └── client_shipments.csv     (169 rows, messy retailer codes: WMT/TGT/KR)
         │
         ▼  [Stage 1: Metadata Triage Agent — schema/stats only, zero raw rows]
   clean_data/
         │
         ▼  [Stage 2: Self-Healing DuckDB SQL Audit Loop]
         │   • Enforces 12-digit UPCs as VARCHAR strings
         │   • Logs pre/post row counts & Dollar_Sales on every LEFT JOIN
         │   • Rejects duplicate-key fan-out & auto-remediates on retry
         ▼
   outputs/final_merged_pos.csv  (500 rows | $1,762,681.87 | delta = 0)
         │
         ▼  [Stage 3: QBR Analyst Agent + Claim Verifier]
         │   • Runs whitelisted DuckDB BI queries (Retailer, Category, Promo, SKU H2 vs H1)
         │   • Drills down into top/bottom SKU anomalies
         │   • Verifies every cited metric against SQL evidence before publishing
         ▼
   outputs/qbr_summary.md  +  logs/agent_run_audit.json
```

---

## Key Engineering & Governance Features

1. **Privacy-Preserving Metadata Triage (`src/agents/pipeline_agent.py`):** The agent inspects schema profiles, UPC string lengths, and duplicate key counts—never raw transaction rows—to select cleaning tool calls (`clean_product_master`, `standardize_client_shipments`).
2. **12-Digit UPC Text Preservation:** UPCs are enforced as text (`dtype={"UPC": str}` in pandas and `VARCHAR` in DuckDB SQL) end-to-end so leading zeros are never stripped.
3. **Self-Healing SQL Join Guardrails (`src/tools/data_tools.py`):** Every join executes in DuckDB with pre/post `COUNT(*)` and `SUM(Dollar_Sales)` checks. Passing `--simulate-fault` demonstrates the SQL guardrail catching a duplicate-key fan-out error, triggering automatic deduplication, and reconciling at `$1,762,681.87` (`delta = $0.00`).
4. **Anti-Hallucination Claim Verifier (`verify_claims_against_evidence`):** Parses every dollar amount and percentage in the generated QBR narrative and confirms it exists in the DuckDB SQL query outputs.
5. **Dual-Mode Execution (`src/llm_client.py`):** Runs out of the box in **offline deterministic policy mode** (`--mode offline` / default when no API key is set) or with live **Gemini function-calling** when `GEMINI_API_KEY` is configured.

---

## Quick Start

### 1. Create a virtual environment and install dependencies
```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

### 2. (Optional) Regenerate the synthetic raw data
```powershell
.\.venv\Scripts\python.exe generate_dummy_data.py
```

### 3. Run the Agentic BI Pipeline
```powershell
# Standard run (offline policy mode by default; uses Gemini if GEMINI_API_KEY is set)
.\.venv\Scripts\python.exe run_agentic_pipeline.py

# Demonstrate self-healing SQL join recovery
.\.venv\Scripts\python.exe run_agentic_pipeline.py --simulate-fault
```

### 4. Run the Automated Test Suite
```powershell
.\.venv\Scripts\python.exe -m pytest -v
```

---

## Sample Output

- **QBR Executive Brief:** [outputs/qbr_summary.md](outputs/qbr_summary.md)
- **Structured Agent Audit Trace:** [logs/agent_run_audit.json](logs/agent_run_audit.json)

```text
=== AGENTIC BI PIPELINE COMPLETE ===
Provider / Mode : local-policy (gemini-2.5-flash)
Elapsed Time    : 0.365s
Self-Healed     : True
[PASS] SQL Join 1: pos_raw + product_master_clean | Rows: 500 -> 500 (delta +0) | Dollars: $1,762,681.87 -> $1,762,681.87 (delta $+0.00)
[PASS] SQL Join 2: pos_with_master + client_shipments_clean | Rows: 500 -> 500 (delta +0) | Dollars: $1,762,681.87 -> $1,762,681.87 (delta $+0.00)
Claim Verifier  : passed=True (31 claims verified)
```

---

## Repository Layout

```text
├── configs/
│   └── retailer_rules.json        # Externalized retailer code map & UPC rules
├── src/
│   ├── llm_client.py              # Dual-mode Gemini REST + local policy tool-calling client
│   ├── agents/
│   │   └── pipeline_agent.py      # Triage, self-healing loop, QBR analyst & claim verifier
│   └── tools/
│       └── data_tools.py          # Pandas cleaners, DuckDB SQL join audits & BI queries
├── tests/
│   └── test_agentic_pipeline.py   # Pytest data-contract & self-healing tests
├── raw_data/                      # Synthetic immutable source CSVs
├── clean_data/                    # Standardized staging CSVs
├── outputs/                       # Merged POS CSV & QBR markdown brief
├── logs/                          # JSON trace of every agent decision & SQL audit
├── generate_dummy_data.py         # Synthetic CPG dataset generator
├── clean_and_report.py            # Standalone deterministic pandas baseline
├── run_agentic_pipeline.py        # Main agentic CLI entry point
└── requirements.txt
```

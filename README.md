# Governed Retail BI Agent (`governed-retail-bi-agent`)

A **100% synthetic**, multi-agent CPG retail Business Intelligence workflow built with **Python, DuckDB SQL, `python-pptx`, and `openpyxl`**. It pairs **LLM tool-calling** with **deterministic SQL/schema guardrails** to turn raw POS, product master, and shipment CSVs into audited, client-ready **PowerPoint (`.pptx`)**, **Excel (`.xlsx`)**, and **Markdown (`.md`)** QBR deliverables—with zero unverified AI claims and zero row fan-out inflation.

> **Data Privacy Notice:** All datasets in `raw_data/` and `sample_aldi_dropin/` are **100% synthetic**. No real company, client, retailer, or proprietary POS data is used anywhere in this repository.

---

## 4-Agent Architecture

```text
raw_data/ (immutable CSVs)
  ├── pos_weekly_sales.csv
  ├── product_master.csv
  └── client_shipments.csv
         │
         ▼  [Agent 1: TriageAgent — src/agents/triage_agent.py]
         │   • Validates CSV schema contracts (halts cleanly on missing columns)
         │   • Profiles metadata only (zero raw rows sent to LLM)
         │   • Auto-detects new retailers (e.g., ALDI → Aldi) & updates configs/
         │   • Pads 12-digit UPCs & standardizes shipments into clean_data/
         │
         ▼  (JSON Handoff: TriageHandoff)
         │
         ▼  [Agent 2: AuditAgent — src/agents/audit_agent.py]
         │   • Loads tables into DuckDB SQL with UPC locked as VARCHAR text
         │   • Runs SQL LEFT JOINs with pre/post row & Dollar_Sales parity checks
         │   • Self-heals duplicate-key fan-out faults on retry (--simulate-fault)
         │
         ▼  (JSON Handoff: AuditHandoff)
         │
         ▼  [Agent 3: AnalystAgent — src/agents/analyst_agent.py]
         │   • Runs parameterized DuckDB BI queries (Retailer, Category, Promo, SKUs)
         │   • Drills down into top growth & underperforming SKU anomalies
         │   • Runs verify_claims_against_evidence() on all narrative numbers
         │   • Writes outputs/qbr_summary.md
         │
         ▼  (JSON Handoff: AnalystHandoff)
         │
         ▼  [Agent 4: DeliverableAgent — src/agents/deliverable_agent.py]
             • Builds 6-slide executive deck → outputs/qbr_presentation.pptx
             • Builds 4-tab formatted workbook → outputs/qbr_workbook.xlsx
               (12-digit UPC column explicitly locked as '@' Text format)
```

---

## Live Website

**[Open the Retail QBR Builder](https://tookhan1.github.io/Governed-Retail-BI-Agent/)** (nothing to install)

The page opens on a finished review of the sample data: what moved, sold against shipped, promoted against not promoted, sales by week, every product, and the proof that the totals hold. Filter it by retailer, or switch to the Aldi sample. PowerPoint and Excel are optional downloads.

**Use your own files** takes three CSVs, checks them, and redraws the whole page from them. This repository's own Python (`src/`, with pandas and DuckDB) runs inside the visitor's browser through [Pyodide](https://pyodide.org), so there is no server, no API key, and no file ever leaves the computer. The first import downloads about 30 MB.

### Build and preview it locally
```powershell
.\.venv\Scripts\python.exe build_site.py
.\.venv\Scripts\python.exe -m http.server --directory site
```
Then open `http://localhost:8000`.

### How it is published
Every push to `main` runs the tests, builds `site/`, and publishes it with GitHub Actions. This needs **Settings → Pages → Source: GitHub Actions** to be chosen once.

---

## Desktop Version (Streamlit)

Double-click **`run_ui.bat`** for a simpler version of the same tool that runs on your computer.

1. **Import** your sales, products and shipments CSVs, or load one of the two built-in samples.
2. **Check** what was found. Broken files (missing columns, `$` signs, Excel-style dates, lost UPC zeros) stop the run with an explanation. Suspicious ones (repeated rows, blank sales, unknown retailers) ask you to confirm first.
3. **Run** the four agents. The UI always runs offline and never calls an API.
4. **Download** the PowerPoint, Excel workbook, summary, or everything as a ZIP.

Each import is kept in its own folder under `runs/` (ignored by Git), so `raw_data/`, `outputs/` and `configs/` are never changed. Delete old folders in `runs/` whenever you like.

---

## Non-Technical Quick Start (Windows 1-Click)

No coding or terminal experience required:
1. Click **Code → Download ZIP** on GitHub and extract the folder (or open your local project folder).
2. *(Optional)* Drop your own synthetic replacement CSVs (`pos_weekly_sales.csv`, `product_master.csv`, `client_shipments.csv`) into `raw_data/`.
3. Double-click **`run.bat`**.
   - On first run, `run.bat` automatically creates `.venv` and installs all required libraries from `requirements.txt`.
   - When finished, it automatically opens the **`outputs/`** folder containing:
     - `qbr_presentation.pptx` (6-slide executive QBR deck)
     - `qbr_workbook.xlsx` (4-tab formatted Excel workbook with text-locked UPCs)
     - `qbr_summary.md` (auditable Markdown brief)

*(If any CSV has a missing or misnamed column, the Data Contract Gate stops cleanly and tells you exactly which column is missing vs. found.)*

---

## Testing the Aldi Drop-In Kit (`sample_aldi_dropin/`)

To verify how the agents adapt dynamically to a **brand-new retailer** (`Aldi` / `ALDI`) without any code edits:
1. Copy the 3 CSVs from `sample_aldi_dropin/` into `raw_data/` (back up the original `raw_data/` files first, or regenerate them later with `generate_dummy_data.py`).
2. Double-click `run.bat` (or run `.\.venv\Scripts\python.exe run_agentic_pipeline.py`).
3. `TriageAgent` automatically detects `ALDI → Aldi`, registers it in `configs/retailer_rules.json`, logs `"newly_registered_retailers"` in `logs/agent_run_audit.json` for human review, and generates the updated Aldi QBR deck and Excel workbook.

---

## Developer CLI Quick Start

### 1. Set up virtual environment and install dependencies
```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

### 2. Run the 4-Agent Pipeline
```powershell
# Standard run (always offline: no API calls, even if GEMINI_API_KEY is set)
.\.venv\Scripts\python.exe run_agentic_pipeline.py

# Demonstrate self-healing SQL join recovery on duplicate-key fan-out
.\.venv\Scripts\python.exe run_agentic_pipeline.py --simulate-fault

# Force live Gemini function-calling (requires $env:GEMINI_API_KEY)
.\.venv\Scripts\python.exe run_agentic_pipeline.py --mode gemini
```

### 3. Run the Automated Test Suite (CI Runs on Every Push to `main`)
```powershell
.\.venv\Scripts\pytest.exe -v
```

### 4. Publish Verified Changes to GitHub
Run **`publish.bat`** (runs `pytest -v`, shows `git status`, and pauses for your confirmation before running `git add`, `git commit`, and `git push`).

---

## Repository Layout

```text
├── .github/workflows/test.yml     # GitHub Actions CI (Ubuntu + Python 3.11 + pytest)
├── configs/retailer_rules.json    # Externalized retailer code map & UPC rules
├── sample_aldi_dropin/            # Drop-in synthetic test kit featuring Aldi / ALDI
├── src/
│   ├── llm_client.py              # Dual-mode Gemini REST + offline policy tool-calling client
│   ├── agents/
│   │   ├── handoffs.py            # Typed JSON handoff contracts between agents
│   │   ├── triage_agent.py        # Agent 1: Schema contract, metadata triage, retailer detection
│   │   ├── audit_agent.py         # Agent 2: DuckDB SQL joins & self-healing recovery
│   │   ├── analyst_agent.py       # Agent 3: SQL BI analytics, claim verifier & Markdown brief
│   │   ├── deliverable_agent.py   # Agent 4: PowerPoint (.pptx) & Excel (.xlsx) builder
│   │   └── orchestrator.py        # Coordinates all 4 agents & writes JSON audit log
│   ├── run_workspace.py           # Separate folder per import & results ZIP
│   ├── web_report.py              # Every number and sentence shown on the website
│   ├── web_session.py             # The website's two steps: check files, build review
│   └── tools/
│       ├── data_tools.py          # Schema checks, pandas cleaners, DuckDB SQL audit & queries
│       └── file_checks.py         # Plain-English file checks shared by the UI and command line
├── tests/                         # Pytest suite (pipeline, file checks, UI click-throughs)
├── web/                           # Website page, styling, and the worker that runs Python in the browser
├── build_site.py                  # Builds the website into site/ (published by GitHub Actions)
├── app.py                         # Desktop version (Streamlit UI)
├── run_ui.bat                     # 1-click UI launcher
├── run.bat                        # 1-click coworker launcher (auto-setup + run + open outputs)
├── publish.bat                    # Human-gated test & GitHub push helper
├── run_agentic_pipeline.py        # CLI entry point
├── generate_dummy_data.py         # Synthetic default raw_data/ generator
└── requirements.txt
```

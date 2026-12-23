# Retail QBR Builder UI: design

**Status:** approved in chat, 2026-12-22

**Why:** the pipeline works, but only as a script. The owner wants to import CSVs, see progress, and view and download the results, without a terminal. Importing files also makes bad files more likely, and today several kinds of bad file pass silently or crash with a confusing error.

## What it does
1. **Import** three CSVs, or load the built-in sample or the Aldi sample.
2. **Check** the files and list what was found in plain English.
3. **Run** the four agents, showing each step.
4. **Results:** headline numbers, tables, the audit, and downloads (PowerPoint, Excel, summary, ZIP).

## Rules
- Blockers stop the run. Warnings need a tick from the user first.
- Each import gets its own `runs/<id>/` folder. `raw_data/`, `outputs/` and `configs/` are never written by the UI.
- UPCs stay text. Always offline: no API calls.
- The app listens on this computer only.
- The command line uses the same checks: blockers stop it, warnings are printed.

## Approaches
- **Streamlit (picked):** runs the existing Python directly; already used in Methodology Copilot.
- **Static HTML page:** can't run the pipeline.
- **Google AI Studio app:** would mean rewriting the Python in another language.

## Not included
Logins, hosting, editing data in the browser, charts, Gemini mode.

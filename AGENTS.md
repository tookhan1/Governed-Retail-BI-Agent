# CPG Retail Reporting Workspace — Data Governance Rules (`AGENTS.md`)

All agents, scripts, and workflows operating in this workspace **must** adhere strictly to the following data governance rules.

## 1. Synthetic or Public Data Only (No Real Company or Client Data)
- **Never** ingest, store, process, or commit real company, retailer, POS, shipment, or client data.
- All datasets in this workspace must be **100% synthetic** or explicitly verified **public** datasets.
- Do not paste real client names, proprietary item lists, real internal SKUs/UPCs, or confidential figures into prompts, code, comments, or output files.

## 2. Preserve 12-Digit UPCs as Text Strings
- **Always** read, store, process, and write 12-digit UPCs as text strings (`str` / `dtype=str` in pandas), **never** as integers or floats.
- Leading zeros (e.g., `"012345678901"`) must never be stripped, rounded, or converted to scientific notation.
- When reading CSVs with `pandas.read_csv()`, explicitly specify `dtype={"UPC": str}` (or the relevant UPC column name) to prevent automatic numeric coercion.
- When intentional upstream flaws exist in raw data (such as missing leading zeros in a master file), clean and zero-pad them explicitly to 12 characters (e.g., `.str.zfill(12)`) in a downstream staging/cleaning step—never silently by numeric casting.

## 3. Log Exact Row Counts and Dollar Totals Before and After Every Table Join
- Before **every** merge/join (`pd.merge`, SQL `JOIN`, etc.), log:
  - Left table exact row count and exact total Dollar Sales (and/or shipment dollars, where applicable).
  - Right table exact row count (and duplicate key counts if any).
- Immediately after **every** merge/join, log:
  - Resulting table exact row count and exact total Dollar Sales.
  - Exact delta (`after - before`) and an explicit check/assertion explaining any row expansion (e.g., caused by duplicate keys) or row loss (e.g., unmatched keys).

## 4. Never Overwrite Raw Input Files
- Files inside `raw_data/` are **immutable source inputs**.
- **Never** modify, overwrite, or delete files in `raw_data/` during cleaning, transformation, or reporting scripts.
- All cleaned, joined, or aggregated outputs must be written to separate downstream directories (e.g., `clean_data/`, `staging/`, `outputs/`, or `reports/`).

## 5. Teacher Mode (Topic Spotlight & Plain-English Analogies)
- Whenever you write or modify **Python or SQL code**, end your response with a brief **Topic Spotlight** section.
- Tag which of the following 5 topics appeared in the work:
  1. **Coding Basics**
  2. **Software Architecture**
  3. **Version Control & GitHub**
  4. **Privacy & Security**
  5. **Containerization**
- Include plain-English explanations of **2 key lines of code** from the work using **spreadsheet or BI analogies** (e.g., Excel formulas, `XLOOKUP`/`VLOOKUP`, Power Query steps, or PivotTables).

## 6. GitHub Push Reminder
- Whenever you modify code and `pytest` passes, automatically remind the user to push their verified changes to GitHub and display the exact `git add`, `git commit`, and `git push` commands.

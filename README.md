# Retail QBR Builder

[![Test and publish](https://github.com/tookhan1/Retail-QBR-Builder/actions/workflows/test.yml/badge.svg)](https://github.com/tookhan1/Retail-QBR-Builder/actions/workflows/test.yml)

Turn three retail CSVs into a checked quarterly business review (QBR). Read it in your browser, or export it to PowerPoint and Excel.

### [Open the live site](https://tookhan1.github.io/Retail-QBR-Builder/)

There is nothing to install. It opens on a finished review of sample data, and you can swap in your own files.

[![The review page: a headline about sales growth above a shelf chart of which products gained and lost sales](docs/images/retail-qbr-builder.png)](https://tookhan1.github.io/Retail-QBR-Builder/)

> All data in this repository is synthetic. Retailer names are only labels, and none of the figures describe real companies.

## The problem it solves

A business review starts with sales, product and shipment files that rarely line up. One repeated row or one shortened UPC can change the story without anyone noticing.

In the sample data, repeating just 20 of the 500 sales rows flips the headline from "Sales grew 6.6%" to "Sales fell 1.0%". This project catches that before the review is written, and shows that the totals survived every join.

## What the review shows

- **What moved:** products stack above a store shelf when sales grew and hang below it when they fell
- **What to look at first:** the biggest gain, the biggest drop, and where store stock is running down
- **Sold against shipped:** by retailer and category
- **Promoted against not promoted:** units, prices and the difference
- **Sales by week** and a searchable, sortable table of **every product**
- **Why you can trust it:** row counts and dollars before and after each join

You can filter the whole page by retailer, and download a 6-slide deck, a 5-tab workbook, or everything as a ZIP. Both match the website. The deck has real PowerPoint charts you can edit, and the workbook's totals are live formulas over the data.

## Use your own files

Click **Use your own files** and drop in three CSVs. File names don't matter, because each file is recognised by its columns.

| File | Columns it needs |
| --- | --- |
| Sales | `Week_Ending`, `Retailer`, `Region`, `SKU_ID`, `UPC`, `Dollar_Sales`, `Unit_Sales`, `TDPs`, `Promo_Flag` |
| Products | `SKU_ID`, `UPC`, `Product_Description`, `Category`, `Brand`, `Base_Price` |
| Shipments | `Week_Ending`, `Retailer_Abbrev`, `SKU_ID`, `UPC`, `Shipped_Cases`, `Shipped_Units`, `Shipment_Dollars` |

Every file is checked first:

| Stops the run and says why | Asks you to confirm |
| --- | --- |
| Missing columns | Repeated sales rows, with the dollar effect |
| `$` signs or text in number columns | Blank sales or shipment amounts |
| Dates Excel has rewritten, such as `11/7/2026` | Retailer codes it doesn't recognise |
| UPCs that lost their leading zeros in the sales file | Retailers with sales but no shipments |
| Products missing from the product file | Sales and shipments covering different weeks |

Your files are read by your own browser and never uploaded. The first import downloads about 30 MB, because the page runs this repository's own Python through [Pyodide](https://pyodide.org). There is no server and no API key.

## How it works

Every review goes through the same four steps, in this order:

| Step | What it does |
| --- | --- |
| **1. Triage** | Checks the files, restores leading zeros in 12-digit UPCs, removes repeated products, and matches retailer codes such as `WMT` to names |
| **2. Audit** | Joins the tables in DuckDB and compares row counts and dollars before and after. If a repeated key slips through, it cleans the product file and tries again |
| **3. Analyst** | Compares the first half of the weeks with the second, then looks up every number in the written summary in the data |
| **4. Deliverables** | Builds the PowerPoint deck and the Excel workbook, with UPCs stored as text |

The steps follow fixed rules, so the same files always give the same review. The command line has an optional Gemini mode that plans the cleaning and drafts the summary. It is off by default, and a draft with a number that isn't in the data is thrown out.

## Run it on your computer

You need Python 3.11 or later.

```powershell
git clone https://github.com/tookhan1/Retail-QBR-Builder.git
cd Retail-QBR-Builder
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

**Preview the website** at `http://localhost:8000`:

```powershell
.\.venv\Scripts\python.exe build_site.py
.\.venv\Scripts\python.exe -m http.server --directory site
```

**Run the pipeline** on the files in `raw_data/` and write the results to `outputs/`:

```powershell
.\.venv\Scripts\python.exe run_agentic_pipeline.py
```

| Option | What it does |
| --- | --- |
| `--simulate-fault` | Skips a cleaning step on purpose, to show the audit catching and fixing it |
| `--mode gemini` | Uses Gemini. Needs `GEMINI_API_KEY`, and sends column details and summary figures but no raw rows |

**Prefer not to use a terminal?** On Windows, double-click `run.bat` to run the pipeline, or `run_ui.bat` for a simpler desktop version of the app. Both set themselves up the first time.

## Tests and publishing

```powershell
.\.venv\Scripts\python.exe -m pytest
```

The tests cover the file checks, the joins, the calculations, both apps and the exported files. Every push to `main` runs them, and the website is only updated if they pass.

## Project layout

```text
src/agents/              The four steps, and the code that runs them in order
src/tools/               File checks, cleaning, DuckDB joins and queries
src/web_report.py        Every number and sentence on the website and in the deck
src/deck_builder.py      The PowerPoint deck
src/workbook_builder.py  The Excel workbook
web/                     The page, its styling, and the worker that runs Python in the browser
build_site.py            Builds the website into site/
app.py                   Desktop version (Streamlit)
run_agentic_pipeline.py  Command line version
raw_data/                Sample data, never changed by the code
sample_aldi_dropin/      A second sample with a new retailer
configs/                 Retailer codes and UPC rules
tests/                   Test suite
```

**Built with** Python, pandas, DuckDB, python-pptx, XlsxWriter, Pyodide, Streamlit, pytest and GitHub Actions.

## Related projects

- [CPG Market Pulse](https://github.com/tookhan1/CPG-Market-Pulse): a daily dashboard of retail industry news
- [Promo Lift & Margin Simulator](https://github.com/tookhan1/Promo-Lift-Simulator): what a promotion does to units, margin and profit

## License

[MIT](LICENSE). You are welcome to use it, change it and share it.

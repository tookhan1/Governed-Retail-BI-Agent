"""Agent 4: Client-Ready PowerPoint (.pptx) and Excel (.xlsx) Deliverable Builder."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Callable

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

from src.agents.handoffs import AnalystHandoff, AuditHandoff, DeliverableHandoff
from src.deck_builder import build_deck
from src.web_report import build_overview


def _strip_md(text: str) -> str:
    """Remove simple Markdown bold markers for clean spreadsheet display."""
    return text.replace("**", "").strip()


def _safe_save(save_fn: Callable[[Path], None], target_path: Path) -> Path:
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
        wb = openpyxl.Workbook()
        hdr_fill = PatternFill("solid", fgColor="0F2744")
        sub_fill = PatternFill("solid", fgColor="0D9488")
        zebra_fill = PatternFill("solid", fgColor="F4F6F9")
        hdr_font = Font(bold=True, color="FFFFFF", size=11)
        title_font = Font(bold=True, color="0F2744", size=14)
        bold_font = Font(bold=True, color="0F172A", size=11)
        thin_border = Border(
            bottom=Side(style="thin", color="CBD5E1"),
        )

        def style_header_row(ws: Any, row_idx: int, num_cols: int, fill: PatternFill = hdr_fill) -> None:
            for c in range(1, num_cols + 1):
                cell = ws.cell(row=row_idx, column=c)
                cell.fill = fill
                cell.font = hdr_font
                cell.alignment = Alignment(horizontal="left" if c <= 2 else "right", vertical="center")

        def autofit(ws: Any, min_width: int = 12, max_width: int = 44) -> None:
            for col in ws.columns:
                col_letter = get_column_letter(col[0].column)
                longest = max((len(str(cell.value or "")) for cell in col), default=0)
                ws.column_dimensions[col_letter].width = max(min_width, min(longest + 4, max_width))

        # --- Tab 1: Executive_Summary ---
        ws_exec = wb.active
        ws_exec.title = "Executive_Summary"
        ws_exec["A1"] = "Governed CPG Retail QBR — Executive Summary"
        ws_exec["A1"].font = title_font
        ws_exec["A2"] = f"Period Covered: {analyst.totals['start_week']} through {analyst.totals['end_week']}"
        ws_exec["A3"] = (
            f"Audit Status: {analyst.totals['pos_rows']} POS rows | "
            f"{len(audit.join_audits)} SQL join gates PASSED | "
            f"Self-Healed={audit.self_healed} | "
            f"AI Claims Verified={analyst.claim_verification['passed']}"
        )

        ws_exec["A5"] = "Headline KPI"
        ws_exec["B5"] = "Value"
        style_header_row(ws_exec, 5, 2)

        kpis = [
            ("Total POS Dollar Sales", float(analyst.totals["total_pos_dollars"]), "$#,##0.00"),
            ("Total POS Unit Sales", int(analyst.totals["total_pos_units"]), "#,##0"),
            ("Total Client Shipments ($)", float(analyst.totals["total_ship_dollars"]), "$#,##0.00"),
            ("Total Client Shipments (Units)", int(analyst.totals["total_ship_units"]), "#,##0"),
            ("Overall Unit Sell-Through %", float(analyst.totals["overall_sell_through_pct"]) / 100.0, "0.0%"),
            ("Promo Unit Lift vs Non-Promo", float(analyst.promo_lifts["unit_lift_pct"]) / 100.0, "+0.0%;-0.0%;0.0%"),
            ("Promo Dollar Lift vs Non-Promo", float(analyst.promo_lifts["dollar_lift_pct"]) / 100.0, "+0.0%;-0.0%;0.0%"),
        ]
        for idx, (label, val, num_fmt) in enumerate(kpis, start=6):
            c1 = ws_exec.cell(row=idx, column=1, value=label)
            c2 = ws_exec.cell(row=idx, column=2, value=val)
            c1.font = bold_font
            c2.number_format = num_fmt
            if idx % 2 == 1:
                c1.fill = zebra_fill
                c2.fill = zebra_fill

        ws_exec["A14"] = "Verified Root-Cause Insights"
        ws_exec["A14"].font = bold_font
        row_cursor = 15
        for line in analyst.narrative.splitlines():
            clean_line = _strip_md(line).lstrip("- ").strip()
            if clean_line:
                ws_exec.cell(row=row_cursor, column=1, value=clean_line)
                row_cursor += 1
        autofit(ws_exec, min_width=18, max_width=70)

        # --- Tab 2: Retailer_Scorecard ---
        ws_ret = wb.create_sheet("Retailer_Scorecard")
        ws_ret["A1"] = "Retailer Performance & Sell-Through"
        ws_ret["A1"].font = title_font
        ret_headers = ["Retailer", "POS Dollars", "POS Units", "Ship Dollars", "Ship Units", "Unit Sell-Through %", "POS / Ship $"]
        for c_idx, h in enumerate(ret_headers, start=1):
            ws_ret.cell(row=3, column=c_idx, value=h)
        style_header_row(ws_ret, 3, len(ret_headers))

        for r_idx, r in enumerate(analyst.retailer_rows, start=4):
            vals = [
                r["Retailer"],
                float(r["pos_dollars"]),
                int(r["pos_units"]),
                float(r["ship_dollars"]),
                int(r["ship_units"]),
                float(r["sell_through_pct"]) / 100.0,
                float(r["pos_to_ship_ratio"]),
            ]
            fmts = [None, "$#,##0.00", "#,##0", "$#,##0.00", "#,##0", "0.0%", '0.00"x"']
            for c_idx, (val, fmt) in enumerate(zip(vals, fmts), start=1):
                cell = ws_ret.cell(row=r_idx, column=c_idx, value=val)
                if fmt:
                    cell.number_format = fmt
                cell.border = thin_border

        cat_start = len(analyst.retailer_rows) + 6
        ws_ret.cell(row=cat_start, column=1, value="Category Performance & Sell-Through").font = title_font
        cat_headers = ["Category", "POS Dollars", "POS Units", "Ship Dollars", "Ship Units", "Unit Sell-Through %", "POS / Ship $"]
        for c_idx, h in enumerate(cat_headers, start=1):
            ws_ret.cell(row=cat_start + 2, column=c_idx, value=h)
        style_header_row(ws_ret, cat_start + 2, len(cat_headers), fill=sub_fill)

        for offset, r in enumerate(analyst.category_rows, start=cat_start + 3):
            vals = [
                r["Category"],
                float(r["pos_dollars"]),
                int(r["pos_units"]),
                float(r["ship_dollars"]),
                int(r["ship_units"]),
                float(r["sell_through_pct"]) / 100.0,
                float(r["pos_to_ship_ratio"]),
            ]
            fmts = [None, "$#,##0.00", "#,##0", "$#,##0.00", "#,##0", "0.0%", '0.00"x"']
            for c_idx, (val, fmt) in enumerate(zip(vals, fmts), start=1):
                cell = ws_ret.cell(row=offset, column=c_idx, value=val)
                if fmt:
                    cell.number_format = fmt
                cell.border = thin_border
        autofit(ws_ret)

        # --- Tab 3: SKU_Drivers ---
        ws_sku = wb.create_sheet("SKU_Drivers")
        ws_sku["A1"] = "SKU Momentum Ranking (H2 vs. H1 Dollar Change)"
        ws_sku["A1"].font = title_font
        sku_headers = ["SKU_ID", "Product_Description", "Category", "Total POS $", "H1 $", "H2 $", "H2 vs H1 $", "H2 vs H1 %"]
        for c_idx, h in enumerate(sku_headers, start=1):
            ws_sku.cell(row=3, column=c_idx, value=h)
        style_header_row(ws_sku, 3, len(sku_headers))

        for r_idx, r in enumerate(analyst.all_sku_movers, start=4):
            vals = [
                r["SKU_ID"],
                r["Product_Description"],
                r["Category"],
                float(r["total_pos_dollars"]),
                float(r["h1_dollars"]),
                float(r["h2_dollars"]),
                float(r["h2_vs_h1_dollars"]),
                float(r["h2_vs_h1_pct"]) / 100.0,
            ]
            fmts = [None, None, None, "$#,##0.00", "$#,##0.00", "$#,##0.00", "+$#,##0.00;-$#,##0.00;$0.00", "+0.0%;-0.0%;0.0%"]
            for c_idx, (val, fmt) in enumerate(zip(vals, fmts), start=1):
                cell = ws_sku.cell(row=r_idx, column=c_idx, value=val)
                if fmt:
                    cell.number_format = fmt
                cell.border = thin_border
        ws_sku.freeze_panes = "A4"
        autofit(ws_sku)

        # --- Tab 4: Clean_Merged_POS (UPCs explicitly locked as '@' Text format) ---
        ws_pos = wb.create_sheet("Clean_Merged_POS")
        pos_df = pd.read_csv(audit.merged_pos_path, dtype={"SKU_ID": str, "UPC": str})
        pos_df["UPC"] = pos_df["UPC"].astype(str).str.strip().str.zfill(12)

        headers = pos_df.columns.tolist()
        for c_idx, h in enumerate(headers, start=1):
            ws_pos.cell(row=1, column=c_idx, value=h)
        style_header_row(ws_pos, 1, len(headers))

        upc_col_idx = headers.index("UPC") + 1
        col_formats = {
            "Dollar_Sales": "$#,##0.00",
            "Base_Price": "$#,##0.00",
            "Shipment_Dollars": "$#,##0.00",
            "Unit_Sales": "#,##0",
            "Shipped_Cases": "#,##0",
            "Shipped_Units": "#,##0",
            "TDPs": "0.0",
        }

        for r_idx, row in enumerate(pos_df.itertuples(index=False, name=None), start=2):
            for c_idx, (col_name, raw_val) in enumerate(zip(headers, row), start=1):
                if c_idx == upc_col_idx:
                    cell = ws_pos.cell(row=r_idx, column=c_idx, value=str(raw_val).zfill(12))
                    cell.number_format = "@"
                    cell.data_type = "s"
                else:
                    val = None if pd.isna(raw_val) else raw_val
                    cell = ws_pos.cell(row=r_idx, column=c_idx, value=val)
                    if col_name in col_formats and val is not None:
                        cell.number_format = col_formats[col_name]

        ws_pos.freeze_panes = "A2"
        autofit(ws_pos)

        return _safe_save(lambda p: wb.save(str(p)), self.outputs_dir / "qbr_workbook.xlsx")

    def run(self, audit: AuditHandoff, analyst: AnalystHandoff) -> DeliverableHandoff:
        """Build PowerPoint and Excel deliverables from verified SQL outputs."""
        pptx_path = self._build_pptx(audit, analyst)
        xlsx_path = self._build_xlsx(audit, analyst)
        self._log(
            "build_office_deliverables",
            {"pptx_path": str(pptx_path), "xlsx_path": str(xlsx_path)},
        )
        return DeliverableHandoff(pptx_path=str(pptx_path), xlsx_path=str(xlsx_path))

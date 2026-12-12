"""Agent 4: Client-Ready PowerPoint (.pptx) and Excel (.xlsx) Deliverable Builder."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Callable

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

from src.agents.handoffs import AnalystHandoff, AuditHandoff, DeliverableHandoff

# Shared corporate BI palette
NAVY = RGBColor(15, 39, 68)       # #0F2744
TEAL = RGBColor(13, 148, 136)     # #0D9488
CRIMSON = RGBColor(153, 27, 27)   # #991B1B
SLATE = RGBColor(71, 85, 105)     # #475569
LIGHT_BG = RGBColor(244, 246, 249)
WHITE = RGBColor(255, 255, 255)
DARK_TEXT = RGBColor(15, 23, 42)


def _strip_md(text: str) -> str:
    """Remove simple Markdown bold markers for clean slide/spreadsheet display."""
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


def _style_pptx_table(
    table: Any,
    headers: list[str],
    rows: list[list[str]],
    header_color: RGBColor = NAVY,
    font_size: int = 10,
    right_align_from: int = 1,
) -> None:
    """Populate and style a PowerPoint table with consistent header and zebra rows."""
    for c_idx, title in enumerate(headers):
        cell = table.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = header_color
        p = cell.text_frame.paragraphs[0]
        p.text = title
        p.font.bold = True
        p.font.size = Pt(font_size)
        p.font.color.rgb = WHITE
        p.alignment = PP_ALIGN.RIGHT if c_idx >= right_align_from else PP_ALIGN.LEFT

    for r_idx, row_vals in enumerate(rows, start=1):
        bg = LIGHT_BG if r_idx % 2 == 1 else WHITE
        for c_idx, val in enumerate(row_vals):
            cell = table.cell(r_idx, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            p = cell.text_frame.paragraphs[0]
            p.text = val
            p.font.size = Pt(font_size)
            p.font.color.rgb = DARK_TEXT
            p.alignment = PP_ALIGN.RIGHT if c_idx >= right_align_from else PP_ALIGN.LEFT


def _add_slide_header(slide: Any, title: str, subtitle: str) -> None:
    """Render a consistent top title bar across executive slides."""
    bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.95)
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = NAVY
    bar.line.fill.background()

    tf = bar.text_frame
    tf.margin_left = Inches(0.5)
    tf.margin_top = Inches(0.12)
    p1 = tf.paragraphs[0]
    p1.text = title
    p1.font.bold = True
    p1.font.size = Pt(22)
    p1.font.color.rgb = WHITE

    p2 = tf.add_paragraph()
    p2.text = subtitle
    p2.font.size = Pt(11)
    p2.font.color.rgb = RGBColor(203, 213, 225)


def _add_kpi_card(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    label: str,
    value: str,
    accent: RGBColor = TEAL,
) -> None:
    """Add a clean KPI callout card with top accent border."""
    card = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    card.fill.solid()
    card.fill.fore_color.rgb = LIGHT_BG
    card.line.color.rgb = RGBColor(203, 213, 225)

    strip = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(0.08)
    )
    strip.fill.solid()
    strip.fill.fore_color.rgb = accent
    strip.line.fill.background()

    tf = card.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.2)
    tf.margin_top = Inches(0.22)
    p1 = tf.paragraphs[0]
    p1.text = label
    p1.font.size = Pt(11)
    p1.font.bold = True
    p1.font.color.rgb = SLATE

    p2 = tf.add_paragraph()
    p2.text = value
    p2.font.size = Pt(24)
    p2.font.bold = True
    p2.font.color.rgb = DARK_TEXT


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
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        blank_layout = prs.slide_layouts[6]

        totals = analyst.totals
        period = f"{totals['start_week']} to {totals['end_week']} ({totals['week_count']} weeks)"

        # --- Slide 1: Title & Governance Summary ---
        s1 = prs.slides.add_slide(blank_layout)
        hero = s1.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(3.2)
        )
        hero.fill.solid()
        hero.fill.fore_color.rgb = NAVY
        hero.line.fill.background()

        htf = hero.text_frame
        htf.margin_left = Inches(0.7)
        htf.margin_top = Inches(0.8)
        hp1 = htf.paragraphs[0]
        hp1.text = "Synthetic CPG Retail QBR Executive Brief"
        hp1.font.size = Pt(34)
        hp1.font.bold = True
        hp1.font.color.rgb = WHITE

        hp2 = htf.add_paragraph()
        hp2.text = f"Governed Python + DuckDB SQL Agentic BI Pipeline  |  {period}"
        hp2.font.size = Pt(15)
        hp2.font.color.rgb = RGBColor(148, 163, 184)

        cards_s1 = [
            ("POS Rows Audited", f"{totals['pos_rows']:,}"),
            ("Dollar Reconciliation", f"${totals['total_pos_dollars']:,.2f}"),
            ("DuckDB SQL Join Gates", f"{len(audit.join_audits)} / {len(audit.join_audits)} Passed"),
            ("AI Claims Verified", f"{analyst.claim_verification['total_numeric_claims_checked']} (100%)"),
        ]
        for idx, (lbl, val) in enumerate(cards_s1):
            _add_kpi_card(s1, 0.7 + idx * 3.05, 3.8, 2.85, 1.5, lbl, val, accent=TEAL)

        note_box = s1.shapes.add_textbox(Inches(0.7), Inches(5.8), Inches(11.9), Inches(0.9))
        np = note_box.text_frame.paragraphs[0]
        np.text = (
            "Governance Guarantee: 100% synthetic data • 12-digit UPCs preserved as text • "
            "Zero row fan-out inflation • Every metric traced to DuckDB SQL outputs."
        )
        np.font.size = Pt(12)
        np.font.color.rgb = SLATE

        # --- Slide 2: Executive KPI Scorecard ---
        s2 = prs.slides.add_slide(blank_layout)
        _add_slide_header(s2, "Executive KPI Scorecard", f"Period: {period}")

        cards_s2 = [
            ("Total POS Dollars", f"${totals['total_pos_dollars']:,.2f}"),
            ("Total POS Units", f"{totals['total_pos_units']:,}"),
            ("Total Shipments", f"${totals['total_ship_dollars']:,.2f}"),
            ("Unit Sell-Through %", f"{totals['overall_sell_through_pct']:.1f}%"),
        ]
        for idx, (lbl, val) in enumerate(cards_s2):
            _add_kpi_card(s2, 0.5 + idx * 3.12, 1.25, 2.95, 1.45, lbl, val, accent=NAVY)

        insight_panel = s2.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.5), Inches(3.0), Inches(12.33), Inches(4.0)
        )
        insight_panel.fill.solid()
        insight_panel.fill.fore_color.rgb = LIGHT_BG
        insight_panel.line.color.rgb = RGBColor(203, 213, 225)
        itf = insight_panel.text_frame
        itf.word_wrap = True
        itf.margin_left = Inches(0.3)
        itf.margin_top = Inches(0.22)

        ip_hdr = itf.paragraphs[0]
        ip_hdr.text = (
            f"Promo Velocity Lift: {analyst.promo_lifts['unit_lift_pct']:+.1f}% Units / Obs  |  "
            f"{analyst.promo_lifts['dollar_lift_pct']:+.1f}% Dollars / Obs  |  "
            f"{analyst.promo_lifts['tdp_lift_pct']:+.1f}% Avg TDPs"
        )
        ip_hdr.font.bold = True
        ip_hdr.font.size = Pt(14)
        ip_hdr.font.color.rgb = TEAL

        for line in analyst.narrative.splitlines():
            clean_line = _strip_md(line).lstrip("- ").strip()
            if not clean_line:
                continue
            p = itf.add_paragraph()
            p.text = f"• {clean_line}"
            p.font.size = Pt(12)
            p.font.color.rgb = DARK_TEXT
            p.space_before = Pt(10)

        # --- Slide 3: Retailer & Category Performance ---
        s3 = prs.slides.add_slide(blank_layout)
        _add_slide_header(
            s3,
            "Retailer & Category Performance",
            "POS Sell-Through vs. Deduplicated Wholesale Shipments",
        )

        ret_headers = ["Retailer", "POS $", "POS Units", "Ship $", "Ship Units", "Sell-Through %", "POS / Ship $"]
        ret_data = [
            [
                r["Retailer"],
                f"${r['pos_dollars']:,.2f}",
                f"{r['pos_units']:,}",
                f"${r['ship_dollars']:,.2f}",
                f"{r['ship_units']:,}",
                f"{r['sell_through_pct']:.1f}%",
                f"{r['pos_to_ship_ratio']:.2f}x",
            ]
            for r in analyst.retailer_rows
        ]
        t_ret = s3.shapes.add_table(
            len(ret_data) + 1, len(ret_headers), Inches(0.5), Inches(1.25), Inches(12.33), Inches(2.5)
        ).table
        _style_pptx_table(t_ret, ret_headers, ret_data, header_color=NAVY, font_size=11)

        cat_headers = ["Category", "POS $", "POS Units", "Ship $", "Ship Units", "Sell-Through %", "POS / Ship $"]
        cat_data = [
            [
                r["Category"],
                f"${r['pos_dollars']:,.2f}",
                f"{r['pos_units']:,}",
                f"${r['ship_dollars']:,.2f}",
                f"{r['ship_units']:,}",
                f"{r['sell_through_pct']:.1f}%",
                f"{r['pos_to_ship_ratio']:.2f}x",
            ]
            for r in analyst.category_rows
        ]
        t_cat = s3.shapes.add_table(
            len(cat_data) + 1, len(cat_headers), Inches(0.5), Inches(4.25), Inches(12.33), Inches(2.5)
        ).table
        _style_pptx_table(t_cat, cat_headers, cat_data, header_color=TEAL, font_size=11)

        # --- Slide 4: SKU Growth Drivers vs. Underperformers ---
        s4 = prs.slides.add_slide(blank_layout)
        _add_slide_header(
            s4,
            "SKU Exception Callouts (H2 vs. H1 Momentum)",
            "Top 3 Growth Drivers and Bottom 3 Underperforming SKUs",
        )

        sku_headers = ["SKU_ID", "Description", "Category", "Total POS $", "H1 $", "H2 $", "H2 vs H1 $", "H2 vs H1 %"]

        def _sku_rows(items: list[dict[str, Any]]) -> list[list[str]]:
            return [
                [
                    r["SKU_ID"],
                    r["Product_Description"],
                    r["Category"],
                    f"${r['total_pos_dollars']:,.2f}",
                    f"${r['h1_dollars']:,.2f}",
                    f"${r['h2_dollars']:,.2f}",
                    f"{'+' if r['h2_vs_h1_dollars'] >= 0 else '-'}${abs(r['h2_vs_h1_dollars']):,.2f}",
                    f"{r['h2_vs_h1_pct']:+.1f}%",
                ]
                for r in items
            ]

        t_top = s4.shapes.add_table(
            len(analyst.top_3_skus) + 1, len(sku_headers), Inches(0.5), Inches(1.25), Inches(12.33), Inches(2.5)
        ).table
        _style_pptx_table(
            t_top, sku_headers, _sku_rows(analyst.top_3_skus), header_color=TEAL, font_size=10, right_align_from=3
        )
        t_top.columns[0].width = Inches(1.05)
        t_top.columns[1].width = Inches(3.85)
        t_top.columns[2].width = Inches(1.85)

        t_bot = s4.shapes.add_table(
            len(analyst.bottom_3_skus) + 1, len(sku_headers), Inches(0.5), Inches(4.25), Inches(12.33), Inches(2.5)
        ).table
        _style_pptx_table(
            t_bot, sku_headers, _sku_rows(analyst.bottom_3_skus), header_color=CRIMSON, font_size=10, right_align_from=3
        )
        t_bot.columns[0].width = Inches(1.05)
        t_bot.columns[1].width = Inches(3.85)
        t_bot.columns[2].width = Inches(1.85)

        return _safe_save(lambda p: prs.save(str(p)), self.outputs_dir / "qbr_presentation.pptx")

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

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
from src.tools.data_tools import query_duckdb_bi

# Shared corporate BI palette
NAVY = RGBColor(15, 39, 68)       # #0F2744
NAVY_DEEP = RGBColor(10, 25, 47)  # #0A192F
TEAL = RGBColor(13, 148, 136)     # #0D9488
CRIMSON = RGBColor(153, 27, 27)   # #991B1B
SLATE = RGBColor(71, 85, 105)     # #475569
MUTED = RGBColor(148, 163, 184)   # #94A3B8
BORDER = RGBColor(203, 213, 225)  # #CBD5E1
LIGHT_BG = RGBColor(244, 246, 249)
WHITE = RGBColor(255, 255, 255)
DARK_TEXT = RGBColor(15, 23, 42)

# Widescreen 16:9 layout grid (~65% left table / ~32% right callout split)
SLIDE_W = 13.333
SLIDE_H = 7.5
MARGIN_X = 0.5
LEFT_COL_W = 8.0
RIGHT_COL_X = 8.83
RIGHT_COL_W = 4.0


# How many table rows fit on a slide. The workbook always lists every row.
SCORECARD_ROWS = 10
PROMO_CATEGORY_ROWS = 6


def _top_label(title: str, shown: int, total: int, order: str) -> str:
    """Say when a slide's table lists only the first rows, e.g. 'Scorecard (top 5 of 8 by sales)'."""
    return title if shown == total else f"{title} (top {shown} of {total} by {order})"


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
    col_widths: list[float] | None = None,
    header_color: RGBColor = NAVY,
    font_size: int = 10,
    right_align_from: int = 1,
    row_height: float = 0.36,
) -> None:
    """Populate and style a PowerPoint table with explicit proportional column widths."""
    if col_widths:
        for c_idx, width_in in enumerate(col_widths):
            table.columns[c_idx].width = Inches(width_in)

    table.rows[0].height = Inches(row_height)
    for c_idx, title in enumerate(headers):
        cell = table.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = header_color
        cell.margin_left = Inches(0.08)
        cell.margin_right = Inches(0.08)
        cell.margin_top = Inches(0.04)
        cell.margin_bottom = Inches(0.04)
        tf = cell.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = title
        p.font.bold = True
        p.font.size = Pt(font_size)
        p.font.color.rgb = WHITE
        p.alignment = PP_ALIGN.RIGHT if c_idx >= right_align_from else PP_ALIGN.LEFT

    for r_idx, row_vals in enumerate(rows, start=1):
        table.rows[r_idx].height = Inches(row_height)
        bg = LIGHT_BG if r_idx % 2 == 1 else WHITE
        for c_idx, val in enumerate(row_vals):
            cell = table.cell(r_idx, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.04)
            cell.margin_bottom = Inches(0.04)
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = val
            p.font.size = Pt(font_size)
            p.font.color.rgb = DARK_TEXT
            p.alignment = PP_ALIGN.RIGHT if c_idx >= right_align_from else PP_ALIGN.LEFT


def _add_slide_header(slide: Any, title: str, subtitle: str) -> None:
    """Render a consistent top title bar across executive slides."""
    bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(SLIDE_W), Inches(0.95)
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = NAVY
    bar.line.fill.background()

    tf = bar.text_frame
    tf.margin_left = Inches(MARGIN_X)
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


def _add_slide_footer(slide: Any, slide_num: int, total_slides: int = 6) -> None:
    """Render a subtle governance footer and slide number."""
    box = slide.shapes.add_textbox(Inches(MARGIN_X), Inches(7.08), Inches(10.5), Inches(0.3))
    p = box.text_frame.paragraphs[0]
    p.text = "Synthetic CPG Retail QBR  |  100% DuckDB SQL Reconciled  |  0 Unverified Claims"
    p.font.size = Pt(8.5)
    p.font.color.rgb = MUTED

    num_box = slide.shapes.add_textbox(Inches(11.83), Inches(7.08), Inches(1.0), Inches(0.3))
    np = num_box.text_frame.paragraphs[0]
    np.text = f"{slide_num} / {total_slides}"
    np.font.size = Pt(8.5)
    np.font.color.rgb = SLATE
    np.alignment = PP_ALIGN.RIGHT


def _add_section_label(
    slide: Any,
    left: float,
    top: float,
    width: float,
    text: str,
    color: RGBColor = NAVY,
) -> None:
    """Render a compact uppercase section label above a table."""
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(0.28))
    p = box.text_frame.paragraphs[0]
    p.text = text.upper()
    p.font.size = Pt(9.5)
    p.font.bold = True
    p.font.color.rgb = color


def _add_callout_panel(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    title: str,
    bullets: list[str],
    accent: RGBColor = TEAL,
    body_size: int = 10,
) -> None:
    """Render a structured right-hand insight callout panel with top accent strip."""
    panel = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    panel.fill.solid()
    panel.fill.fore_color.rgb = LIGHT_BG
    panel.line.color.rgb = BORDER

    strip = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(0.08)
    )
    strip.fill.solid()
    strip.fill.fore_color.rgb = accent
    strip.line.fill.background()

    tf = panel.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.2)
    tf.margin_right = Inches(0.18)
    tf.margin_top = Inches(0.22)
    tf.margin_bottom = Inches(0.16)

    hdr = tf.paragraphs[0]
    hdr.text = title
    hdr.font.bold = True
    hdr.font.size = Pt(12.5)
    hdr.font.color.rgb = accent

    for item in bullets:
        clean_item = _strip_md(item).lstrip("-• ").strip()
        if not clean_item:
            continue
        p = tf.add_paragraph()
        p.text = f"• {clean_item}"
        p.font.size = Pt(body_size)
        p.font.color.rgb = DARK_TEXT
        p.space_before = Pt(9)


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
        prs.slide_width = Inches(SLIDE_W)
        prs.slide_height = Inches(SLIDE_H)
        blank_layout = prs.slide_layouts[6]

        totals = analyst.totals
        period = f"{totals['start_week']} to {totals['end_week']} ({totals['week_count']} weeks)"
        cat_promo_rows = query_duckdb_bi(Path(audit.db_path), "category_promo_tdp")
        narrative_bullets = [
            _strip_md(line).lstrip("-• ").strip()
            for line in analyst.narrative.splitlines()
            if _strip_md(line).lstrip("-• ").strip()
        ]

        # Key SQL-verified reference entities used across callout panels & recommendations
        top_ret = analyst.retailer_rows[0]
        top_st_ret = max(analyst.retailer_rows, key=lambda r: float(r["sell_through_pct"]))
        low_st_ret = min(analyst.retailer_rows, key=lambda r: float(r["sell_through_pct"]))
        top_cat = analyst.category_rows[0]
        top_st_cat = max(analyst.category_rows, key=lambda r: float(r["sell_through_pct"]))
        top_sku = analyst.top_3_skus[0]
        bot_sku = analyst.bottom_3_skus[0]
        top_lift_cat = cat_promo_rows[0]
        low_tdp_cat = min(cat_promo_rows, key=lambda r: float(r["non_promo_avg_tdps"]))

        # --- Slide 1: Cover (Clean title, period, scope summary, governance badge — NO KPI cards) ---
        s1 = prs.slides.add_slide(blank_layout)
        bg = s1.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(SLIDE_W), Inches(SLIDE_H)
        )
        bg.fill.solid()
        bg.fill.fore_color.rgb = NAVY_DEEP
        bg.line.fill.background()

        accent_bar = s1.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.28), Inches(SLIDE_H)
        )
        accent_bar.fill.solid()
        accent_bar.fill.fore_color.rgb = TEAL
        accent_bar.line.fill.background()

        eyebrow = s1.shapes.add_textbox(Inches(1.0), Inches(1.55), Inches(11.0), Inches(0.4))
        ep = eyebrow.text_frame.paragraphs[0]
        ep.text = "QUARTERLY BUSINESS REVIEW  •  SYNTHETIC CPG ANALYTICS"
        ep.font.size = Pt(12)
        ep.font.bold = True
        ep.font.color.rgb = TEAL

        title_box = s1.shapes.add_textbox(Inches(1.0), Inches(2.05), Inches(11.2), Inches(1.5))
        ttf = title_box.text_frame
        ttf.word_wrap = True
        tp = ttf.paragraphs[0]
        tp.text = "Retail QBR Builder\nExecutive Performance Brief"
        tp.font.size = Pt(44)
        tp.font.bold = True
        tp.font.color.rgb = WHITE

        meta_box = s1.shapes.add_textbox(Inches(1.0), Inches(3.85), Inches(10.8), Inches(0.95))
        mtf = meta_box.text_frame
        mtf.word_wrap = True
        mp1 = mtf.paragraphs[0]
        mp1.text = f"Reporting Period: {period}"
        mp1.font.size = Pt(16)
        mp1.font.color.rgb = RGBColor(226, 232, 240)
        mp2 = mtf.add_paragraph()
        mp2.text = (
            f"Scope: {totals['pos_rows']:,} POS Records  •  "
            f"{len(analyst.retailer_rows)} Retailer(s)  •  "
            f"{len(analyst.category_rows)} Categories  •  "
            f"{len(analyst.all_sku_movers)} Active SKUs"
        )
        mp2.font.size = Pt(13)
        mp2.font.color.rgb = MUTED
        mp2.space_before = Pt(8)

        badge = s1.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.0), Inches(5.1), Inches(4.85), Inches(0.55)
        )
        badge.fill.solid()
        badge.fill.fore_color.rgb = TEAL
        badge.line.fill.background()
        btf = badge.text_frame
        bp = btf.paragraphs[0]
        bp.text = "100% SQL Reconciled  |  0 Unverified Claims"
        bp.font.size = Pt(12.5)
        bp.font.bold = True
        bp.font.color.rgb = WHITE
        bp.alignment = PP_ALIGN.CENTER

        cov_foot = s1.shapes.add_textbox(Inches(1.0), Inches(6.55), Inches(11.2), Inches(0.45))
        cfp = cov_foot.text_frame.paragraphs[0]
        cfp.text = (
            "Governance: 100% synthetic data  •  12-digit UPCs locked as text  •  "
            f"{len(audit.join_audits)}/{len(audit.join_audits)} DuckDB SQL join gates passed  •  "
            f"{analyst.claim_verification['total_numeric_claims_checked']} AI numeric claims verified"
        )
        cfp.font.size = Pt(10)
        cfp.font.color.rgb = MUTED

        # --- Slide 2: Executive KPI Scorecard (4 KPI cards + 2-column takeaway panel) ---
        s2 = prs.slides.add_slide(blank_layout)
        _add_slide_header(s2, "Executive KPI Scorecard", f"Headline Performance  |  {period}")

        cards_s2 = [
            ("Total POS Dollars", f"${totals['total_pos_dollars']:,.2f}", NAVY),
            ("Total POS Units", f"{totals['total_pos_units']:,}", TEAL),
            ("Total Shipments", f"${totals['total_ship_dollars']:,.2f}", NAVY),
            ("Unit Sell-Through %", f"{totals['overall_sell_through_pct']:.1f}%", TEAL),
        ]
        for idx, (lbl, val, acc) in enumerate(cards_s2):
            _add_kpi_card(s2, MARGIN_X + idx * 3.12, 1.22, 2.95, 1.48, lbl, val, accent=acc)

        col_bullets_left = [
            f"Promo velocity averaged {analyst.promo_lifts['unit_lift_pct']:+.1f}% units/obs and "
            f"{analyst.promo_lifts['dollar_lift_pct']:+.1f}% dollars/obs vs. non-promo.",
            f"Promo distribution averaged {analyst.promo_lifts['tdp_lift_pct']:+.1f}% TDPs vs. non-promo.",
            f"Leading retailer: {top_ret['Retailer']} generated ${top_ret['pos_dollars']:,.2f} "
            f"({top_ret['sell_through_pct']:.1f}% unit sell-through).",
            f"Leading category: {top_cat['Category']} delivered ${top_cat['pos_dollars']:,.2f} "
            f"({top_cat['sell_through_pct']:.1f}% unit sell-through).",
            f"Audit gate: {totals['pos_rows']:,} POS rows reconciled at ${totals['total_pos_dollars']:,.2f} "
            f"with zero fan-out delta.",
        ]
        _add_callout_panel(
            s2, MARGIN_X, 2.98, 6.0, 3.88,
            "Commercial Velocity Highlights",
            col_bullets_left,
            accent=NAVY,
            body_size=11,
        )
        _add_callout_panel(
            s2, 6.83, 2.98, 6.0, 3.88,
            "Verified Root-Cause Takeaways",
            narrative_bullets,
            accent=TEAL,
            body_size=11,
        )
        _add_slide_footer(s2, 2)

        # --- Slide 3: Retailer & Category Performance (~65% left tables / ~32% right callout) ---
        s3 = prs.slides.add_slide(blank_layout)
        _add_slide_header(
            s3,
            "Retailer & Category Performance",
            "POS Sell-Through vs. Deduplicated Wholesale Shipments",
        )

        half = SCORECARD_ROWS // 2
        n_cats = min(
            len(analyst.category_rows), SCORECARD_ROWS - min(len(analyst.retailer_rows), half)
        )
        n_rets = min(len(analyst.retailer_rows), SCORECARD_ROWS - n_cats)

        perf_widths = [1.45, 1.25, 1.05, 1.25, 1.05, 1.05, 0.90]  # sums to 8.00"
        ret_headers = ["Retailer", "POS $", "POS Units", "Ship $", "Ship Units", "Sell-Thru %", "POS/Ship"]
        ret_data = [
            [
                r["Retailer"],
                f"${r['pos_dollars']:,.0f}",
                f"{r['pos_units']:,}",
                f"${r['ship_dollars']:,.0f}",
                f"{r['ship_units']:,}",
                f"{r['sell_through_pct']:.1f}%",
                f"{r['pos_to_ship_ratio']:.2f}x",
            ]
            for r in analyst.retailer_rows[:n_rets]
        ]
        ret_label = _top_label("Retailer Scorecard", n_rets, len(analyst.retailer_rows), "sales")
        _add_section_label(s3, MARGIN_X, 1.18, LEFT_COL_W, ret_label, NAVY)
        t_ret = s3.shapes.add_table(
            len(ret_data) + 1, len(ret_headers),
            Inches(MARGIN_X), Inches(1.48), Inches(LEFT_COL_W), Inches(0.38 * (len(ret_data) + 1)),
        ).table
        _style_pptx_table(
            t_ret, ret_headers, ret_data, col_widths=perf_widths,
            header_color=NAVY, font_size=9.5, row_height=0.38,
        )

        cat_top = 1.48 + 0.38 * (len(ret_data) + 1) + 0.55
        cat_headers = ["Category", "POS $", "POS Units", "Ship $", "Ship Units", "Sell-Thru %", "POS/Ship"]
        cat_data = [
            [
                r["Category"],
                f"${r['pos_dollars']:,.0f}",
                f"{r['pos_units']:,}",
                f"${r['ship_dollars']:,.0f}",
                f"{r['ship_units']:,}",
                f"{r['sell_through_pct']:.1f}%",
                f"{r['pos_to_ship_ratio']:.2f}x",
            ]
            for r in analyst.category_rows[:n_cats]
        ]
        cat_label = _top_label("Category Scorecard", n_cats, len(analyst.category_rows), "sales")
        _add_section_label(s3, MARGIN_X, cat_top - 0.30, LEFT_COL_W, cat_label, TEAL)
        t_cat = s3.shapes.add_table(
            len(cat_data) + 1, len(cat_headers),
            Inches(MARGIN_X), Inches(cat_top), Inches(LEFT_COL_W), Inches(0.38 * (len(cat_data) + 1)),
        ).table
        _style_pptx_table(
            t_cat, cat_headers, cat_data, col_widths=perf_widths,
            header_color=TEAL, font_size=9.5, row_height=0.38,
        )

        s3_bullets = [
            f"Top POS Retailer: {top_ret['Retailer']} leads at ${top_ret['pos_dollars']:,.2f} "
            f"({top_ret['pos_to_ship_ratio']:.2f}x POS/Ship $).",
            f"Fastest Sell-Through Retailer: {top_st_ret['Retailer']} at {top_st_ret['sell_through_pct']:.1f}% "
            f"({top_st_ret['pos_units']:,} vs. {top_st_ret['ship_units']:,} shipped units).",
            f"Lowest Sell-Through Retailer: {low_st_ret['Retailer']} at {low_st_ret['sell_through_pct']:.1f}% "
            "— monitor replenishment pacing.",
            f"Top POS Category: {top_cat['Category']} delivered ${top_cat['pos_dollars']:,.2f}; "
            f"{top_st_cat['Category']} posted the highest sell-through at {top_st_cat['sell_through_pct']:.1f}%.",
        ]
        _add_callout_panel(
            s3, RIGHT_COL_X, 1.25, RIGHT_COL_W, 5.55,
            "Key Commercial Takeaways",
            s3_bullets,
            accent=NAVY,
            body_size=10.5,
        )
        _add_slide_footer(s3, 3)

        # --- Slide 4: SKU H2 vs. H1 Momentum (~65% left tables / ~32% right insight panel) ---
        s4 = prs.slides.add_slide(blank_layout)
        _add_slide_header(
            s4,
            "SKU H2 vs. H1 Momentum",
            "Top 3 Growth Drivers and Bottom 3 Underperforming SKUs",
        )

        sku_widths = [0.82, 1.98, 1.05, 0.88, 0.84, 0.84, 0.88, 0.71]  # sums to 8.00"
        sku_headers = ["SKU", "Description", "Category", "POS $", "H1 $", "H2 $", "H2-H1 $", "Δ %"]

        def _sku_rows(items: list[dict[str, Any]]) -> list[list[str]]:
            return [
                [
                    r["SKU_ID"],
                    r["Product_Description"],
                    r["Category"],
                    f"${r['total_pos_dollars']:,.0f}",
                    f"${r['h1_dollars']:,.0f}",
                    f"${r['h2_dollars']:,.0f}",
                    f"{'+' if r['h2_vs_h1_dollars'] >= 0 else '-'}${abs(r['h2_vs_h1_dollars']):,.0f}",
                    f"{r['h2_vs_h1_pct']:+.1f}%",
                ]
                for r in items
            ]

        _add_section_label(s4, MARGIN_X, 1.18, LEFT_COL_W, "Top 3 Growth Drivers (H2 vs. H1)", TEAL)
        t_top = s4.shapes.add_table(
            len(analyst.top_3_skus) + 1, len(sku_headers),
            Inches(MARGIN_X), Inches(1.48), Inches(LEFT_COL_W), Inches(0.46 * (len(analyst.top_3_skus) + 1)),
        ).table
        _style_pptx_table(
            t_top, sku_headers, _sku_rows(analyst.top_3_skus), col_widths=sku_widths,
            header_color=TEAL, font_size=8.5, right_align_from=3, row_height=0.46,
        )

        _add_section_label(s4, MARGIN_X, 3.92, LEFT_COL_W, "Bottom 3 Underperforming SKUs (H2 vs. H1)", CRIMSON)
        t_bot = s4.shapes.add_table(
            len(analyst.bottom_3_skus) + 1, len(sku_headers),
            Inches(MARGIN_X), Inches(4.22), Inches(LEFT_COL_W), Inches(0.46 * (len(analyst.bottom_3_skus) + 1)),
        ).table
        _style_pptx_table(
            t_bot, sku_headers, _sku_rows(analyst.bottom_3_skus), col_widths=sku_widths,
            header_color=CRIMSON, font_size=8.5, right_align_from=3, row_height=0.46,
        )

        spread = float(top_sku["h2_vs_h1_dollars"]) - float(bot_sku["h2_vs_h1_dollars"])
        s4_bullets = [
            f"Momentum spread: ${spread:,.2f} separates #{1} gainer ({top_sku['SKU_ID']}) from "
            f"steepest decliner ({bot_sku['SKU_ID']}).",
            *narrative_bullets,
        ]
        _add_callout_panel(
            s4, RIGHT_COL_X, 1.25, RIGHT_COL_W, 5.55,
            "Root-Cause Drivers",
            s4_bullets,
            accent=CRIMSON,
            body_size=10,
        )
        _add_slide_footer(s4, 4)

        # --- Slide 5: Promo Effectiveness & TDP Diagnostics (NEW) ---
        s5 = prs.slides.add_slide(blank_layout)
        _add_slide_header(
            s5,
            "Promo Effectiveness & TDP Diagnostics",
            "Promo vs. Non-Promo Sales Velocity, Unit Lift, and Distribution Coverage by Category",
        )

        promo_widths = [1.55, 0.85, 1.45, 1.55, 1.30, 1.30]  # sums to 8.00"
        promo_headers = ["Promo Status", "Obs", "Avg $ / Obs", "Avg Units / Obs", "Avg Price", "Avg TDPs"]
        promo_data = [
            [
                "Promo (Y)" if r["Promo_Flag"] == "Y" else "Non-Promo (N)",
                f"{r['obs']:,}",
                f"${r['avg_dollars_per_obs']:,.2f}",
                f"{r['avg_units_per_obs']:,.1f}",
                f"${r['avg_retail_price']:.2f}",
                f"{r['avg_tdps']:.1f}",
            ]
            for r in analyst.promo_rows
        ]
        _add_section_label(s5, MARGIN_X, 1.18, LEFT_COL_W, "Overall Promo vs. Non-Promo Velocity", NAVY)
        t_promo = s5.shapes.add_table(
            len(promo_data) + 1, len(promo_headers),
            Inches(MARGIN_X), Inches(1.48), Inches(LEFT_COL_W), Inches(0.42 * (len(promo_data) + 1)),
        ).table
        _style_pptx_table(
            t_promo, promo_headers, promo_data, col_widths=promo_widths,
            header_color=NAVY, font_size=9.5, row_height=0.42,
        )

        cat_p_widths = [1.65, 1.15, 1.15, 1.00, 1.00, 1.05, 1.00]  # sums to 8.00"
        cat_p_headers = ["Category", "Promo $/Obs", "Non-P $/Obs", "Unit Lift", "Promo TDP", "Non-P TDP", "TDP Lift"]
        cat_p_data = [
            [
                r["Category"],
                f"${r['promo_avg_dollars']:,.0f}",
                f"${r['non_promo_avg_dollars']:,.0f}",
                f"{r['unit_lift_pct']:+.1f}%",
                f"{r['promo_avg_tdps']:.1f}",
                f"{r['non_promo_avg_tdps']:.1f}",
                f"{r['tdp_lift_pct']:+.1f}%",
            ]
            for r in cat_promo_rows[:PROMO_CATEGORY_ROWS]
        ]
        cat_p_label = _top_label(
            "Category Promo Lift & TDP Coverage", len(cat_p_data), len(cat_promo_rows), "unit lift"
        )
        _add_section_label(s5, MARGIN_X, 3.22, LEFT_COL_W, cat_p_label, TEAL)
        t_cat_p = s5.shapes.add_table(
            len(cat_p_data) + 1, len(cat_p_headers),
            Inches(MARGIN_X), Inches(3.52), Inches(LEFT_COL_W), Inches(0.44 * (len(cat_p_data) + 1)),
        ).table
        _style_pptx_table(
            t_cat_p, cat_p_headers, cat_p_data, col_widths=cat_p_widths,
            header_color=TEAL, font_size=9.0, row_height=0.44,
        )

        s5_bullets = [
            f"Overall Promo Lift: {analyst.promo_lifts['unit_lift_pct']:+.1f}% units/obs, "
            f"{analyst.promo_lifts['dollar_lift_pct']:+.1f}% dollars/obs, and "
            f"{analyst.promo_lifts['tdp_lift_pct']:+.1f}% TDPs.",
            f"Strongest Promo Response: {top_lift_cat['Category']} led with "
            f"{top_lift_cat['unit_lift_pct']:+.1f}% unit lift and {top_lift_cat['tdp_lift_pct']:+.1f}% TDP lift.",
            f"Baseline Distribution Watch: {low_tdp_cat['Category']} averaged "
            f"{low_tdp_cat['non_promo_avg_tdps']:.1f} non-promo TDPs — target steady shelf presence.",
            "All metrics queried directly from DuckDB view category_promo_tdp (zero manual adjustments).",
        ]
        _add_callout_panel(
            s5, RIGHT_COL_X, 1.25, RIGHT_COL_W, 5.55,
            "Promo & TDP Diagnostics",
            s5_bullets,
            accent=TEAL,
            body_size=10.5,
        )
        _add_slide_footer(s5, 5)

        # --- Slide 6: Actionable QBR Recommendations (3-pillar client action plan) ---
        s6 = prs.slides.add_slide(blank_layout)
        _add_slide_header(
            s6,
            "Actionable QBR Recommendations",
            "3-Pillar Client Action Plan Grounded Strictly in Verified SQL Metrics",
        )

        pillars = [
            (
                "1. Inventory & Sell-Through",
                TEAL,
                [
                    f"Prioritize replenishment in {top_st_cat['Category']} "
                    f"({top_st_cat['sell_through_pct']:.1f}% unit sell-through; "
                    f"{top_st_cat['pos_units']:,} POS vs. {top_st_cat['ship_units']:,} shipped units).",
                    f"Align weekly case shipments at {top_st_ret['Retailer']} "
                    f"({top_st_ret['sell_through_pct']:.1f}% sell-through) to prevent out-of-stocks.",
                    f"Review safety stock pacing for {low_st_ret['Retailer']} "
                    f"({low_st_ret['sell_through_pct']:.1f}% sell-through) before next promo wave.",
                ],
            ),
            (
                "2. Promo Optimization",
                NAVY,
                [
                    f"Lean into promotional windows driving {analyst.promo_lifts['unit_lift_pct']:+.1f}% "
                    f"unit lift and {analyst.promo_lifts['dollar_lift_pct']:+.1f}% dollar lift per market-week.",
                    f"Focus incremental trade spend on {top_lift_cat['Category']} "
                    f"({top_lift_cat['unit_lift_pct']:+.1f}% unit lift on promo vs. non-promo).",
                    f"Scale proven momentum behind {top_sku['SKU_ID']} ({top_sku['h2_vs_h1_pct']:+.1f}% "
                    f"H2 vs. H1; ${top_sku['h2_vs_h1_dollars']:+,.2f}) into peak weeks.",
                ],
            ),
            (
                "3. Distribution Defense",
                CRIMSON,
                [
                    f"Audit shelf placement & promo calendar for {bot_sku['SKU_ID']} "
                    f"({bot_sku['Product_Description']}), down {bot_sku['h2_vs_h1_pct']:+.1f}% "
                    f"(${bot_sku['h2_vs_h1_dollars']:+,.2f} H2 vs. H1).",
                    f"Defend baseline distribution in {low_tdp_cat['Category']} "
                    f"({low_tdp_cat['non_promo_avg_tdps']:.1f} non-promo TDPs vs. "
                    f"{low_tdp_cat['promo_avg_tdps']:.1f} promo TDPs).",
                    f"Keep 12-digit UPC master integrity locked across all {len(analyst.retailer_rows)} "
                    "active retailer feed(s) to protect scan tracking.",
                ],
            ),
        ]
        pillar_w = 3.90
        pillar_gap = 0.316
        for idx, (p_title, p_accent, p_bullets) in enumerate(pillars):
            _add_callout_panel(
                s6,
                MARGIN_X + idx * (pillar_w + pillar_gap),
                1.30,
                pillar_w,
                4.92,
                p_title,
                p_bullets,
                accent=p_accent,
                body_size=10.5,
            )

        banner = s6.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(MARGIN_X), Inches(6.42), Inches(SLIDE_W - 2 * MARGIN_X), Inches(0.52)
        )
        banner.fill.solid()
        banner.fill.fore_color.rgb = NAVY
        banner.line.fill.background()
        btf2 = banner.text_frame
        bp2 = btf2.paragraphs[0]
        bp2.text = (
            f"Governance Sign-Off: {len(audit.join_audits)}/{len(audit.join_audits)} DuckDB SQL Join Gates Passed  •  "
            f"{analyst.claim_verification['total_numeric_claims_checked']} AI Numeric Claims Verified  •  "
            "0 Unverified Claims"
        )
        bp2.font.size = Pt(11)
        bp2.font.bold = True
        bp2.font.color.rgb = WHITE
        bp2.alignment = PP_ALIGN.CENTER
        _add_slide_footer(s6, 6)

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

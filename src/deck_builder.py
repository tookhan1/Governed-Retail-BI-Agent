"""Build the six-slide PowerPoint deck in the same style as the website.

The slides use the website's own numbers and sentences (src/web_report.py). Yellow is only for
shelf price tags. Dark bars are the subject and grey bars are what it's compared with. Blue is up
and orange is down, always with a sign as well.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from math import floor, log10
from typing import Any

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_TICK_LABEL_POSITION, XL_TICK_MARK
from pptx.enum.dml import MSO_THEME_COLOR as THEME
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

# The deck's colours live in its theme, so PowerPoint's Design tab can change them all at once.
THEME_COLORS = {
    "dk1": "12372A", "lt1": "FFFFFF", "dk2": "48635A", "lt2": "EDF1F0",
    "accent1": "1B6FA8", "accent2": "C96E0A", "accent3": "FFD92E",
    "accent4": "94A59F", "accent5": "D2DBD8", "accent6": "8C9D97",
    "hlink": "1B6FA8", "folHlink": "48635A",
}  # fmt: skip
INK, WHITE, SOFT, FLOOR = THEME.TEXT_1, THEME.BACKGROUND_1, THEME.TEXT_2, THEME.BACKGROUND_2
UP, DOWN, TAG = THEME.ACCENT_1, THEME.ACCENT_2, THEME.ACCENT_3
BASE, LINE, RAIL = THEME.ACCENT_4, THEME.ACCENT_5, THEME.ACCENT_6
FONT = "Arial"

SLIDE_W, SLIDE_H, LEFT = 13.333, 7.5, 0.6
WIDTH = SLIDE_W - 2 * LEFT
MAX_ROWS = 5
MAX_BAYS, MAX_PACKS = 4, 5
NO_STYLE_TABLE = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"


# ---------- Small helpers ----------


@dataclass
class Line:
    """One paragraph of text."""

    text: str
    size: float = 14
    bold: bool = False
    color: Any = INK
    before: float = 0


def _usd(n: float) -> str:
    return f"{'-' if round(n) < 0 else ''}${abs(n):,.0f}"


def _signed_usd(n: float) -> str:
    return ("+" if round(n) > 0 else "") + _usd(n)


def _pct(n: float | None) -> str:
    return "n/a" if n is None else f"{n:+.1f}%"


def _per_100(n: float | None) -> str:
    return "n/a" if n is None else f"{n:,.0f}"


def _count(n: int, word: str) -> str:
    return f"{n:,} {word}" + ("" if n == 1 else "s")


def text_width(text: str, size: float, bold: bool = False) -> float:
    """Estimate how many inches a line of Arial takes up, erring slightly wide."""
    ems = 0.0
    for char in text:
        if char in "iIjl.,:;'|!":
            ems += 0.28
        elif char in "ftr()- /":
            ems += 0.34
        elif char in "mMW%":
            ems += 0.89
        elif char.isupper() or char in "w&+…":
            ems += 0.72
        else:
            ems += 0.56
    return ems * size / 72 * (1.06 if bold else 1.0)


def _fit(text: str, width: float, size: float, bold: bool = False) -> str:
    """Shorten `text` with an ellipsis until it fits on one line `width` inches long."""
    if text_width(text, size, bold) <= width:
        return text
    while text and text_width(text + "…", size, bold) > width:
        text = text[:-1]
    return text.rstrip() + "…"


def _nice_step(size: float, parts: int) -> float:
    """Return a round step so that `size` fits in at most `parts` steps."""
    rough = size / parts
    power = 10 ** floor(log10(rough))
    return next(m * power for m in (1, 2, 2.5, 5, 10) if m * power >= rough)


def _describe(shape: Any, name: str, description: str = "") -> Any:
    """Name a shape for PowerPoint's Selection pane and describe it for screen readers."""
    shape.name = name
    if description:
        shape._element.xpath(".//p:cNvPr")[0].set("descr", description)
    return shape


def _text(
    slide: Any, x: float, y: float, w: float, h: float, lines: list[Line], name: str,
    align: Any = PP_ALIGN.LEFT, anchor: Any = MSO_ANCHOR.TOP,
) -> Any:  # fmt: skip
    box = _describe(slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)), name)
    frame = box.text_frame
    frame.word_wrap = True
    frame.vertical_anchor = anchor
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    for i, line in enumerate(lines):
        paragraph = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        paragraph.alignment = align
        paragraph.space_before = Pt(line.before)
        run = paragraph.add_run()
        run.text = line.text
        run.font.size, run.font.bold = Pt(line.size), line.bold
        run.font.color.theme_color = line.color
    return box


def _box(shapes: Any, x: float, y: float, w: float, h: float, color: Any, name: str, radius: float = 0) -> Any:
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
    shape = _describe(shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h)), name)
    if radius:
        shape.adjustments[0] = radius / min(w, h)
    shape.fill.solid()
    shape.fill.fore_color.theme_color = color
    shape.line.fill.background()
    shape.shadow.inherit = False
    return shape


def _legend(slide: Any, x: float, y: float, items: list[tuple[str, Any]]) -> None:
    for label, color in items:
        _box(slide.shapes, x, y + 0.04, 0.16, 0.16, color, f"Key: {label}")
        _text(slide, x + 0.25, y, 2.6, 0.24, [Line(label, 12, color=SOFT)], f"Key label: {label}")
        x += 0.55 + len(label) * 0.095


def _tag(slide: Any, x: float, y: float, w: float, item: dict[str, Any]) -> None:
    """Draw a yellow shelf price tag: a name, a big change, and 'was' and 'now'."""
    _box(slide.shapes, x, y, w, 1.12, TAG, f"Price tag: {item['name']}", radius=0.05)
    _text(slide, x + 0.18, y + 0.12, w - 0.36, 0.26, [Line(_fit(item["name"], w - 0.36, 14, True), 14, True)], "Tag name")
    _text(slide, x + 0.18, y + 0.42, w * 0.55, 0.6, [Line(_pct(item["change_pct"]), 30, True)], "Tag change")
    was = [Line(f"Was {_usd(item['before'])}", 12), Line(f"Now {_usd(item['after'])}", 12, True)]
    _text(slide, x + w * 0.5, y + 0.58, w * 0.5 - 0.18, 0.44, was, "Tag before and after", align=PP_ALIGN.RIGHT)


# ---------- Theme and layouts ----------


def _set_theme(prs: Any) -> None:
    """Write the colours and font into the deck's theme."""
    part = prs.slide_master.part.part_related_by(RT.THEME)
    root = etree.fromstring(part.blob)
    a = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    root.set("name", "Retail QBR Builder")
    for name, value in THEME_COLORS.items():
        slot = root.find(f".//a:clrScheme/a:{name}", a)
        for child in list(slot):
            slot.remove(child)
        etree.SubElement(slot, f"{{{a['a']}}}srgbClr").set("val", value)
    for font in root.findall(".//a:fontScheme/*/a:latin", a):
        font.set("typeface", FONT)
    part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _place(shape: Any, x: float, y: float, w: float, h: float) -> None:
    shape.left, shape.top, shape.width, shape.height = Inches(x), Inches(y), Inches(w), Inches(h)


def _style_placeholder(shape: Any, size: float, bold: bool, color: Any, anchor: Any) -> None:
    """Set a layout placeholder's look, so every slide's title inherits it."""
    frame = shape.text_frame
    frame.vertical_anchor, frame.word_wrap = anchor, True
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    body = frame._txBody
    style = body.find(qn("a:lstStyle"))
    for child in list(style):
        style.remove(child)
    level = etree.SubElement(style, qn("a:lvl1pPr"), algn="l", marL="0", indent="0")
    etree.SubElement(level, qn("a:buNone"))
    run = etree.SubElement(level, qn("a:defRPr"), sz=str(int(size * 100)), b="1" if bold else "0")
    etree.SubElement(etree.SubElement(run, qn("a:solidFill")), qn("a:schemeClr"), val=color)


def _layouts(prs: Any) -> tuple[Any, Any]:
    """Keep two layouts, a dark cover and a light content slide, and restyle them."""
    cover, content = prs.slide_layouts[0], prs.slide_layouts[5]
    for layout in list(prs.slide_layouts):
        if layout not in (cover, content):
            prs.slide_layouts.remove(layout)
    for layout, name, background in ((cover, "Cover", INK), (content, "Finding", FLOOR)):
        layout.name = name
        layout.background.fill.solid()
        layout.background.fill.fore_color.theme_color = background
        for shape in list(layout.placeholders):
            if shape.placeholder_format.idx >= 10:  # The date, footer and number boxes.
                shape._element.getparent().remove(shape._element)

    title, subtitle = cover.placeholders[0], cover.placeholders[1]
    _place(title, LEFT, 2.3, 6.7, 0.95)
    _style_placeholder(title, 44, True, "bg1", MSO_ANCHOR.BOTTOM)
    _place(subtitle, LEFT, 3.4, 6.7, 0.5)
    _style_placeholder(subtitle, 24, False, "accent5", MSO_ANCHOR.TOP)
    _place(content.placeholders[0], LEFT, 0.45, WIDTH, 0.55)
    _style_placeholder(content.placeholders[0], 28, True, "tx1", MSO_ANCHOR.MIDDLE)

    for shape in prs.slide_master.placeholders:  # The master was drawn for older, narrower slides.
        _place(shape, LEFT, shape.top / 914400, WIDTH, shape.height / 914400)
    return cover, content


def _add_finding(prs: Any, layout: Any, title: str, subtitle: str, dark: bool = False) -> Any:
    """Add a content slide: a title that states the finding, one line of context, and a footer."""
    slide = prs.slides.add_slide(layout)
    slide.shapes.title.text_frame.text = title
    if dark:
        slide.background.fill.solid()
        slide.background.fill.fore_color.theme_color = INK
        slide.shapes.title.text_frame.paragraphs[0].runs[0].font.color.theme_color = WHITE
    soft = LINE if dark else SOFT
    _text(slide, LEFT, 1.05, WIDTH, 0.3, [Line(subtitle, 16, color=soft)], "Subtitle")
    _text(slide, LEFT, 7.05, 8, 0.2, [Line("Retail QBR Builder. Synthetic data.", 11, color=soft)], "Footer")
    number = _text(slide, SLIDE_W - LEFT - 1, 7.05, 1, 0.2, [Line("", 11, color=soft)], "Slide number", PP_ALIGN.RIGHT)
    run = number.text_frame.paragraphs[0]._p.find(qn("a:r"))
    field = etree.Element(qn("a:fld"), id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}", type="slidenum")
    field.extend(list(run))
    field.find(qn("a:t")).text = str(len(prs.slides))
    run.getparent().replace(run, field)
    return slide


# ---------- Charts and tables ----------


def _chart(
    slide: Any, kind: Any, x: float, y: float, w: float, h: float, names: list[str],
    series: list[tuple[str, list[float | None], Any]], number_format: str, name: str, description: str,
    gap: int, overlap: int, labels: bool = True,
) -> Any:  # fmt: skip
    """Add a real PowerPoint chart, so its data can be edited."""
    data = CategoryChartData(number_format=number_format)
    data.categories = names
    for label, values, _ in series:
        data.add_series(label, values)
    frame = slide.shapes.add_chart(kind, Inches(x), Inches(y), Inches(w), Inches(h), data)
    _describe(frame, name, description)
    chart = frame.chart
    chart.has_legend = chart.has_title = False
    chart.font.size = Pt(12)
    chart.font.color.theme_color = SOFT
    plot = chart.plots[0]
    plot.gap_width, plot.overlap = gap, overlap
    for drawn, (_, _, color) in zip(plot.series, series, strict=True):
        drawn.format.fill.solid()
        drawn.format.fill.fore_color.theme_color = color
        drawn.invert_if_negative = False
    axis = chart.value_axis
    axis.minimum_scale = 0
    if labels:  # Leave room past the longest bar for its label.
        longest = max((v for _, values, _ in series for v in values if v), default=1)
        axis.maximum_scale = longest * (1.25 if kind == XL_CHART_TYPE.BAR_CLUSTERED else 1.12)
    axis.has_major_gridlines = not labels
    axis.format.line.fill.background()
    if labels:
        axis.tick_label_position = XL_TICK_LABEL_POSITION.NONE
        plot.has_data_labels = True
        plot.data_labels.number_format, plot.data_labels.number_format_is_linked = number_format, False
        plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
        plot.data_labels.font.size = Pt(12)
        plot.data_labels.font.color.theme_color = INK
    else:
        axis.major_gridlines.format.line.color.theme_color = LINE
        axis.tick_labels.number_format, axis.tick_labels.number_format_is_linked = number_format, False
    axis.major_tick_mark = XL_TICK_MARK.NONE
    chart.category_axis.major_tick_mark = XL_TICK_MARK.NONE
    chart.category_axis.format.line.color.theme_color = RAIL
    if kind == XL_CHART_TYPE.BAR_CLUSTERED:
        chart.category_axis.reverse_order = True  # Read from the top, like the table under it.
    return chart


def _table(slide: Any, x: float, y: float, widths: list[float], rows: list[list[str]], name: str, row_h: float = 0.34) -> None:
    """Add a plain table: a header, thin row lines, and numbers aligned right."""
    frame = slide.shapes.add_table(
        len(rows), len(widths), Inches(x), Inches(y), Inches(sum(widths)), Inches(row_h * len(rows))
    )
    _describe(frame, name)
    table = frame.table
    table.horz_banding = False
    table._tbl.tblPr.find(qn("a:tableStyleId")).text = NO_STYLE_TABLE
    for column, width in zip(table.columns, widths, strict=True):
        column.width = Inches(width)
    for r, values in enumerate(rows):
        table.rows[r].height = Inches(row_h)
        for c, value in enumerate(values):
            cell = table.cell(r, c)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_top = cell.margin_bottom = Inches(0.02)
            cell.margin_left = Inches(0 if c == 0 else 0.06)
            cell.margin_right = Inches(0 if c == len(values) - 1 else 0.06)
            paragraph = cell.text_frame.paragraphs[0]
            paragraph.alignment = PP_ALIGN.LEFT if c == 0 else PP_ALIGN.RIGHT
            run = paragraph.add_run()
            run.text = _fit(value, widths[c] - 0.12, 12, r == 0)
            run.font.size, run.font.bold = Pt(12), r == 0
            run.font.color.theme_color = INK
            line = etree.SubElement(cell._tc.get_or_add_tcPr(), qn("a:lnB"), w=str(Pt(1.5 if r == 0 else 0.75)))
            fill = etree.SubElement(line, qn("a:solidFill"))
            etree.SubElement(fill, qn("a:schemeClr"), val="tx1" if r == 0 else "accent5")


# ---------- The six slides ----------


def _cover(prs: Any, layout: Any, view: dict[str, Any], period: dict[str, Any]) -> None:
    slide = prs.slides.add_slide(layout)
    slide.shapes.title.text_frame.text = "Retail QBR Builder"
    slide.placeholders[1].text_frame.text = "Executive Performance Brief"
    scope = f"{_count(len(view['products']), 'product')} at {_count(len(view['retailers']), 'retailer')}"
    weeks = f"Weeks ending {period['start']} to {period['end']}"
    if period["weeks"] == 1:
        weeks = f"Week ending {period['end']}"
    details = [
        Line(weeks, 16, color=WHITE),
        Line(f"{scope}. All data is synthetic.", 16, color=LINE, before=4),
    ]
    _text(slide, LEFT, 4.35, 6.7, 0.7, details, "Period and scope")

    # A stocked shelf: one stack per category, taller for higher sales, with the headline as its tag.
    x0, shelf_y = 8.05, 4.3
    _box(slide.shapes, x0, shelf_y, SLIDE_W - x0, 0.09, RAIL, "Shelf")
    stacks = view["categories"][:5]
    most = max((c["sales"] for c in stacks), default=0) or 1
    group, spacing = slide.shapes.add_group_shape(), (3.9 + 0.15) / max(len(stacks), 1)
    for i, category in enumerate(stacks):
        for level in range(max(1, round(category["sales"] / most * 6))):
            y = shelf_y - 0.42 * (level + 1)
            _box(group.shapes, x0 + 0.3 + i * spacing, y, spacing - 0.15, 0.39, UP, "Block")
    listed = ", ".join(f"{c['name']} {_usd(c['sales'])}" for c in stacks)
    _describe(group, "Stocked shelf", f"Stacks sized by category sales: {listed}")
    totals = view["totals"]
    if totals["change_pct"] is None:
        _box(slide.shapes, x0 + 0.3, shelf_y + 0.3, 3.9, 1.12, TAG, "Price tag: total sales", radius=0.05)
        _text(slide, x0 + 0.48, shelf_y + 0.42, 3.5, 0.26, [Line("Total sales", 14, True)], "Tag name")
        _text(slide, x0 + 0.48, shelf_y + 0.72, 3.5, 0.6, [Line(_usd(totals["sales"]), 30, True)], "Tag amount")
    else:
        _tag(slide, x0 + 0.3, shelf_y + 0.3, 3.9, {**totals, "name": "Total sales"})


def _summary(prs: Any, layout: Any, view: dict[str, Any], period: dict[str, Any]) -> None:
    totals, headline = view["totals"], view["headline"]
    half = period["weeks_per_half"]
    compared = (
        f"Compared with the first {_count(half, 'week')}"
        + (", leaving out the middle week" if period["weeks"] % 2 else "")
        if half
        else "One week of sales isn't enough to show growth"
    )
    slide = _add_finding(prs, layout, headline[0].rstrip("."), compared)
    ratio = totals["sold_per_100"]
    figures = [
        ("Sales", _usd(totals["sales"]), f"{_pct(totals['change_pct'])} between halves" if half else ""),
        ("Units sold", f"{totals['units']:,}", f"${totals['sales'] / (totals['units'] or 1):,.2f} average price"),
        ("Units shipped", f"{totals['ship_units']:,}", f"{_usd(totals['ship_dollars'])} in shipments"),
        (
            "Sold per 100 shipped",
            _per_100(ratio),
            "No shipments in the files" if ratio is None else f"Store stock is {'shrinking' if ratio > 100 else 'building'}",
        ),
    ]
    column = WIDTH / 4
    for i, (label, value, extra) in enumerate(figures):
        x = LEFT + i * column + (0.25 if i else 0)
        if i:
            _box(slide.shapes, LEFT + i * column, 1.75, 0.012, 1.05, LINE, "Divider")
        lines = [Line(label, 13, color=SOFT), Line(value, 28, True, before=1), Line(extra, 13, color=SOFT, before=1)]
        _text(slide, x, 1.72, column - 0.3, 1.1, lines, label)

    weeks, labels = view["weeks"], len(view["weeks"]) <= 6
    _text(slide, LEFT, 3.25, 4.7, 0.32, [Line("Sales by week", 18, True)], "Heading: sales by week")
    series = [("First half", "before", BASE), ("Middle week", "middle", LINE), ("Second half", "after", INK)]
    used = [(n, h, c) for n, h, c in series if any(w["half"] == h for w in weeks)]
    if half:
        _legend(slide, LEFT, 3.68, [(n, c) for n, _, c in used])
    days = [re.sub(r", \d+$", "", w["day"]) for w in weeks]
    _chart(
        slide, XL_CHART_TYPE.COLUMN_CLUSTERED, LEFT - 0.1, 3.95, 4.9, 2.95, days,
        [(n, [w["sales"] if w["half"] == h else None for w in weeks], c if half else INK) for n, h, c in used],
        '[>=1000000]$0.00,,"M";[>=1000]$0,"K";$0', "Sales by week",
        "Weekly sales: " + ", ".join(f"{d} {_usd(w['sales'])}" for d, w in zip(days, weeks, strict=True)),
        gap=45, overlap=100, labels=labels,
    )  # fmt: skip

    x = 5.95
    _text(slide, x, 3.25, 6.7, 0.32, [Line("What to look at first", 18, True)], "Heading: what to look at first")
    marks = {"up": UP, "down": DOWN, "stock": RAIL}
    for i, insight in enumerate(view["insights"]):
        y = 3.75 + i * 1.08
        _box(slide.shapes, x, y + 0.03, 0.17, 0.17, marks[insight["kind"]], f"Marker: {insight['kind']}")
        lines = [Line(insight["title"], 14, True), Line(insight["text"], 13, color=SOFT, before=2)]
        _text(slide, x + 0.32, y, SLIDE_W - LEFT - x - 0.32, 1.0, lines, f"Insight {i + 1}")


def _shelf(prs: Any, layout: Any, view: dict[str, Any]) -> None:
    """Draw the website's shelf: products stack up when sales grew and hang down when they fell."""
    bays = view["categories"][:MAX_BAYS]
    packs = {
        bay["name"]: sorted(
            sorted((p for p in view["products"] if p["category"] == bay["name"]), key=lambda p: -abs(p["change"]))[:MAX_PACKS],
            key=lambda p: -p["change"],
        )
        for bay in bays
    }
    changes = [p["change"] for items in packs.values() for p in items]
    up, down = max([0.0, *changes]), max([0.0, *(-c for c in changes)])
    if not up and not down:
        slide = _add_finding(prs, layout, "Growth needs at least two weeks of sales", "Add more weeks to see what moved")
        rows = [["Category", "Sales", "Units sold"]] + [[c["name"], _usd(c["sales"]), f"{c['units']:,}"] for c in view["categories"][:8]]
        _table(slide, LEFT, 1.8, [4.0, 2.0, 2.0], rows, "Sales by category", 0.42)
        return

    best = max(view["categories"], key=lambda c: c["change"])
    worst = min(view["categories"], key=lambda c: c["change"])
    title = f"{best['name']} added the most sales" if best["change"] > 0 else f"{worst['name']} lost the most sales"
    step = _nice_step(up + down, 11)
    subtitle = f"Each block is {_usd(step)} of change. Above the shelf is growth, below it is decline"
    slide = _add_finding(prs, layout, title if text_width(title, 28, True) <= WIDTH else "What moved", subtitle)

    bay_w = min(WIDTH / len(bays), 4.2)
    label_h, top, bottom = 0.54, 1.65, 5.5
    scale = (bottom - top - label_h * bool(up) - label_h * bool(down) - 0.1) / (up + down)
    rail_y = top + (label_h if up else 0) + up * scale
    _box(slide.shapes, LEFT, rail_y, bay_w * len(bays), 0.08, RAIL, "Shelf: no change")
    block, pack_w = step * scale, min(0.46, bay_w / (MAX_PACKS + 2.4))
    group = slide.shapes.add_group_shape()
    for b, bay in enumerate(bays):
        items, left = packs[bay["name"]], LEFT + b * bay_w
        for i, product in enumerate(items):
            rises, height = product["change"] >= 0, abs(product["change"]) * scale
            x = left + bay_w * (i + 0.5) / len(items) - pack_w / 2
            drawn = 0.0
            while height - drawn > 0.01:
                size = min(block, height - drawn)
                inner = max(size - 0.03, 0.012)
                y = rail_y - 0.02 - drawn - inner if rises else rail_y + 0.1 + drawn
                _box(group.shapes, x, y, pack_w, inner, UP if rises else DOWN, f"{product['name']} block")
                drawn += size
            first, last = i == 0 and rises and height > 0, i == len(items) - 1 and not rises
            if first or last:
                most = bay_w - 0.2
                name = _fit(product["name"], most, 11)
                room = min(most, max(text_width(name, 11), 1.0) + 0.1)
                lines = [Line(_signed_usd(product["change"]), 14, True), Line(name, 11)]
                alone, center = len(items) == 1, x + pack_w / 2 - room / 2
                if first:
                    label_x = center if alone else min(x, left + bay_w - 0.1 - room)
                    align = PP_ALIGN.CENTER if alone else PP_ALIGN.LEFT
                    _text(slide, label_x, rail_y - height - label_h, room, label_h - 0.06, lines, "Biggest gain", align, MSO_ANCHOR.BOTTOM)
                else:
                    label_x = center if alone else max(x + pack_w - room, left + 0.1)
                    align = PP_ALIGN.CENTER if alone else PP_ALIGN.RIGHT
                    _text(slide, label_x, rail_y + 0.16 + height, room, label_h - 0.06, lines, "Biggest drop", align)
        tag_w = (bay_w * len(bays) - 0.14 * (len(bays) - 1)) / len(bays)
        _tag(slide, LEFT + b * (tag_w + 0.14), 5.68, tag_w, bay)
    _describe(group, "Shelf chart", "Change in sales by product. " + "; ".join(f"{p['name']} {_signed_usd(p['change'])}" for items in packs.values() for p in items))
    shown = sum(len(items) for items in packs.values())
    if shown < len(view["products"]):
        note = f"Showing {len(bays)} of {_categories(len(view['categories']))} and their biggest changes. The workbook lists every product."
        _text(slide, 5.2, 7.05, 6.4, 0.2, [Line(note, 11, color=SOFT)], "What is shown", PP_ALIGN.RIGHT)


def _categories(n: int) -> str:
    return f"{n} categor{'y' if n == 1 else 'ies'}"


def _stock(prs: Any, layout: Any, view: dict[str, Any]) -> None:
    ratio = view["totals"]["sold_per_100"]
    title = "There are no shipments to compare" if ratio is None else f"Stores sold {ratio:,.0f} units for every 100 shipped"
    subtitle = "Above 100, stores are selling down their stock. Below 100, stock is building up"
    slide = _add_finding(prs, layout, title, subtitle)
    _legend(slide, LEFT, 1.62, [("Units shipped", BASE), ("Units sold", INK)])
    gap = 0.6
    width = (WIDTH - gap) / 2
    for i, (word, rows) in enumerate((("retailer", view["retailers"]), ("category", view["categories"]))):
        x, shown = LEFT + i * (width + gap), rows[:MAX_ROWS]
        several = _categories(len(rows)) if word == "category" else _count(len(rows), word)
        heading = f"By {word}" if len(shown) == len(rows) else f"Top {len(shown)} of {several} by sales"
        _text(slide, x, 2.02, width, 0.32, [Line(heading, 18, True)], f"Heading: by {word}")
        _chart(
            slide, XL_CHART_TYPE.BAR_CLUSTERED, x - 0.1, 2.35, width + 0.1, 2.4,
            [_fit(r["name"], 1.7, 12) for r in shown],
            [("Units shipped", [r["ship_units"] for r in shown], BASE), ("Units sold", [r["units"] for r in shown], INK)],
            "#,##0", f"Units by {word}",
            "; ".join(f"{r['name']}: {r['ship_units']:,} shipped, {r['units']:,} sold" for r in shown),
            gap=45, overlap=-5,
        )  # fmt: skip
        table = [[word.capitalize(), "Sales", "Change", "Sold per 100"]]
        table += [[r["name"], _usd(r["sales"]), _pct(r["change_pct"]), _per_100(r["sold_per_100"])] for r in shown]
        _table(slide, x, 4.88, [width - 3.45, 1.2, 0.95, 1.3], table, f"Scorecard by {word}")


def _promotion(prs: Any, layout: Any, view: dict[str, Any], promo_rows: list[dict[str, Any]]) -> None:
    promo = view["promo"]
    overall = promo["overall"]
    if overall["lift_pct"] is None:
        slide = _add_finding(prs, layout, "There is no promotion to compare", "The files need both promoted and unpromoted weeks")
        text = "Set Promo_Flag to Y for promoted weeks and N for the rest, then build the review again."
        _text(slide, LEFT, 1.9, 9, 0.6, [Line(text, 16)], "What to do")
        return

    lift = overall["lift_pct"]
    title = f"Promoted products sold {abs(lift):.1f}% {'more' if lift >= 0 else 'fewer'} units"
    subtitle = "Average per market-week: one product, in one region of a retailer, for one week"
    slide = _add_finding(prs, layout, title, subtitle)
    parts = [c for c in promo["categories"] if c["lift_pct"] is not None]
    shown = [{**overall, "name": "All categories"}, *parts[:MAX_ROWS]]
    _legend(slide, LEFT, 1.62, [("Not promoted", BASE), ("Promoted", INK)])
    _text(slide, LEFT, 2.02, 6.6, 0.32, [Line("Units a market-week", 18, True)], "Heading: units a market-week")
    _chart(
        slide, XL_CHART_TYPE.BAR_CLUSTERED, LEFT - 0.1, 2.4, 6.7, min(4.4, 0.6 + 0.85 * len(shown)),
        [_fit(c["name"], 1.9, 12) for c in shown],
        [("Not promoted", [c["without_units"] for c in shown], BASE), ("Promoted", [c["with_units"] for c in shown], INK)],
        "#,##0", "Units on promotion",
        "; ".join(f"{c['name']}: {c['with_units']:,.0f} promoted, {c['without_units']:,.0f} not" for c in shown),
        gap=45, overlap=-5,
    )  # fmt: skip

    x, width = 7.75, SLIDE_W - LEFT - 7.75
    _text(slide, x, 2.02, width, 0.32, [Line("What else was different", 18, True)], "Heading: what else was different")
    by_flag = {r["Promo_Flag"]: r for r in promo_rows}
    off, on = by_flag["N"], by_flag["Y"]
    table = [["Average", "Not promoted", "Promoted", "Difference"]]
    for label, key, style in (
        ("Units", "avg_units_per_obs", "{:,.0f}"),
        ("Sales", "avg_dollars_per_obs", "${:,.0f}"),
        ("Price", "avg_retail_price", "${:,.2f}"),
        ("TDPs", "avg_tdps", "{:,.1f}"),
    ):
        before, after = float(off[key] or 0), float(on[key] or 0)
        change = lift if label == "Units" else (after / before - 1) * 100 if before else None
        table.append([label, style.format(before), style.format(after), _pct(change)])
    _table(slide, x, 2.45, [width - 3.55, 1.35, 1.05, 1.15], table, "With and without promotion", 0.46)
    notes = [
        Line("Read this with care", 14, True),
        Line("The two went together, but this doesn't prove promotion caused the difference.", 14, color=SOFT, before=2),
    ]
    if len(shown) - 1 < len(view["categories"]):
        notes.append(Line(f"Showing the top {len(shown) - 1} of {_categories(len(view['categories']))} by sales.", 12, color=SOFT, before=8))
    _text(slide, x, 5.1, width, 1.4, notes, "Caution")


def _next_steps(view: dict[str, Any]) -> list[tuple[str, list[str]]]:
    """Turn the findings into three plain actions."""
    shipped = [c for c in view["categories"] if c["sold_per_100"] is not None]
    stock = ["Add shipment data to see where store stock is running down."]
    if shipped:
        top = max(shipped, key=lambda c: c["sold_per_100"])
        if top["sold_per_100"] > 100:
            stock = [f"Stores sold {top['sold_per_100']:,.0f} {top['name']} for every 100 shipped. Check the next order covers it."]
        else:
            low = min(shipped, key=lambda c: c["sold_per_100"])
            stock = [f"Stores sold only {low['sold_per_100']:,.0f} {low['name']} for every 100 shipped. Hold back until stock clears."]
        fast = [r for r in view["retailers"] if (r["sold_per_100"] or 0) > 100]
        if fast and len(view["retailers"]) > 1:
            first = max(fast, key=lambda r: r["sold_per_100"])
            stock.append(f"Start with {first['name']}, at {first['sold_per_100']:,.0f} per 100.")

    moved = [p for p in view["products"] if p["change_pct"] is not None]
    best = max(moved, key=lambda p: p["change"], default=None)
    worst = min(moved, key=lambda p: p["change"], default=None)
    unknown = "One week of sales can't show this. Add at least one more week."
    one_week = len(view["weeks"]) < 2
    fix = [unknown if one_week else "No product lost sales between the two halves."]
    if worst and worst["change"] < 0:
        fell = f"{worst['name']} fell {-worst['change_pct']:.1f}%"
        if worst["promo_after"] > worst["promo_before"]:
            fix = [f"{fell} despite more promotion. Review the offer before repeating it."]
        elif worst["promo_after"] < worst["promo_before"]:
            fix = [f"{fell} with less promotion. Decide whether to bring the offer back."]
        else:
            fix = [f"{fell}. Check its price, shelf space and stock."]
    lifts = [c for c in view["promo"]["categories"] if c["lift_pct"] is not None and c["lift_pct"] > 0]
    if lifts:
        most = max(lifts, key=lambda c: c["lift_pct"])
        fix.append(f"{most['name']} showed the biggest difference on promotion: {most['lift_pct']:.1f}% more units.")

    grow = [unknown if one_week else "No product gained sales between the two halves."]
    if best and best["change"] > 0:
        grow = [f"{best['name']} grew {best['change_pct']:.1f}%. Make sure stores have enough of it."]
        top_category = max(view["categories"], key=lambda c: c["change"])
        if top_category["change"] > 0 and len(view["categories"]) > 1:
            grow.append(f"{top_category['name']} added {_usd(top_category['change'])}, more than any other category.")
    return [("Cover the stock", stock), ("Fix what fell", fix), ("Back what grew", grow)]


def _actions(prs: Any, layout: Any, view: dict[str, Any], audits: list[dict[str, Any]], claims: int) -> None:
    slide = _add_finding(prs, layout, "What to do next", "Three actions from this review", dark=True)
    _box(slide.shapes, 0, 1.85, SLIDE_W, 0.09, RAIL, "Shelf")
    gap = 0.35
    width = (WIDTH - 2 * gap) / 3
    for i, (heading, sentences) in enumerate(_next_steps(view)):
        x = LEFT + i * (width + gap)
        _box(slide.shapes, x, 2.15, width, 3.4, TAG, f"Price tag: {heading}", radius=0.05)
        lines = [Line(heading, 22, True)] + [Line(s, 15, before=10) for s in sentences]
        _text(slide, x + 0.25, 2.4, width - 0.5, 3.0, lines, heading)
    last = audits[-1]
    checked = (
        f"{last['after_rows']:,} sales rows and ${last['after_dollars']:,.2f} came through both joins unchanged. "
        f"{claims:,} numbers in the written summary were looked up in the data."
    )
    lines = [Line("Why you can trust these numbers", 14, True, WHITE), Line(checked, 14, color=LINE, before=3)]
    _text(slide, LEFT, 6.0, WIDTH, 0.8, lines, "Checks")


def build_deck(
    overview: dict[str, Any], promo_rows: list[dict[str, Any]], audits: list[dict[str, Any]], claims: int
) -> Any:
    """Return the finished deck. `overview` comes from web_report.build_overview."""
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(SLIDE_W), Inches(SLIDE_H)
    prs.core_properties.title = "Retail QBR Builder: Executive Performance Brief"
    prs.core_properties.author = "Retail QBR Builder"
    _set_theme(prs)
    cover, content = _layouts(prs)
    view, period = overview["view"], overview["period"]
    _cover(prs, cover, view, period)
    _summary(prs, content, view, period)
    _shelf(prs, content, view)
    _stock(prs, content, view)
    _promotion(prs, content, view, promo_rows)
    _actions(prs, content, view, audits, claims)
    return prs

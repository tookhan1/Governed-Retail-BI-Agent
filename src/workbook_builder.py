"""Build the five-tab Excel workbook in the same style as the website and the deck.

The first three tabs are formulas over the two data tabs, so any total can be traced and updates
with the data. XlsxWriter also stores each formula's result, so previews show numbers too.
"""

from __future__ import annotations

import io
import re
from typing import Any

import pandas as pd
import xlsxwriter
from xlsxwriter.utility import xl_range, xl_range_abs, xl_rowcol_to_cell

from src.deck_builder import THEME_COLORS

INK, SOFT, FLOOR = (f"#{THEME_COLORS[k]}" for k in ("dk1", "dk2", "lt2"))
UP, TAG, BASE, LINE, RAIL = (f"#{THEME_COLORS[f'accent{i}']}" for i in (1, 3, 4, 5, 6))
DOWN = "#A85A05"  # A little darker than the deck's orange, so small text stays readable.
DOWN_BAR = f"#{THEME_COLORS['accent2']}"

USD, WHOLE, PCT, CENTS = "$#,##0", "#,##0", "0.0%", "$#,##0.00"
SIGNED_USD, SIGNED_PCT = "+$#,##0;-$#,##0;$0", "+0.0%;-0.0%;0.0%"
HALVES = {"before": "First", "middle": "Middle", "after": "Second"}
MEASURES = [
    ("Sales", USD), ("Share of sales", PCT), ("First half", USD), ("Second half", USD), ("Change", SIGNED_USD),
    ("Change %", SIGNED_PCT), ("Units sold", WHOLE), ("Units shipped", WHOLE), ("Sold per 100 shipped", WHOLE),
]  # fmt: skip


class _Book:
    """An XlsxWriter workbook plus a cache of cell formats."""

    def __init__(self) -> None:
        self.buffer = io.BytesIO()
        # Text from a CSV must stay text: never a formula, a link or a number.
        self.file = xlsxwriter.Workbook(
            self.buffer,
            {
                "in_memory": True,
                "strings_to_formulas": False,
                "strings_to_urls": False,
                "strings_to_numbers": False,
            },
        )
        self._formats: dict[tuple[Any, ...], Any] = {}

    def style(self, **props: Any) -> Any:
        key = tuple(sorted(props.items()))
        if key not in self._formats:
            self._formats[key] = self.file.add_format(
                {"font_name": "Arial", "font_size": 10, "font_color": INK, "valign": "vcenter", **props}
            )
        return self._formats[key]

    def header(self, first: bool = False) -> Any:
        return self.style(bold=True, font_color="#FFFFFF", bg_color=INK, text_wrap=True, align="left" if first else "right")

    def cell(self, number: str = "", total: bool = False, text: bool = False) -> Any:
        props: dict[str, Any] = {"align": "left" if text else "right"}
        if number:
            props["num_format"] = number
        if total:
            props.update(bold=True, top=1, top_color=INK)
        else:
            props.update(bottom=1, bottom_color=LINE)
        return self.style(**props)

    def sheet(self, name: str, tab_color: str, widths: list[float]) -> Any:
        sheet = self.file.add_worksheet(name)
        sheet.set_tab_color(tab_color)
        sheet.hide_gridlines(2)
        for i, width in enumerate(widths):
            sheet.set_column(i, i, width)
        sheet.set_landscape()
        sheet.fit_to_pages(1, 0)
        sheet.set_margins(left=0.4, right=0.4, top=0.5, bottom=0.6)
        sheet.set_footer('&L&"Arial"&9Retail QBR Builder. Synthetic data.&R&"Arial"&9Page &P of &N')
        return sheet


def _ratio(part: float, whole: float, scale: float = 1.0) -> float | str:
    return part / whole * scale if whole else "n/a"


def _growth(before: float, after: float) -> float | str:
    return after / before - 1 if before else "n/a"


def _excel_can_tell_apart(names: list[str]) -> bool:
    """Check that SUMIFS would keep these names separate.

    It ignores capitals, reads '007' and '7' as the same number, and treats * ? ~ < > = specially.
    """
    keys = set()
    for name in names:
        if re.search(r"[*?~]|^[<>=]", name):
            return False
        try:
            keys.add(float(name))
        except ValueError:
            keys.add(name.casefold())
    return len(keys) == len(names)


def _title(book: _Book, sheet: Any, last_col: int, title: str, subtitle: str) -> None:
    """Draw the green name band, then the tab's title and one line of context."""
    sheet.set_row(0, 28)
    for col in range(last_col + 1):
        sheet.write_blank(0, col, None, book.style(bg_color=INK))
    sheet.write_string(0, 1, "Retail QBR Builder", book.style(bg_color=INK, font_color="#FFFFFF", bold=True, font_size=12))
    sheet.set_row(2, 28)
    sheet.write_string(2, 1, title, book.style(bold=True, font_size=18))
    sheet.write_string(3, 1, subtitle, book.style(font_color=SOFT, font_size=11))


def _color_changes(book: _Book, sheet: Any, first: int, last: int, col: int) -> None:
    """Colour gains blue and drops orange. The sign says the same without colour."""
    for criteria, color in ((">", UP), ("<", DOWN)):
        cell = xl_rowcol_to_cell(first, col)
        rule = {"type": "formula", "criteria": f"=AND(ISNUMBER({cell}),{cell}{criteria}0)"}
        sheet.conditional_format(first, col, last, col, {**rule, "format": book.file.add_format({"font_color": color})})


def _measures(
    book: _Book, sheet: Any, row: int, col: int, item: dict[str, Any], column: str, key: str, total: str, live: bool
) -> None:
    """Write the nine measures for one retailer, category or product."""
    sales, first, second = f"Sales[{column}],{key}", 'Sales[Half],"First"', 'Sales[Half],"Second"'
    sums = {
        0: (f"=SUMIFS(Sales[Dollar_Sales],{sales})", item["sales"]),
        2: (f"=SUMIFS(Sales[Dollar_Sales],{sales},{first})", item["before"]),
        3: (f"=SUMIFS(Sales[Dollar_Sales],{sales},{second})", item["after"]),
        6: (f"=SUMIFS(Sales[Unit_Sales],{sales})", item["units"]),
        7: (f"=SUMIFS(Shipments[Shipped_Units],Shipments[{column}],{key})", item["ship_units"]),
    }
    for offset, (formula, value) in sums.items():
        style = book.cell(MEASURES[offset][1])
        if live:
            sheet.write_formula(row, col + offset, formula, style, value)
        else:
            sheet.write_number(row, col + offset, value, style)
    at = [xl_rowcol_to_cell(row, col + i) for i in range(9)]
    _derived(book, sheet, row, col, at, item, total, False)


def _derived(
    book: _Book, sheet: Any, row: int, col: int, at: list[str], item: dict[str, Any], total: str, is_total: bool
) -> None:
    """Write the measures that come from other cells in the same row."""
    for offset, formula, value in (
        (1, f'=IF({total}=0,"n/a",{at[0]}/{total})', _ratio(item["sales"], item["all_sales"])),
        (4, f"={at[3]}-{at[2]}", item["after"] - item["before"]),
        (5, f'=IF({at[2]}=0,"n/a",{at[3]}/{at[2]}-1)', _growth(item["before"], item["after"])),
        (8, f'=IF({at[7]}=0,"n/a",{at[6]}/{at[7]}*100)', _ratio(item["units"], item["ship_units"], 100)),
    ):
        sheet.write_formula(row, col + offset, formula, book.cell(MEASURES[offset][1], is_total), value)


def _summary(book: _Book, view: dict[str, Any], period: dict[str, Any], audits: list[dict[str, Any]], claims: int) -> None:
    sheet = book.sheet("Summary", TAG, [2.5, 30, 25, 17, 24, 22, 3, 13, 13, 13, 13, 13])
    totals, half = view["totals"], period["weeks_per_half"]
    span = f"Weeks ending {period['start']} to {period['end']}" if period["weeks"] > 1 else f"Week ending {period['end']}"
    weeks = f"{half} week{'' if half == 1 else 's'}"
    compared = f" Growth compares the last {weeks} with the first {half}." if half else ""
    _title(book, sheet, 11, view["headline"][0], f"{span}.{compared} All data is synthetic.")
    if len(view["headline"]) > 1:
        sheet.write_string(4, 1, view["headline"][1], book.style(font_color=SOFT, font_size=11))

    # Headline figures. The change sits on yellow, like the website's price tags.
    label = book.style(font_color=SOFT)
    first, second = (f'SUMIFS(Sales[Dollar_Sales],Sales[Half],"{h}")' for h in ("First", "Second"))
    was = f"Was ${totals['before']:,.0f}, now ${totals['after']:,.0f}" if half else "Needs two weeks or more"
    per_100 = _ratio(totals["units"], totals["ship_units"], 100)
    stock = "No shipments" if per_100 == "n/a" else f"Store stock is {'shrinking' if per_100 > 100 else 'building'}"
    price = f"${totals['sales'] / totals['units']:,.2f} average price" if totals["units"] else ""
    figures = [
        ("Sales", "=SUM(Sales[Dollar_Sales])", totals["sales"], USD,
         '=IF(D8=0,"",TEXT(B8/D8,"$#,##0.00")&" average price")', price),
        ("Change", f'=IF({first}=0,"n/a",{second}/{first}-1)', _growth(totals["before"], totals["after"]), SIGNED_PCT,
         f'=IF({first}=0,"Needs two weeks or more","Was "&TEXT({first},"$#,##0")&", now "&TEXT({second},"$#,##0"))', was),
        ("Units sold", "=SUM(Sales[Unit_Sales])", totals["units"], WHOLE, "", ""),
        ("Units shipped", "=SUM(Shipments[Shipped_Units])", totals["ship_units"], WHOLE,
         '=TEXT(SUM(Shipments[Shipment_Dollars]),"$#,##0")&" in shipments"', f"${totals['ship_dollars']:,.0f} in shipments"),
        ("Sold per 100 shipped", '=IF(E8=0,"n/a",D8/E8*100)', per_100, WHOLE,
         '=IF(E8=0,"No shipments",IF(F8>100,"Store stock is shrinking","Store stock is building"))', stock),
    ]  # fmt: skip
    sheet.set_row(7, 28)
    for i, (name, formula, value, number, note, note_value) in enumerate(figures, start=1):
        place: dict[str, Any] = {"align": "left", "indent": 0 if i == 1 else 1}
        soft = {**place, "font_color": SOFT}
        if name == "Change":
            place["bg_color"] = TAG
            soft = place
        sheet.write_string(6, i, name, book.style(**soft))
        sheet.write_formula(7, i, formula, book.style(bold=True, font_size=18, num_format=number, **place), value)
        if note:
            sheet.write_formula(8, i, note, book.style(**soft, **{"font_size": 9}), note_value)

    heading = book.style(bold=True, font_size=13)
    row = 10
    sheet.write_string(row, 1, "What to look at first", heading)
    marks = {"up": UP, "down": DOWN_BAR, "stock": RAIL}
    for insight in view["insights"]:
        row += 1
        sheet.write_blank(row, 0, None, book.style(bg_color=marks[insight["kind"]]))
        sheet.write_string(row, 1, insight["title"], book.style(bold=True))
        row += 1
        sheet.set_row(row, 30)
        sheet.merge_range(row, 1, row, 5, "", book.style(text_wrap=True, valign="top", font_color=SOFT))
        sheet.write_string(row, 1, insight["text"], book.style(text_wrap=True, valign="top", font_color=SOFT))

    row += 2
    sheet.write_string(row, 1, "Sales by week", heading)
    row += 1
    for i, name in enumerate(("Week ending", "Half", "Sales", "Units sold", "Units shipped"), start=1):
        sheet.write_string(row, i, name, book.header(i < 3))
    start = row + 1
    for week in view["weeks"]:
        row += 1
        key = f"$B{row + 1}"
        sheet.write_datetime(row, 1, pd.Timestamp(week["week"]).to_pydatetime(), book.cell("mmm d, yyyy", text=True))
        sheet.write_string(row, 2, HALVES[week["half"]] if half else "Only week", book.cell(text=True))
        for i, (formula, value, number) in enumerate((
            (f"=SUMIFS(Sales[Dollar_Sales],Sales[Week_Ending],{key})", week["sales"], USD),
            (f"=SUMIFS(Sales[Unit_Sales],Sales[Week_Ending],{key})", week["units"], WHOLE),
            (f"=SUMIFS(Shipments[Shipped_Units],Shipments[Week_Ending],{key})", week["ship_units"], WHOLE),
        ), start=3):  # fmt: skip
            sheet.write_formula(row, i, formula, book.cell(number), value)

    chart = book.file.add_chart({"type": "column"})
    shades = {"before": BASE, "middle": LINE, "after": INK}
    chart.add_series({
        "name": "Sales",
        "categories": f"=Summary!{xl_range_abs(start, 1, row, 1)}",
        "values": f"=Summary!{xl_range_abs(start, 3, row, 3)}",
        "points": [{"fill": {"color": shades[w["half"]] if half else INK}} for w in view["weeks"]],
        "gap": 45,
        **({"data_labels": {"value": True, "num_format": '[>=1000000]$0.00,,"M";[>=1000]$0,"K";$0', "font": {"name": "Arial", "size": 9, "color": INK}}} if len(view["weeks"]) <= 8 else {}),
    })  # fmt: skip
    note = "Sales by week" + (". Grey is the first half, dark is the second" if half else "")
    _style_chart(chart, note, "mmm d")
    chart.set_size({"width": 500, "height": 300})
    sheet.insert_chart(6, 7, chart, {"description": note, "object_position": 2})

    row += 2
    sheet.write_string(row, 1, "Why you can trust these numbers", heading)
    row += 1
    for i, name in enumerate(("Check", "Passed the audit", "In this workbook", "Difference"), start=1):
        sheet.write_string(row, i, name, book.header(i == 1))
    last = audits[-1]
    for name, audited, formula, number in (
        ("Sales rows", last["after_rows"], "=ROWS(Sales[Dollar_Sales])", WHOLE),
        ("Sales", last["after_dollars"], "=SUM(Sales[Dollar_Sales])", CENTS),
        ("Units shipped", totals["ship_units"], "=SUM(Shipments[Shipped_Units])", WHOLE),
    ):
        row += 1
        sheet.write_string(row, 1, name, book.cell(text=True))
        sheet.write_number(row, 2, audited, book.cell(number))
        sheet.write_formula(row, 3, formula, book.cell(number), audited)
        sheet.write_formula(row, 4, f"=ROUND(D{row + 1}-C{row + 1},2)", book.cell(number), 0)
    for line in (
        f"{claims:,} numbers in the written summary were looked up in the data.",
        "The totals are formulas over the two data tabs, so they update if the data does. The written findings don't.",
    ):
        row += 1
        sheet.write_string(row, 1, line, label)


def _style_chart(chart: Any, title: str, category_format: str = "") -> None:
    font = {"name": "Arial", "size": 9, "color": SOFT, "bold": False}
    chart.set_title({"name": title, "name_font": {"name": "Arial", "size": 11, "color": INK, "bold": True}, "overlay": False, "layout": {"x": 0.02, "y": 0.03}})
    category = {"num_font": font, "line": {"color": RAIL}, "major_tick_mark": "none"}
    if category_format:
        category.update(num_format=category_format, text_axis=True)
    chart.set_x_axis(category)
    chart.set_y_axis({"visible": False, "major_gridlines": {"visible": False}, "min": 0})
    chart.set_legend({"none": True})
    chart.set_chartarea({"border": {"none": True}, "fill": {"color": "#FFFFFF"}})


def _scorecard(book: _Book, view: dict[str, Any], pos: pd.DataFrame) -> None:
    sheet = book.sheet("Scorecard", INK, [2.5, 32, *[14] * 9])
    _title(book, sheet, 10, "Scorecard", "By retailer, by category, and with and without promotion. Every figure is a formula over the data tabs.")
    heading, row = book.style(bold=True, font_size=13), 5
    ranges = {}
    for word, column, items in (("retailer", "Retailer", view["retailers"]), ("category", "Category", view["categories"])):
        sheet.write_string(row, 1, f"By {word}", heading)
        row += 1
        sheet.set_row(row, 30)
        for i, name in enumerate([word.capitalize(), *(m for m, _ in MEASURES)], start=1):
            sheet.write_string(row, i, name, book.header(i == 1))
        first, last = row + 1, row + len(items)
        ranges[word] = (first, last)
        total_cell, live = f"$C${last + 2}", _excel_can_tell_apart([i["name"] for i in items])
        all_sales = view["totals"]["sales"]
        for item in items:
            row += 1
            sheet.write_string(row, 1, item["name"], book.cell(text=True))
            _measures(book, sheet, row, 2, {**item, "all_sales": all_sales}, column, f"$B{row + 1}", total_cell, live)
        row += 1
        sheet.write_string(row, 1, "Total", book.cell(total=True, text=True))
        for offset, key in ((0, "sales"), (2, "before"), (3, "after"), (6, "units"), (7, "ship_units")):
            formula = f"=SUM({xl_range(first, 2 + offset, last, 2 + offset)})"
            sheet.write_formula(row, 2 + offset, formula, book.cell(MEASURES[offset][1], True), view["totals"][key])
        at = [xl_rowcol_to_cell(row, 2 + i) for i in range(9)]
        _derived(book, sheet, row, 2, at, {**view["totals"], "all_sales": all_sales}, total_cell, True)
        for col in (6, 7):
            _color_changes(book, sheet, first, row, col)
        row += 2

    row = _promotion(book, sheet, view, pos, row, heading)
    for i, (word, (first, last)) in enumerate(ranges.items()):
        shown = min(last, first + 7)
        chart = book.file.add_chart({"type": "bar"})
        for col, color in ((9, BASE), (8, INK)):
            chart.add_series({
                "name": ["Scorecard", first - 1, col],
                "categories": f"=Scorecard!{xl_range_abs(first, 1, shown, 1)}",
                "values": f"=Scorecard!{xl_range_abs(first, col, shown, col)}",
                "fill": {"color": color}, "gap": 50, "overlap": -5,
                "data_labels": {"value": True, "num_format": WHOLE, "font": {"name": "Arial", "size": 9, "color": INK}},
            })  # fmt: skip
        top = f", top {shown - first + 1}" if shown < last else ""
        _style_chart(chart, f"Units shipped and sold by {word}{top}")
        chart.set_x_axis({"visible": False, "major_gridlines": {"visible": False}, "min": 0})
        chart.set_y_axis({"reverse": True, "num_font": {"name": "Arial", "size": 9, "color": SOFT}, "line": {"color": RAIL}, "major_tick_mark": "none", "major_gridlines": {"visible": False}})
        chart.set_legend({"position": "bottom", "font": {"name": "Arial", "size": 9, "color": SOFT}})
        chart.set_size({"width": 560, "height": 130 + 44 * (shown - first + 1)})
        sheet.insert_chart(row, 1 if i == 0 else 6, chart, {"description": f"Units shipped and sold by {word}", "object_position": 2})


def _promotion(book: _Book, sheet: Any, view: dict[str, Any], pos: pd.DataFrame, row: int, heading: Any) -> int:
    """Compare average units and price with and without promotion."""
    sheet.write_string(row, 1, "With and without promotion", heading)
    row += 1
    sheet.write_string(row, 1, "Average units per market-week: one product, in one region of a retailer, for one week. "
                       "A difference doesn't prove promotion caused it.", book.style(font_color=SOFT))  # fmt: skip
    row += 1
    sheet.set_row(row, 30)
    names = ("Category", "Units, not promoted", "Units, promoted", "Difference", "Price, not promoted", "Price, promoted", "Difference")
    for i, name in enumerate(names, start=1):
        sheet.write_string(row, i, name, book.header(i == 1))
    first = row + 1
    live = _excel_can_tell_apart([c["name"] for c in view["categories"]])
    for name in [*(c["name"] for c in view["categories"]), "All categories"]:
        row += 1
        overall = name == "All categories"
        part = pos if overall else pos[pos["Category"] == name]
        match = "" if overall else f"Sales[Category],$B{row + 1},"
        sheet.write_string(row, 1, name, book.cell(total=overall, text=True))
        shown: list[float | str] = []
        for flag in "NY":
            rows = part[part["Promo_Flag"] == flag]
            units, dollars = float(rows["Unit_Sales"].sum()), float(rows["Dollar_Sales"].sum())
            average = float(rows["Unit_Sales"].mean()) if rows["Unit_Sales"].notna().any() else "n/a"
            shown += [average, dollars / units if units else "n/a"]
        off_units, off_price, on_units, on_price = shown
        for col, flag, value, price in ((2, "N", off_units, False), (3, "Y", on_units, False), (5, "N", off_price, True), (6, "Y", on_price, True)):
            where = f'{match}Sales[Promo_Flag],"{flag}"'
            formula = f'=IFERROR(AVERAGEIFS(Sales[Unit_Sales],{where}),"n/a")'
            if price:
                formula = f'=IFERROR(SUMIFS(Sales[Dollar_Sales],{where})/SUMIFS(Sales[Unit_Sales],{where}),"n/a")'
            style = book.cell(CENTS if price else WHOLE, overall)
            if live or overall:
                sheet.write_formula(row, col, formula, style, value)
            else:
                sheet.write(row, col, value, style)
        for col, off, on in ((4, off_units, on_units), (7, off_price, on_price)):
            a, b = xl_rowcol_to_cell(row, col - 2), xl_rowcol_to_cell(row, col - 1)
            known = isinstance(off, float) and isinstance(on, float) and off
            sheet.write_formula(row, col, f'=IFERROR({b}/{a}-1,"n/a")', book.cell(SIGNED_PCT, overall), on / off - 1 if known else "n/a")
    _color_changes(book, sheet, first, row, 4)
    return row + 2


def _products(book: _Book, view: dict[str, Any]) -> None:
    sheet = book.sheet("Products", INK, [2.5, 13, 48, 23, 13, 13, 13, 13, 26, *[13] * 4])
    products = view["products"]
    _title(book, sheet, 12, "Products", "Filter or sort any column. The totals above the table follow the filter.")
    top, first, last = 6, 7, 6 + len(products)
    sheet.set_row(top, 30)
    for i, name in enumerate(["Product ID", "Product", "Category", *(m for m, _ in MEASURES)], start=1):
        sheet.write_string(top, i, name, book.header(i < 4))
    totals = view["totals"]
    sheet.write_string(5, 1, "Total shown", book.style(bold=True))
    bold = {"bold": True, "align": "right"}
    for offset, key in ((0, "sales"), (2, "before"), (3, "after"), (4, "change"), (6, "units"), (7, "ship_units")):
        formula = f"=SUBTOTAL(109,{xl_range(first, 4 + offset, last, 4 + offset)})"
        sheet.write_formula(5, 4 + offset, formula, book.style(num_format=MEASURES[offset][1], **bold), totals[key])
    live = _excel_can_tell_apart([p["sku"] for p in products])
    for row, product in enumerate(products, start=first):
        for col, key in ((1, "sku"), (2, "name"), (3, "category")):
            sheet.write_string(row, col, product[key], book.cell(text=True))
        item = {**product, "all_sales": totals["sales"]}
        _measures(book, sheet, row, 4, item, "SKU_ID", f"$B{row + 1}", "SUM(Sales[Dollar_Sales])", live)
    # Bars in the Change column echo the website's shelf: blue to the right for gains, orange to the left.
    sheet.conditional_format(first, 8, last, 8, {
        "type": "data_bar", "data_bar_2010": True, "bar_solid": True, "bar_color": "#A9CBE4",
        "bar_negative_color": "#F0C08F", "bar_no_border": True, "bar_axis_position": "middle", "bar_axis_color": RAIL,
    })  # fmt: skip
    _color_changes(book, sheet, first, last, 9)
    sheet.autofilter(top, 1, last, 12)
    sheet.freeze_panes(first, 3)
    sheet.repeat_rows(top)
    sheet.ignore_errors({"number_stored_as_text": xl_range(first, 1, last, 1)})


def _data(book: _Book, name: str, table: str, frame: pd.DataFrame, columns: dict[str, tuple[float, str]]) -> None:
    """Write a data tab as a named Excel table, ready for PivotTables."""
    sheet = book.sheet(name, BASE, [width for width, _ in columns.values()])
    frame = frame[list(columns)]
    for col, (_, number) in enumerate(columns.values()):
        style = book.style(num_format=number) if number else book.style()
        for row, value in enumerate(frame.iloc[:, col].tolist(), start=1):
            if pd.isna(value):
                sheet.write_blank(row, col, None, style)
            elif number == "yyyy-mm-dd":
                sheet.write_datetime(row, col, pd.Timestamp(value).to_pydatetime(), style)
            elif number in ("", "@"):
                sheet.write_string(row, col, str(value), style)
            else:
                sheet.write_number(row, col, float(value), style)
    last_row, last_col = len(frame), len(columns) - 1
    header = book.style(bold=True, font_color="#FFFFFF", bg_color=INK)
    names = [{"header": c, "header_format": header} for c in columns]
    sheet.add_table(0, 0, last_row, last_col, {"name": table, "columns": names, "style": "Table Style Light 1"})
    sheet.freeze_panes(1, 0)
    sheet.repeat_rows(0)
    sheet.ignore_errors({"number_stored_as_text": xl_range(1, 0, last_row, last_col)})


def build_workbook(
    overview: dict[str, Any], pos: pd.DataFrame, ship: pd.DataFrame, audits: list[dict[str, Any]], claims: int
) -> bytes:
    """Return the finished workbook. `overview`, `pos` and `ship` come from web_report."""
    book = _Book()
    book.file.set_properties({"title": "Retail QBR Builder: workbook", "author": "Retail QBR Builder"})
    view = overview["view"]
    _summary(book, view, overview["period"], audits, claims)
    _scorecard(book, view, pos)
    _products(book, view)

    sales = pos.assign(Half=pos["half"].map(HALVES)).sort_values(["Week_Ending", "Retailer", "Region", "SKU_ID"])
    day, text, upc = (13, "yyyy-mm-dd"), (15, ""), (15, "@")
    _data(book, "Sales data", "Sales", sales, {
        "Week_Ending": day, "Half": (9, ""), "Retailer": text, "Region": (12, ""), "SKU_ID": (12, ""), "UPC": upc,
        "Product_Description": (46, ""), "Category": (22, ""), "Brand": (16, ""), "Promo_Flag": (13, ""),
        "Dollar_Sales": (14, CENTS), "Unit_Sales": (12, WHOLE), "TDPs": (9, "0.0"), "Base_Price": (12, CENTS),
    })  # fmt: skip
    # Shipments are one row per week, retailer and product, so they get their own tab. Beside the
    # sales rows they would repeat for every region and add up to far too much.
    _data(book, "Shipment data", "Shipments", ship.sort_values(["Week_Ending", "Retailer", "SKU_ID"]), {
        "Week_Ending": day, "Retailer": text, "Retailer_Abbrev": (17, ""), "SKU_ID": (12, ""), "UPC": upc,
        "Product_Description": (46, ""), "Category": (22, ""), "Brand": (16, ""),
        "Shipped_Cases": (15, WHOLE), "Shipped_Units": (15, WHOLE), "Shipment_Dollars": (18, CENTS),
    })  # fmt: skip
    book.file.close()
    return book.buffer.getvalue()

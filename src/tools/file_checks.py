"""Plain-English checks on the three input CSVs, run before any join or report."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pandas as pd

from src.tools.data_tools import REQUIRED_SCHEMAS, match_retailer_codes

POS = "pos_weekly_sales.csv"
MASTER = "product_master.csv"
SHIP = "client_shipments.csv"

KEY_COLUMNS = {
    POS: ["Week_Ending", "Retailer", "Region", "SKU_ID", "UPC"],
    MASTER: ["SKU_ID", "UPC", "Product_Description", "Category"],
    SHIP: ["Week_Ending", "Retailer_Abbrev", "SKU_ID", "UPC"],
}
NUMBER_COLUMNS = {
    POS: ["Dollar_Sales", "Unit_Sales", "TDPs"],
    MASTER: ["Base_Price"],
    SHIP: ["Shipped_Cases", "Shipped_Units", "Shipment_Dollars"],
}


@dataclass
class FileCheck:
    """One finding: 'ok', 'warning' (the user decides) or 'blocker' (the run must stop)."""

    level: str
    file: str
    title: str
    detail: str = ""

    def __str__(self) -> str:
        return f"{self.file}: {self.title}" + (f". {self.detail}" if self.detail else "")


def _sample(values: Any, limit: int = 5) -> str:
    """List a few distinct values, e.g. 'A, B, C and 4 more'."""
    items = sorted({str(v) for v in values})
    extra = len(items) - limit
    return ", ".join(items[:limit]) + (f" and {extra} more" if extra > 0 else "")


def _count(number: int, singular: str, plural: str) -> str:
    """Pair a count with the right wording, e.g. '1 row' or '2 rows'."""
    return f"{number:,} {singular if number == 1 else plural}"


def _load(raw_dir: Path, name: str) -> tuple[pd.DataFrame | None, FileCheck | None]:
    """Read one CSV entirely as text, or explain why it can't be used."""
    path = raw_dir / name
    if not path.exists():
        return None, FileCheck("blocker", name, "File is missing", "Add this file and try again.")
    try:
        df = pd.read_csv(path, dtype=str)
    except (pd.errors.EmptyDataError, pd.errors.ParserError, UnicodeDecodeError):
        return None, FileCheck(
            "blocker",
            name,
            "File can't be read",
            "It is empty or not a plain CSV. In Excel, use Save As and choose CSV UTF-8.",
        )
    missing = [c for c in REQUIRED_SCHEMAS[name] if c not in df.columns]
    if missing:
        return None, FileCheck(
            "blocker",
            name,
            f"Missing required column(s): {', '.join(missing)}",
            f"Found column(s): {', '.join(map(str, df.columns))}. "
            "Check the headers, and that each file is in the right slot.",
        )
    if df.empty:
        return None, FileCheck("blocker", name, "File has no data rows")
    return df, None


def _check_values(name: str, df: pd.DataFrame, upc_len: int) -> list[FileCheck]:
    """Check blanks, numbers, dates and UPCs within one file."""
    found: list[FileCheck] = []

    for col in KEY_COLUMNS[name]:
        blanks = int((df[col].fillna("").str.strip() == "").sum())
        if blanks:
            found.append(
                FileCheck("blocker", name, _count(blanks, f"blank value in {col}", f"blank values in {col}"), "Fill these in first.")
            )

    for col in NUMBER_COLUMNS[name]:
        blank = df[col].fillna("").str.strip() == ""
        bad = df.loc[~blank & pd.to_numeric(df[col], errors="coerce").isna(), col]
        if len(bad):
            found.append(
                FileCheck(
                    "blocker",
                    name,
                    _count(
                        len(bad),
                        f"value in {col} is not a plain number",
                        f"values in {col} are not plain numbers",
                    ),
                    f"For example: {_sample(bad, 3)}. Remove $ signs, commas and text.",
                )
            )
        if blank.any():
            found.append(
                FileCheck(
                    "warning",
                    name,
                    _count(int(blank.sum()), f"blank value in {col}", f"blank values in {col}"),
                    "Blanks add nothing to the totals, so results may be too low.",
                )
            )

    if "Week_Ending" in df.columns:
        weeks = df["Week_Ending"].dropna()
        shaped = weeks.str.fullmatch(r"\d{4}-\d{2}-\d{2}")
        bad = weeks[~shaped | pd.to_datetime(weeks, format="%Y-%m-%d", errors="coerce").isna()]
        if len(bad):
            found.append(
                FileCheck(
                    "blocker",
                    name,
                    _count(
                        len(bad),
                        "date in Week_Ending is in the wrong format",
                        "dates in Week_Ending are in the wrong format",
                    ),
                    f"For example: {_sample(bad, 3)}. Dates must look like 2026-11-07.",
                )
            )

    upcs = df["UPC"].dropna().str.strip()
    bad_upcs = upcs[~upcs.str.fullmatch(rf"\d{{1,{upc_len}}}")]
    if len(bad_upcs):
        found.append(
            FileCheck(
                "blocker",
                name,
                _count(len(bad_upcs), "UPC value is not valid", "UPC values are not valid"),
                f"For example: {_sample(bad_upcs, 3)}. Format the UPC column as Text in Excel, "
                "then paste the original codes back in.",
            )
        )
    short = upcs[upcs.str.fullmatch(rf"\d{{1,{upc_len - 1}}}")]
    if len(short) and name == POS:
        found.append(
            FileCheck(
                "blocker",
                name,
                _count(
                    len(short),
                    f"UPC value is shorter than {upc_len} digits",
                    f"UPC values are shorter than {upc_len} digits",
                ),
                "Excel probably dropped the leading zeros. Format the UPC column as Text.",
            )
        )
    elif len(short):
        found.append(
            FileCheck(
                "ok",
                name,
                _count(
                    len(short),
                    "UPC will get its leading zeros back",
                    "UPCs will get their leading zeros back",
                ),
            )
        )
    return found


def _check_repeats(frames: dict[str, pd.DataFrame], codes: dict[str, str]) -> list[FileCheck]:
    """Find rows that would be counted twice."""
    found: list[FileCheck] = []

    pos = frames[POS]
    repeated = pos.duplicated(subset=["Week_Ending", "Retailer", "Region", "SKU_ID"])
    if repeated.any():
        dollars = pd.to_numeric(pos.loc[repeated, "Dollar_Sales"], errors="coerce").sum()
        found.append(
            FileCheck(
                "warning",
                POS,
                _count(int(repeated.sum()), "repeated sales row", "repeated sales rows"),
                f"Same week, retailer, region and product. If they are mistakes, "
                f"sales are overstated by ${dollars:,.2f}.",
            )
        )

    master = frames[MASTER]
    repeated = master.duplicated(subset=["SKU_ID"])
    if repeated.any():
        details = ["SKU_ID", "Product_Description", "Category", "Brand"]
        distinct = master[details].drop_duplicates()
        conflicts = distinct.loc[distinct["SKU_ID"].duplicated(), "SKU_ID"]
        if len(conflicts):
            found.append(
                FileCheck(
                    "warning",
                    MASTER,
                    f"Products listed twice with different details: {_sample(conflicts)}",
                    "Only the first row for each product is used.",
                )
            )
        else:
            found.append(
                FileCheck(
                    "ok",
                    MASTER,
                    _count(
                        int(repeated.sum()),
                        "repeated product row will be removed",
                        "repeated product rows will be removed",
                    ),
                )
            )

    ship = frames[SHIP].assign(_retailer=_retailer_names(frames[SHIP], codes))
    repeated = ship.duplicated(subset=["Week_Ending", "_retailer", "SKU_ID"])
    if repeated.any():
        found.append(
            FileCheck(
                "blocker",
                SHIP,
                _count(int(repeated.sum()), "repeated shipment row", "repeated shipment rows"),
                "Each week, retailer and product can appear only once. "
                "Remove the repeats or add them together.",
            )
        )
    return found


def _retailer_names(ship: pd.DataFrame, codes: dict[str, str]) -> pd.Series:
    """Translate shipment codes such as WMT into the retailer names used in the sales file."""
    return ship["Retailer_Abbrev"].str.strip().str.upper().map(codes)


def _check_across_files(
    frames: dict[str, pd.DataFrame], codes: dict[str, str], new_codes: dict[str, str]
) -> list[FileCheck]:
    """Check that products, retailers and weeks line up between the files."""
    found: list[FileCheck] = []
    pos, master, ship = frames[POS], frames[MASTER], frames[SHIP]

    for name, df in ((POS, pos), (SHIP, ship)):
        unknown = set(df["SKU_ID"]) - set(master["SKU_ID"])
        if unknown:
            found.append(
                FileCheck(
                    "blocker",
                    name,
                    f"Products not in the product file: {_sample(unknown)}",
                    f"Add them to {MASTER} so they have a name and category.",
                )
            )

    pos_retailers = set(pos["Retailer"].str.strip())
    for code, retailer in new_codes.items():
        if retailer not in pos_retailers:
            found.append(
                FileCheck(
                    "warning",
                    SHIP,
                    f"Unknown retailer code {code}",
                    f"It doesn't match any retailer in the sales file, so it will be listed as '{retailer}'.",
                )
            )
        elif code == retailer.upper():
            found.append(FileCheck("ok", SHIP, f"New retailer recognised: {retailer}"))
        else:
            found.append(
                FileCheck(
                    "warning",
                    SHIP,
                    f"New retailer code {code} was matched to {retailer}",
                    "This is a best guess from the letters. Check it is right.",
                )
            )

    ship_retailers = set(_retailer_names(ship, codes).dropna())
    no_shipments = pos_retailers - ship_retailers
    if no_shipments:
        found.append(
            FileCheck(
                "warning",
                SHIP,
                f"No shipments for {_sample(no_shipments)}",
                "Their sell-through will show as 0%.",
            )
        )
    no_sales = ship_retailers - pos_retailers - set(new_codes.values())
    if no_sales:
        found.append(
            FileCheck("warning", POS, f"No sales for {_sample(no_sales)}", "Only shipments were found.")
        )

    pos_weeks, ship_weeks = set(pos["Week_Ending"]), set(ship["Week_Ending"])
    if pos_weeks != ship_weeks:
        found.append(
            FileCheck(
                "warning",
                SHIP,
                "Sales and shipments cover different weeks",
                f"Weeks in only one file: {_sample(pos_weeks ^ ship_weeks)}.",
            )
        )
    if len(pos_weeks) == 1:
        found.append(
            FileCheck(
                "warning",
                POS,
                "Sales cover only one week",
                "Growth compares earlier weeks with later ones, so it won't mean anything.",
            )
        )

    if len(pos_weeks) > 1 and len(pos_weeks) % 2:
        middle = sorted(pos_weeks)[len(pos_weeks) // 2]
        found.append(
            FileCheck(
                "ok",
                POS,
                f"Growth leaves out the middle week ({middle})",
                f"{len(pos_weeks)} weeks can't be split evenly, so this keeps both halves the same length.",
            )
        )

    odd_flags = pos.loc[~pos["Promo_Flag"].isin(["Y", "N"]), "Promo_Flag"].fillna("(blank)")
    if len(odd_flags):
        found.append(
            FileCheck(
                "warning",
                POS,
                _count(
                    len(odd_flags), "Promo_Flag value is not Y or N", "Promo_Flag values are not Y or N"
                ),
                f"Found: {_sample(odd_flags)}. They are left out of the promo lift.",
            )
        )
    return found


def run_file_checks(raw_dir: Path, rules: dict[str, Any]) -> list[FileCheck]:
    """Check the three CSVs in `raw_dir` without changing them."""
    checks: list[FileCheck] = []
    frames: dict[str, pd.DataFrame] = {}
    for name in REQUIRED_SCHEMAS:
        df, problem = _load(raw_dir, name)
        if problem:
            checks.append(problem)
        elif df is not None:
            frames[name] = df
            checks.append(FileCheck("ok", name, f"{len(df):,} rows, all required columns found"))
    if len(frames) < len(REQUIRED_SCHEMAS):
        return checks

    upc_len = int(rules.get("expected_upc_length", 12))
    for name, df in frames.items():
        checks.extend(_check_values(name, df, upc_len))
    if any(c.level == "blocker" for c in checks):
        return checks

    known = rules.get("retailer_abbrev_map", {})
    new_codes = match_retailer_codes(
        pos_retailers=sorted(frames[POS]["Retailer"].str.strip().unique()),
        shipment_abbrevs=sorted(frames[SHIP]["Retailer_Abbrev"].str.strip().str.upper().unique()),
        retailer_map=known,
    )
    codes = {**known, **new_codes}
    checks.extend(_check_repeats(frames, codes))
    checks.extend(_check_across_files(frames, codes, new_codes))
    return checks

"""Deterministic Python + DuckDB SQL tools for CPG retail data governance.

All raw inputs in raw_data/ are treated as immutable. All 12-digit UPCs are
read, stored, and queried strictly as text strings (VARCHAR in DuckDB).
"""

from __future__ import annotations

import json
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any

import duckdb
import pandas as pd


class SchemaContractError(ValueError):
    """Raised when an incoming CSV fails required column schema validation."""


class JoinAuditError(RuntimeError):
    """Raised when a SQL or DataFrame join violates row or dollar invariants."""


REQUIRED_SCHEMAS: dict[str, list[str]] = {
    "pos_weekly_sales.csv": [
        "Week_Ending",
        "Retailer",
        "Region",
        "SKU_ID",
        "UPC",
        "Dollar_Sales",
        "Unit_Sales",
        "TDPs",
        "Promo_Flag",
    ],
    "product_master.csv": [
        "SKU_ID",
        "UPC",
        "Product_Description",
        "Category",
        "Brand",
        "Base_Price",
    ],
    "client_shipments.csv": [
        "Week_Ending",
        "Retailer_Abbrev",
        "SKU_ID",
        "UPC",
        "Shipped_Cases",
        "Shipped_Units",
        "Shipment_Dollars",
    ],
}


@dataclass
class JoinAuditRecord:
    """Exact pre- and post-join audit metrics required by AGENTS.md."""

    step: str
    join_keys: list[str]
    before_left_rows: int
    before_left_dollars: float
    before_right_rows: int
    right_duplicate_keys: int
    before_right_dollars: float | None
    after_rows: int
    after_dollars: float
    row_delta: int
    dollar_delta: float
    status: str


def load_governance_rules(config_path: Path) -> dict[str, Any]:
    """Load externalized retailer mappings and UPC governance thresholds."""
    return json.loads(config_path.read_text(encoding="utf-8"))


def save_governance_rules(config_path: Path, rules: dict[str, Any]) -> None:
    """Persist updated retailer mappings cleanly to configs/retailer_rules.json."""
    config_path.parent.mkdir(parents=True, exist_ok=True)
    config_path.write_text(json.dumps(rules, indent=2) + "\n", encoding="utf-8")


def validate_raw_schemas(raw_dir: Path) -> dict[str, list[str]]:
    """Validate that all required CSVs and columns exist before any profiling or joins."""
    found_schemas: dict[str, list[str]] = {}
    for filename, required_cols in REQUIRED_SCHEMAS.items():
        file_path = raw_dir / filename
        if not file_path.exists():
            raise SchemaContractError(
                f"Data Contract Error: Required file '{filename}' was not found in '{raw_dir}'. "
                f"Expected columns: {required_cols}"
            )

        cols = pd.read_csv(file_path, nrows=0).columns.tolist()
        missing = [c for c in required_cols if c not in cols]
        if missing:
            raise SchemaContractError(
                f"Data Contract Error in '{filename}': Missing required column(s) {missing}. "
                f"Found column(s): {cols}. Please check your CSV headers before re-running."
            )
        found_schemas[filename] = cols
    return found_schemas


def _is_subsequence(short: str, full: str) -> bool:
    """Return True if all characters of `short` appear in order within `full`."""
    it = iter(full)
    return all(ch in it for ch in short)


def match_retailer_codes(
    pos_retailers: list[str],
    shipment_abbrevs: list[str],
    retailer_map: dict[str, str],
) -> dict[str, str]:
    """Return canonical names for shipment codes missing from `retailer_map`, without saving."""
    retailer_map = dict(retailer_map)
    existing_targets = set(retailer_map.values())
    pos_lookup = {r.strip().upper(): r.strip() for r in pos_retailers}
    unmapped_pos = [r.strip() for r in pos_retailers if r.strip() not in existing_targets]

    newly_registered: dict[str, str] = {}
    for raw_code in shipment_abbrevs:
        norm = raw_code.strip().upper()
        if not norm or norm in retailer_map:
            continue

        canonical: str | None = None
        if norm in pos_lookup:
            canonical = pos_lookup[norm]
        else:
            candidates = [
                r
                for r in unmapped_pos
                if r.upper().startswith(norm[0]) and _is_subsequence(norm, r.upper())
            ]
            if len(candidates) == 1:
                canonical = candidates[0]
            elif len(unmapped_pos) == 1:
                canonical = unmapped_pos[0]
            else:
                canonical = norm.title()

        retailer_map[norm] = canonical
        newly_registered[norm] = canonical
        if canonical in unmapped_pos:
            unmapped_pos.remove(canonical)
    return newly_registered


def detect_and_register_retailers(
    pos_retailers: list[str],
    shipment_abbrevs: list[str],
    rules: dict[str, Any],
    config_path: Path,
) -> tuple[dict[str, Any], dict[str, str]]:
    """Detect unmapped retailer codes/names and register canonical mappings automatically."""
    known = dict(rules.get("retailer_abbrev_map", {}))
    newly_registered = match_retailer_codes(pos_retailers, shipment_abbrevs, known)
    updated_rules = dict(rules)
    updated_rules["retailer_abbrev_map"] = {**known, **newly_registered}
    if newly_registered:
        save_governance_rules(config_path, updated_rules)

    return updated_rules, newly_registered


def profile_raw_tables(raw_dir: Path, expected_upc_len: int = 12) -> dict[str, Any]:
    """Return metadata-only schema and anomaly statistics without exposing raw rows."""
    pos = pd.read_csv(
        raw_dir / "pos_weekly_sales.csv",
        dtype={"SKU_ID": str, "UPC": str, "Retailer": str, "Promo_Flag": str},
    )
    pm = pd.read_csv(raw_dir / "product_master.csv", dtype={"SKU_ID": str, "UPC": str})
    ship = pd.read_csv(
        raw_dir / "client_shipments.csv",
        dtype={"SKU_ID": str, "UPC": str, "Retailer_Abbrev": str},
    )

    pm_dup_skus = pm.loc[pm.duplicated(subset=["SKU_ID"], keep=False), "SKU_ID"].unique().tolist()
    pm_short_upc_skus = pm.loc[pm["UPC"].str.strip().str.len() < expected_upc_len, "SKU_ID"].tolist()
    ship_short_upc_rows = int((ship["UPC"].str.strip().str.len() < expected_upc_len).sum())

    return {
        "pos_weekly_sales": {
            "rows": int(len(pos)),
            "columns": pos.columns.tolist(),
            "total_dollar_sales": round(float(pos["Dollar_Sales"].sum()), 2),
            "retailers": sorted(pos["Retailer"].dropna().str.strip().unique().tolist()),
            "weeks": sorted(pos["Week_Ending"].dropna().unique().tolist()),
            "short_upc_rows": int((pos["UPC"].str.strip().str.len() < expected_upc_len).sum()),
        },
        "product_master": {
            "rows": int(len(pm)),
            "columns": pm.columns.tolist(),
            "unique_sku_ids": int(pm["SKU_ID"].nunique()),
            "duplicate_sku_ids": pm_dup_skus,
            "duplicate_row_count": int(pm.duplicated(subset=["SKU_ID"], keep="first").sum()),
            "short_upc_count": len(pm_short_upc_skus),
            "short_upc_skus": pm_short_upc_skus,
        },
        "client_shipments": {
            "rows": int(len(ship)),
            "columns": ship.columns.tolist(),
            "total_shipment_dollars": round(float(ship["Shipment_Dollars"].sum()), 2),
            "distinct_retailer_abbrevs": sorted(
                ship["Retailer_Abbrev"].dropna().str.strip().str.upper().unique().tolist()
            ),
            "short_upc_rows": ship_short_upc_rows,
        },
    }


def clean_product_master(
    raw_path: Path,
    clean_path: Path,
    expected_upc_len: int = 12,
    deduplicate: bool = True,
) -> dict[str, Any]:
    """Zero-pad UPCs to 12-digit text strings and optionally drop duplicate SKU_IDs."""
    df = pd.read_csv(raw_path, dtype={"SKU_ID": str, "UPC": str})
    raw_rows = len(df)

    short_mask = df["UPC"].str.strip().str.len() < expected_upc_len
    padded_skus = df.loc[short_mask, "SKU_ID"].tolist()
    df["UPC"] = df["UPC"].str.strip().str.zfill(expected_upc_len)
    assert (df["UPC"].str.len() == expected_upc_len).all(), "All UPCs must be 12-digit strings."

    dup_mask = df.duplicated(subset=["SKU_ID"], keep="first")
    dropped_skus = df.loc[dup_mask, "SKU_ID"].tolist() if deduplicate else []
    df_clean = df.loc[~dup_mask].copy() if deduplicate else df.copy()

    clean_path.parent.mkdir(parents=True, exist_ok=True)
    df_clean.to_csv(clean_path, index=False)

    return {
        "raw_rows": raw_rows,
        "clean_rows": int(len(df_clean)),
        "padded_upc_skus": padded_skus,
        "dropped_duplicate_skus": dropped_skus,
        "deduplicated": deduplicate,
        "output_path": str(clean_path),
    }


def standardize_client_shipments(
    raw_path: Path,
    clean_path: Path,
    retailer_map: dict[str, str],
    expected_upc_len: int = 12,
) -> dict[str, Any]:
    """Map retailer abbreviations to canonical names while preserving 12-digit UPCs."""
    df = pd.read_csv(raw_path, dtype={"SKU_ID": str, "UPC": str, "Retailer_Abbrev": str})
    df["Retailer_Abbrev"] = df["Retailer_Abbrev"].str.strip().str.upper()

    unmapped = sorted(set(df["Retailer_Abbrev"]) - set(retailer_map))
    if unmapped:
        raise ValueError(f"Unmapped retailer abbreviations found: {unmapped}")

    df["Retailer"] = df["Retailer_Abbrev"].map(retailer_map)
    df["UPC"] = df["UPC"].str.strip().str.zfill(expected_upc_len)
    assert (df["UPC"].str.len() == expected_upc_len).all(), "Shipment UPCs must be 12-digit strings."

    cols = [
        "Week_Ending",
        "Retailer",
        "Retailer_Abbrev",
        "SKU_ID",
        "UPC",
        "Shipped_Cases",
        "Shipped_Units",
        "Shipment_Dollars",
    ]
    df_clean = df[cols].copy()
    clean_path.parent.mkdir(parents=True, exist_ok=True)
    df_clean.to_csv(clean_path, index=False)

    return {
        "rows": int(len(df_clean)),
        "mapped_retailers": sorted(df_clean["Retailer"].unique().tolist()),
        "total_shipment_dollars": round(float(df_clean["Shipment_Dollars"].sum()), 2),
        "output_path": str(clean_path),
    }


def _load_csv_as_duckdb_table(
    con: duckdb.DuckDBPyConnection,
    table_name: str,
    csv_path: Path,
    varchar_cols: list[str],
) -> None:
    """Load a CSV into DuckDB forcing identifier/UPC columns to stay VARCHAR text.

    pandas reads the file, as in the file checks, so a file that passes them always loads.
    """
    df = pd.read_csv(csv_path, dtype={col: str for col in varchar_cols})
    columns_sql = ", ".join(
        f'CAST("{col}" AS VARCHAR) AS "{col}"' if col in varchar_cols else f'"{col}"'
        for col in df.columns
    )
    con.register("incoming_csv", df)
    con.execute(f"CREATE OR REPLACE TABLE {table_name} AS SELECT {columns_sql} FROM incoming_csv;")
    con.unregister("incoming_csv")


def _audit_sql_left_join(
    con: duckdb.DuckDBPyConnection,
    left_table: str,
    right_table: str,
    result_table: str,
    join_keys: list[str],
    select_right_cols: list[str],
    step_label: str,
    right_dollar_col: str | None = None,
) -> JoinAuditRecord:
    """Execute a SQL LEFT JOIN in DuckDB with strict pre/post row and dollar verification."""
    before_left_rows, before_left_dollars = con.execute(
        f"SELECT COUNT(*), ROUND(SUM(Dollar_Sales), 2) FROM {left_table};"
    ).fetchone()
    before_left_rows = int(before_left_rows)
    before_left_dollars = float(before_left_dollars)

    key_list = ", ".join(join_keys)
    before_right_rows = int(con.execute(f"SELECT COUNT(*) FROM {right_table};").fetchone()[0])
    dup_sql = f"""
        SELECT COALESCE(SUM(cnt - 1), 0)
        FROM (SELECT COUNT(*) AS cnt FROM {right_table} GROUP BY {key_list} HAVING COUNT(*) > 1);
    """
    right_dup_keys = int(con.execute(dup_sql).fetchone()[0])

    before_right_dollars: float | None = None
    if right_dollar_col:
        val = con.execute(f"SELECT ROUND(SUM({right_dollar_col}), 2) FROM {right_table};").fetchone()[0]
        before_right_dollars = float(val)

    on_clause = " AND ".join(f"l.{k} = r.{k}" for k in join_keys)
    right_select = ", ".join(f"r.{c}" for c in select_right_cols)
    con.execute(
        f"""
        CREATE OR REPLACE TABLE {result_table} AS
        SELECT l.*, {right_select}
        FROM {left_table} l
        LEFT JOIN {right_table} r
          ON {on_clause};
        """
    )

    after_rows, after_dollars = con.execute(
        f"SELECT COUNT(*), ROUND(SUM(Dollar_Sales), 2) FROM {result_table};"
    ).fetchone()
    after_rows = int(after_rows)
    after_dollars = float(after_dollars)

    row_delta = after_rows - before_left_rows
    dollar_delta = round(after_dollars - before_left_dollars, 2)

    if right_dup_keys > 0 or row_delta != 0 or dollar_delta != 0.0:
        record = JoinAuditRecord(
            step=step_label,
            join_keys=join_keys,
            before_left_rows=before_left_rows,
            before_left_dollars=before_left_dollars,
            before_right_rows=before_right_rows,
            right_duplicate_keys=right_dup_keys,
            before_right_dollars=before_right_dollars,
            after_rows=after_rows,
            after_dollars=after_dollars,
            row_delta=row_delta,
            dollar_delta=dollar_delta,
            status="FAILED",
        )
        raise JoinAuditError(
            f"SQL Join Audit FAILED at '{step_label}': "
            f"right_duplicate_keys={right_dup_keys}, row_delta={row_delta:+d}, "
            f"dollar_delta=${dollar_delta:+,.2f}. "
            f"Audit={json.dumps(asdict(record))}"
        )

    return JoinAuditRecord(
        step=step_label,
        join_keys=join_keys,
        before_left_rows=before_left_rows,
        before_left_dollars=before_left_dollars,
        before_right_rows=before_right_rows,
        right_duplicate_keys=right_dup_keys,
        before_right_dollars=before_right_dollars,
        after_rows=after_rows,
        after_dollars=after_dollars,
        row_delta=row_delta,
        dollar_delta=dollar_delta,
        status="PASSED",
    )


def run_audited_duckdb_pipeline(
    pos_path: Path,
    master_clean_path: Path,
    shipments_clean_path: Path,
    merged_out_path: Path,
    db_path: Path,
) -> tuple[list[dict[str, Any]], Path]:
    """Load tables into DuckDB, run audited SQL joins, and export merged POS CSV."""
    db_path.parent.mkdir(parents=True, exist_ok=True)
    merged_out_path.parent.mkdir(parents=True, exist_ok=True)

    with duckdb.connect(str(db_path)) as con:
        _load_csv_as_duckdb_table(
            con, "pos_raw", pos_path, ["Week_Ending", "Retailer", "Region", "SKU_ID", "UPC", "Promo_Flag"]
        )
        _load_csv_as_duckdb_table(
            con,
            "product_master_clean",
            master_clean_path,
            ["SKU_ID", "UPC", "Product_Description", "Category", "Brand"],
        )
        _load_csv_as_duckdb_table(
            con,
            "client_shipments_clean",
            shipments_clean_path,
            ["Week_Ending", "Retailer", "Retailer_Abbrev", "SKU_ID", "UPC"],
        )

        # Ensure 12-digit UPCs are padded/preserved as VARCHAR inside SQL checks
        bad_upcs = int(
            con.execute("SELECT COUNT(*) FROM pos_raw WHERE LENGTH(TRIM(UPC)) <> 12;").fetchone()[0]
        )
        if bad_upcs > 0:
            raise JoinAuditError(f"Found {bad_upcs} POS rows with non-12-digit UPC in DuckDB.")

        audit_1 = _audit_sql_left_join(
            con=con,
            left_table="pos_raw",
            right_table="product_master_clean",
            result_table="pos_with_master",
            join_keys=["SKU_ID"],
            select_right_cols=["Product_Description", "Category", "Brand", "Base_Price"],
            step_label="SQL Join 1: pos_raw + product_master_clean",
        )

        audit_2 = _audit_sql_left_join(
            con=con,
            left_table="pos_with_master",
            right_table="client_shipments_clean",
            result_table="final_merged_pos",
            join_keys=["Week_Ending", "Retailer", "SKU_ID"],
            select_right_cols=["Shipped_Cases", "Shipped_Units", "Shipment_Dollars"],
            step_label="SQL Join 2: pos_with_master + client_shipments_clean",
            right_dollar_col="Shipment_Dollars",
        )

        con.execute(
            """
            CREATE OR REPLACE TABLE shipments_enriched AS
            SELECT s.*, m.Product_Description, m.Category, m.Brand
            FROM client_shipments_clean s
            LEFT JOIN product_master_clean m ON s.SKU_ID = m.SKU_ID;
            """
        )

        merged_df = con.execute(
            "SELECT * FROM final_merged_pos ORDER BY Week_Ending, Retailer, Region, SKU_ID;"
        ).df()
        merged_df["UPC"] = merged_df["UPC"].astype(str).str.strip().str.zfill(12)
        actual_out_path = merged_out_path
        try:
            merged_df.to_csv(actual_out_path, index=False)
        except PermissionError:
            actual_out_path = merged_out_path.with_name(
                f"{merged_out_path.stem}_latest{merged_out_path.suffix}"
            )
            merged_df.to_csv(actual_out_path, index=False)

    return [asdict(audit_1), asdict(audit_2)], actual_out_path


def split_weeks(weeks: list[str]) -> dict[str, str]:
    """Label each week 'before', 'after' or 'middle' so growth compares equal lengths.

    With an odd number of weeks, the middle one is left out of both halves.
    """
    ordered = sorted(set(weeks))
    half = len(ordered) // 2
    return {
        week: "before" if i < half else "after" if i >= len(ordered) - half else "middle"
        for i, week in enumerate(ordered)
    }


# The same rule as split_weeks, for the SQL behind the deck and workbook.
_WEEK_HALVES_SQL = """
                SELECT Week_Ending,
                       CASE
                           WHEN ROW_NUMBER() OVER (ORDER BY Week_Ending) <= COUNT(*) OVER () // 2 THEN 'H1'
                           WHEN ROW_NUMBER() OVER (ORDER BY Week_Ending DESC) <= COUNT(*) OVER () // 2 THEN 'H2'
                           ELSE 'MID'
                       END AS half
                FROM (SELECT DISTINCT Week_Ending FROM final_merged_pos)
"""


def query_duckdb_bi(
    db_path: Path,
    query_name: str,
    sku_id: str | None = None,
) -> list[dict[str, Any]]:
    """Run a whitelisted analytical DuckDB SQL query for the QBR Analyst Agent."""
    queries: dict[str, str] = {
        "executive_totals": """
            WITH pos_tot AS (
                SELECT ROUND(SUM(Dollar_Sales), 2) AS total_pos_dollars,
                       SUM(Unit_Sales)::BIGINT AS total_pos_units,
                       MIN(Week_Ending) AS start_week,
                       MAX(Week_Ending) AS end_week,
                       COUNT(DISTINCT Week_Ending)::BIGINT AS week_count,
                       COUNT(*)::BIGINT AS pos_rows
                FROM final_merged_pos
            ),
            ship_tot AS (
                SELECT ROUND(SUM(Shipment_Dollars), 2) AS total_ship_dollars,
                       SUM(Shipped_Units)::BIGINT AS total_ship_units
                FROM shipments_enriched
            )
            SELECT p.*, s.*,
                   COALESCE(ROUND((p.total_pos_units * 100.0) / NULLIF(s.total_ship_units, 0), 1), 0.0)
                       AS overall_sell_through_pct
            FROM pos_tot p CROSS JOIN ship_tot s;
        """,
        "retailer_sell_through": """
            WITH pos_r AS (
                SELECT Retailer,
                       ROUND(SUM(Dollar_Sales), 2) AS pos_dollars,
                       SUM(Unit_Sales)::BIGINT AS pos_units
                FROM final_merged_pos
                GROUP BY Retailer
            ),
            ship_r AS (
                SELECT Retailer,
                       ROUND(SUM(Shipment_Dollars), 2) AS ship_dollars,
                       SUM(Shipped_Units)::BIGINT AS ship_units
                FROM shipments_enriched
                GROUP BY Retailer
            )
            SELECT COALESCE(p.Retailer, s.Retailer) AS Retailer,
                   COALESCE(p.pos_dollars, 0.0) AS pos_dollars,
                   COALESCE(p.pos_units, 0)::BIGINT AS pos_units,
                   COALESCE(s.ship_dollars, 0.0) AS ship_dollars,
                   COALESCE(s.ship_units, 0)::BIGINT AS ship_units,
                   COALESCE(ROUND((p.pos_units * 100.0) / NULLIF(s.ship_units, 0), 1), 0.0) AS sell_through_pct,
                   COALESCE(ROUND(p.pos_dollars / NULLIF(s.ship_dollars, 0), 2), 0.0) AS pos_to_ship_ratio
            FROM pos_r p
            FULL OUTER JOIN ship_r s USING (Retailer)
            ORDER BY pos_dollars DESC;
        """,
        "category_sell_through": """
            WITH pos_c AS (
                SELECT Category,
                       ROUND(SUM(Dollar_Sales), 2) AS pos_dollars,
                       SUM(Unit_Sales)::BIGINT AS pos_units
                FROM final_merged_pos
                GROUP BY Category
            ),
            ship_c AS (
                SELECT Category,
                       ROUND(SUM(Shipment_Dollars), 2) AS ship_dollars,
                       SUM(Shipped_Units)::BIGINT AS ship_units
                FROM shipments_enriched
                GROUP BY Category
            )
            SELECT COALESCE(p.Category, s.Category) AS Category,
                   COALESCE(p.pos_dollars, 0.0) AS pos_dollars,
                   COALESCE(p.pos_units, 0)::BIGINT AS pos_units,
                   COALESCE(s.ship_dollars, 0.0) AS ship_dollars,
                   COALESCE(s.ship_units, 0)::BIGINT AS ship_units,
                   COALESCE(ROUND((p.pos_units * 100.0) / NULLIF(s.ship_units, 0), 1), 0.0) AS sell_through_pct,
                   COALESCE(ROUND(p.pos_dollars / NULLIF(s.ship_dollars, 0), 2), 0.0) AS pos_to_ship_ratio
            FROM pos_c p
            FULL OUTER JOIN ship_c s USING (Category)
            ORDER BY pos_dollars DESC;
        """,
        "promo_lift": """
            SELECT Promo_Flag,
                   COUNT(*)::BIGINT AS obs,
                   ROUND(SUM(Dollar_Sales), 2) AS total_pos_dollars,
                   SUM(Unit_Sales)::BIGINT AS total_pos_units,
                   ROUND(AVG(Dollar_Sales), 2) AS avg_dollars_per_obs,
                   ROUND(AVG(Unit_Sales), 1) AS avg_units_per_obs,
                   COALESCE(ROUND(SUM(Dollar_Sales) / NULLIF(SUM(Unit_Sales), 0), 2), 0.0) AS avg_retail_price,
                   ROUND(AVG(TDPs), 1) AS avg_tdps
            FROM final_merged_pos
            GROUP BY Promo_Flag
            ORDER BY Promo_Flag;
        """,
        "category_promo_tdp": """
            WITH by_cat_promo AS (
                SELECT Category,
                       Promo_Flag,
                       COUNT(*)::BIGINT AS obs,
                       AVG(Dollar_Sales) AS avg_dollars,
                       AVG(Unit_Sales) AS avg_units,
                       AVG(TDPs) AS avg_tdps
                FROM final_merged_pos
                GROUP BY Category, Promo_Flag
            )
            SELECT Category,
                   ROUND(COALESCE(MAX(CASE WHEN Promo_Flag = 'Y' THEN avg_dollars END), 0.0), 2) AS promo_avg_dollars,
                   ROUND(COALESCE(MAX(CASE WHEN Promo_Flag = 'N' THEN avg_dollars END), 0.0), 2) AS non_promo_avg_dollars,
                   ROUND(COALESCE(MAX(CASE WHEN Promo_Flag = 'Y' THEN avg_units END), 0.0), 1) AS promo_avg_units,
                   ROUND(COALESCE(MAX(CASE WHEN Promo_Flag = 'N' THEN avg_units END), 0.0), 1) AS non_promo_avg_units,
                   COALESCE(
                       ROUND(
                           ((MAX(CASE WHEN Promo_Flag = 'Y' THEN avg_units END)
                             / NULLIF(MAX(CASE WHEN Promo_Flag = 'N' THEN avg_units END), 0)) - 1) * 100.0,
                           1
                       ),
                       0.0
                   ) AS unit_lift_pct,
                   ROUND(COALESCE(MAX(CASE WHEN Promo_Flag = 'Y' THEN avg_tdps END), 0.0), 1) AS promo_avg_tdps,
                   ROUND(COALESCE(MAX(CASE WHEN Promo_Flag = 'N' THEN avg_tdps END), 0.0), 1) AS non_promo_avg_tdps,
                   COALESCE(
                       ROUND(
                           ((MAX(CASE WHEN Promo_Flag = 'Y' THEN avg_tdps END)
                             / NULLIF(MAX(CASE WHEN Promo_Flag = 'N' THEN avg_tdps END), 0)) - 1) * 100.0,
                           1
                       ),
                       0.0
                   ) AS tdp_lift_pct,
                   ROUND(COALESCE(MAX(CASE WHEN Promo_Flag = 'Y' THEN avg_tdps END), 0.0)
                         + COALESCE(MAX(CASE WHEN Promo_Flag = 'N' THEN avg_tdps END), 0.0), 1) AS _tdp_sort
            FROM by_cat_promo
            GROUP BY Category
            ORDER BY unit_lift_pct DESC, Category;
        """,
        "sku_h2_vs_h1_movers": """
            WITH wk_bounds AS ({week_halves})
            SELECT f.SKU_ID,
                   f.Product_Description,
                   f.Category,
                   ROUND(SUM(f.Dollar_Sales), 2) AS total_pos_dollars,
                   ROUND(SUM(CASE WHEN w.half = 'H1' THEN f.Dollar_Sales ELSE 0 END), 2) AS h1_dollars,
                   ROUND(SUM(CASE WHEN w.half = 'H2' THEN f.Dollar_Sales ELSE 0 END), 2) AS h2_dollars,
                   ROUND(
                       SUM(CASE WHEN w.half = 'H2' THEN f.Dollar_Sales ELSE 0 END)
                       - SUM(CASE WHEN w.half = 'H1' THEN f.Dollar_Sales ELSE 0 END),
                       2
                   ) AS h2_vs_h1_dollars,
                   COALESCE(
                       ROUND(
                           (
                               (SUM(CASE WHEN w.half = 'H2' THEN f.Dollar_Sales ELSE 0 END)
                                / NULLIF(SUM(CASE WHEN w.half = 'H1' THEN f.Dollar_Sales ELSE 0 END), 0)) - 1
                           ) * 100.0,
                           1
                       ),
                       0.0
                   ) AS h2_vs_h1_pct
            FROM final_merged_pos f
            JOIN wk_bounds w USING (Week_Ending)
            GROUP BY f.SKU_ID, f.Product_Description, f.Category
            ORDER BY h2_vs_h1_dollars DESC;
        """,
        "sku_retailer_half_drilldown": """
            WITH wk_bounds AS ({week_halves})
            SELECT f.SKU_ID,
                   f.Retailer,
                   w.half,
                   COUNT(*)::BIGINT AS obs,
                   SUM(CASE WHEN f.Promo_Flag = 'Y' THEN 1 ELSE 0 END)::BIGINT AS promo_obs,
                   ROUND(SUM(f.Dollar_Sales), 2) AS pos_dollars,
                   SUM(f.Unit_Sales)::BIGINT AS pos_units,
                   ROUND(AVG(f.TDPs), 1) AS avg_tdps
            FROM final_merged_pos f
            JOIN wk_bounds w USING (Week_Ending)
            WHERE f.SKU_ID = ?
            GROUP BY f.SKU_ID, f.Retailer, w.half
            ORDER BY f.Retailer, w.half;
        """,
    }

    if query_name not in queries:
        raise ValueError(f"Unsupported BI SQL query: {query_name}")

    with duckdb.connect(str(db_path), read_only=True) as con:
        sql = queries[query_name].replace("{week_halves}", _WEEK_HALVES_SQL)
        if "?" in sql:
            if not sku_id:
                raise ValueError(f"Query '{query_name}' requires sku_id parameter.")
            df = con.execute(sql, [sku_id]).df()
        else:
            df = con.execute(sql).df()
    return df.to_dict(orient="records")

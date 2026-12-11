"""Audited CPG retail reporting pipeline using synthetic data in raw_data/.

Reads immutable source CSVs from raw_data/, cleans product master and client
shipment tables into clean_data/, performs audited merges with exact row-count
and dollar-total checks, and writes outputs/final_merged_pos.csv and
outputs/qbr_summary.md.
"""

from pathlib import Path
from typing import Callable

import pandas as pd

EXPECTED_POS_DOLLARS = 1762681.87
RETAILER_MAP = {
    "WMT": "Walmart",
    "TGT": "Target",
    "KR": "Kroger",
}


def clean_product_master(raw_path: Path, clean_path: Path) -> pd.DataFrame:
    """Zero-pad UPCs to 12 digits, drop duplicate SKU_IDs, and save cleaned file."""
    df = pd.read_csv(raw_path, dtype={"SKU_ID": str, "UPC": str})
    raw_rows = len(df)

    # Fix stripped leading zeros explicitly as 12-character strings
    fixed_mask = df["UPC"].str.len() < 12
    fixed_skus = df.loc[fixed_mask, "SKU_ID"].tolist()
    df["UPC"] = df["UPC"].str.strip().str.zfill(12)
    assert (df["UPC"].str.len() == 12).all(), "All UPCs must be 12-digit strings."

    # Identify and log duplicate SKU_ID rows before dropping
    dup_mask = df.duplicated(subset=["SKU_ID"], keep="first")
    dropped_skus = df.loc[dup_mask, "SKU_ID"].tolist()
    df_clean = df.loc[~dup_mask].copy()

    clean_path.parent.mkdir(parents=True, exist_ok=True)
    df_clean.to_csv(clean_path, index=False)

    print("=== STEP 1: Clean product_master.csv ===")
    print(f"Raw rows: {raw_rows} | Clean rows: {len(df_clean)}")
    print(f"UPCs zero-padded to 12 digits ({len(fixed_skus)}): {fixed_skus}")
    print(f"Dropped duplicate SKU_ID rows ({len(dropped_skus)}): {dropped_skus}")
    print(f"Saved -> {clean_path}\n")
    return df_clean


def standardize_client_shipments(raw_path: Path, clean_path: Path) -> pd.DataFrame:
    """Map messy retailer abbreviations to full names and preserve 12-digit UPCs."""
    df = pd.read_csv(raw_path, dtype={"SKU_ID": str, "UPC": str, "Retailer_Abbrev": str})

    df["Retailer_Abbrev"] = df["Retailer_Abbrev"].str.strip().str.upper()
    unmapped = set(df["Retailer_Abbrev"]) - set(RETAILER_MAP)
    assert not unmapped, f"Unmapped retailer abbreviations found: {unmapped}"

    df["Retailer"] = df["Retailer_Abbrev"].map(RETAILER_MAP)
    df["UPC"] = df["UPC"].str.strip().str.zfill(12)
    assert (df["UPC"].str.len() == 12).all(), "All shipment UPCs must be 12-digit strings."

    # Reorder columns cleanly with standardized Retailer alongside original code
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

    print("=== STEP 2: Standardize client_shipments.csv ===")
    print(f"Rows: {len(df_clean)} | Retailer mapping: {RETAILER_MAP}")
    print(f"Total Shipment_Dollars: ${df_clean['Shipment_Dollars'].sum():,.2f}")
    print(f"Saved -> {clean_path}\n")
    return df_clean


def audit_left_join(
    left_df: pd.DataFrame,
    right_df: pd.DataFrame,
    on: list[str],
    label: str,
    left_dollar_col: str = "Dollar_Sales",
    right_dollar_col: str | None = None,
) -> pd.DataFrame:
    """Perform a left join while logging exact pre/post row counts and dollar totals."""
    before_rows = len(left_df)
    before_dollars = round(float(left_df[left_dollar_col].sum()), 2)
    right_rows = len(right_df)
    right_dup_keys = int(right_df.duplicated(subset=on).sum())

    print(f"--- Join Audit: {label} ---")
    print(f"  Before Left  : {before_rows:,} rows | {left_dollar_col}: ${before_dollars:,.2f}")
    right_msg = f"  Before Right : {right_rows:,} rows | Duplicate join keys on {on}: {right_dup_keys}"
    if right_dollar_col:
        right_dollars = round(float(right_df[right_dollar_col].sum()), 2)
        right_msg += f" | {right_dollar_col}: ${right_dollars:,.2f}"
    print(right_msg)

    assert right_dup_keys == 0, f"Fan-out risk: right table has {right_dup_keys} duplicate keys on {on}"

    merged_df = pd.merge(left_df, right_df, on=on, how="left", validate="many_to_one")

    after_rows = len(merged_df)
    after_dollars = round(float(merged_df[left_dollar_col].sum()), 2)
    row_delta = after_rows - before_rows
    dollar_delta = round(after_dollars - before_dollars, 2)

    print(f"  After Join   : {after_rows:,} rows | {left_dollar_col}: ${after_dollars:,.2f}")
    print(f"  Delta        : {row_delta:+d} rows | ${dollar_delta:+,.2f}")

    assert row_delta == 0, f"Unexpected row count change during {label}: {row_delta}"
    assert after_dollars == EXPECTED_POS_DOLLARS, (
        f"Dollar_Sales mismatch! Expected ${EXPECTED_POS_DOLLARS:,.2f}, got ${after_dollars:,.2f}"
    )
    print(f"  [PASS] Zero fan-out inflation; {left_dollar_col} verified at ${after_dollars:,.2f}\n")
    return merged_df


def build_qbr_brief(
    pos_enriched: pd.DataFrame,
    shipments_clean: pd.DataFrame,
    master_clean: pd.DataFrame,
    output_path: Path,
) -> None:
    """Generate an executive QBR markdown brief summarizing performance and exceptions."""
    # Enrich deduplicated weekly shipments with Category/Brand so shipment totals
    # are never double-counted across POS regions.
    ship_enriched = pd.merge(
        shipments_clean,
        master_clean[["SKU_ID", "Product_Description", "Category", "Brand"]],
        on="SKU_ID",
        how="left",
        validate="many_to_one",
    )

    total_pos_dollars = pos_enriched["Dollar_Sales"].sum()
    total_pos_units = int(pos_enriched["Unit_Sales"].sum())
    total_ship_dollars = ship_enriched["Shipment_Dollars"].sum()
    total_ship_units = int(ship_enriched["Shipped_Units"].sum())
    overall_unit_sell_through = (total_pos_units / total_ship_units) * 100

    # 1. Retailer summary
    pos_ret = pos_enriched.groupby("Retailer", as_index=False).agg(
        Dollar_Sales=("Dollar_Sales", "sum"),
        Unit_Sales=("Unit_Sales", "sum"),
        Avg_TDPs=("TDPs", "mean"),
    )
    ship_ret = ship_enriched.groupby("Retailer", as_index=False).agg(
        Shipment_Dollars=("Shipment_Dollars", "sum"),
        Shipped_Units=("Shipped_Units", "sum"),
    )
    ret_summary = pd.merge(pos_ret, ship_ret, on="Retailer", how="outer").sort_values(
        "Dollar_Sales", ascending=False
    )
    ret_summary["Sell_Through_Pct"] = (
        ret_summary["Unit_Sales"] / ret_summary["Shipped_Units"]
    ) * 100
    ret_summary["POS_to_Ship_Ratio"] = (
        ret_summary["Dollar_Sales"] / ret_summary["Shipment_Dollars"]
    )

    # 2. Category summary
    pos_cat = pos_enriched.groupby("Category", as_index=False).agg(
        Dollar_Sales=("Dollar_Sales", "sum"),
        Unit_Sales=("Unit_Sales", "sum"),
        Avg_TDPs=("TDPs", "mean"),
    )
    ship_cat = ship_enriched.groupby("Category", as_index=False).agg(
        Shipment_Dollars=("Shipment_Dollars", "sum"),
        Shipped_Units=("Shipped_Units", "sum"),
    )
    cat_summary = pd.merge(pos_cat, ship_cat, on="Category", how="outer").sort_values(
        "Dollar_Sales", ascending=False
    )
    cat_summary["Sell_Through_Pct"] = (
        cat_summary["Unit_Sales"] / cat_summary["Shipped_Units"]
    ) * 100
    cat_summary["POS_to_Ship_Ratio"] = (
        cat_summary["Dollar_Sales"] / cat_summary["Shipment_Dollars"]
    )

    # 3. Promo vs. Non-Promo lift
    promo_summary = pos_enriched.groupby("Promo_Flag", as_index=False).agg(
        Rows=("Dollar_Sales", "count"),
        Dollar_Sales=("Dollar_Sales", "sum"),
        Unit_Sales=("Unit_Sales", "sum"),
        Avg_Dollar_Per_Obs=("Dollar_Sales", "mean"),
        Avg_Unit_Per_Obs=("Unit_Sales", "mean"),
        Avg_TDPs=("TDPs", "mean"),
    )
    promo_summary["Avg_Unit_Price"] = promo_summary["Dollar_Sales"] / promo_summary["Unit_Sales"]
    promo_row = promo_summary.loc[promo_summary["Promo_Flag"] == "Y"].iloc[0]
    non_promo_row = promo_summary.loc[promo_summary["Promo_Flag"] == "N"].iloc[0]
    unit_lift_pct = ((promo_row["Avg_Unit_Per_Obs"] / non_promo_row["Avg_Unit_Per_Obs"]) - 1) * 100
    dollar_lift_pct = ((promo_row["Avg_Dollar_Per_Obs"] / non_promo_row["Avg_Dollar_Per_Obs"]) - 1) * 100
    tdp_lift_pct = ((promo_row["Avg_TDPs"] / non_promo_row["Avg_TDPs"]) - 1) * 100

    # 4. Top 3 growth drivers & Bottom 3 underperforming SKUs (H1 vs H2 momentum)
    weeks = sorted(pos_enriched["Week_Ending"].unique())
    mid = len(weeks) // 2
    h1_weeks, h2_weeks = set(weeks[:mid]), set(weeks[mid:])

    pos_enriched = pos_enriched.copy()
    pos_enriched["Period"] = pos_enriched["Week_Ending"].map(
        lambda w: "H1" if w in h1_weeks else "H2"
    )
    sku_period = pos_enriched.pivot_table(
        index=["SKU_ID", "Product_Description", "Category", "Brand"],
        columns="Period",
        values="Dollar_Sales",
        aggfunc="sum",
        fill_value=0.0,
    ).reset_index()
    sku_totals = pos_enriched.groupby("SKU_ID", as_index=False).agg(
        Total_Dollar_Sales=("Dollar_Sales", "sum"),
        Total_Units=("Unit_Sales", "sum"),
        Avg_TDPs=("TDPs", "mean"),
    )
    sku_perf = pd.merge(sku_period, sku_totals, on="SKU_ID", how="left")
    sku_perf["Dollar_Change"] = sku_perf["H2"] - sku_perf["H1"]
    sku_perf["Growth_Pct"] = ((sku_perf["H2"] / sku_perf["H1"]) - 1) * 100

    top_3_growth = sku_perf.sort_values("Dollar_Change", ascending=False).head(3)
    bottom_3_skus = sku_perf.sort_values("Dollar_Change", ascending=True).head(3)

    def format_table(df: pd.DataFrame, formatters: dict[str, Callable]) -> str:
        header = "| " + " | ".join(df.columns) + " |"
        sep = "| " + " | ".join(["---"] * len(df.columns)) + " |"
        lines = [header, sep]
        for _, row in df.iterrows():
            cells = [
                formatters[col](row[col]) if col in formatters else str(row[col])
                for col in df.columns
            ]
            lines.append("| " + " | ".join(cells) + " |")
        return "\n".join(lines)

    def format_sell_through_table(df: pd.DataFrame, group_col: str) -> str:
        cols = [
            group_col,
            "Dollar_Sales",
            "Unit_Sales",
            "Shipment_Dollars",
            "Shipped_Units",
            "Sell_Through_Pct",
            "POS_to_Ship_Ratio",
        ]
        renamed = df[cols].rename(
            columns={
                "Dollar_Sales": "POS Dollars",
                "Unit_Sales": "POS Units",
                "Shipment_Dollars": "Ship Dollars",
                "Shipped_Units": "Ship Units",
                "Sell_Through_Pct": "Unit Sell-Through %",
                "POS_to_Ship_Ratio": "POS / Ship $",
            }
        )
        return format_table(
            renamed,
            {
                "POS Dollars": lambda v: f"${v:,.2f}",
                "POS Units": lambda v: f"{int(v):,}",
                "Ship Dollars": lambda v: f"${v:,.2f}",
                "Ship Units": lambda v: f"{int(v):,}",
                "Unit Sell-Through %": lambda v: f"{v:.1f}%",
                "POS / Ship $": lambda v: f"{v:.2f}x",
            },
        )

    ret_table = format_sell_through_table(ret_summary, "Retailer")
    cat_table = format_sell_through_table(cat_summary, "Category")

    promo_table = format_table(
        promo_summary[
            ["Promo_Flag", "Rows", "Dollar_Sales", "Unit_Sales", "Avg_Dollar_Per_Obs", "Avg_Unit_Per_Obs", "Avg_Unit_Price", "Avg_TDPs"]
        ].rename(
            columns={
                "Promo_Flag": "Promo",
                "Rows": "Obs",
                "Dollar_Sales": "Total POS $",
                "Unit_Sales": "Total Units",
                "Avg_Dollar_Per_Obs": "Avg $ / Obs",
                "Avg_Unit_Per_Obs": "Avg Units / Obs",
                "Avg_Unit_Price": "Avg Retail Price",
                "Avg_TDPs": "Avg TDPs",
            }
        ),
        {
            "Obs": lambda v: f"{int(v):,}",
            "Total POS $": lambda v: f"${v:,.2f}",
            "Total Units": lambda v: f"{int(v):,}",
            "Avg $ / Obs": lambda v: f"${v:,.2f}",
            "Avg Units / Obs": lambda v: f"{v:,.1f}",
            "Avg Retail Price": lambda v: f"${v:.2f}",
            "Avg TDPs": lambda v: f"{v:.1f}",
        },
    )

    sku_cols = ["SKU_ID", "Product_Description", "Category", "Total_Dollar_Sales", "H1", "H2", "Dollar_Change", "Growth_Pct"]
    sku_renames = {
        "Product_Description": "Description",
        "Total_Dollar_Sales": "4-Wk POS $",
        "H1": "Wks 1-2 $",
        "H2": "Wks 3-4 $",
        "Dollar_Change": "H2 vs H1 $",
        "Growth_Pct": "H2 vs H1 %",
    }
    sku_fmt = {
        "4-Wk POS $": lambda v: f"${v:,.2f}",
        "Wks 1-2 $": lambda v: f"${v:,.2f}",
        "Wks 3-4 $": lambda v: f"${v:,.2f}",
        "H2 vs H1 $": lambda v: f"{'+' if v >= 0 else '-'}${abs(v):,.2f}",
        "H2 vs H1 %": lambda v: f"{v:+.1f}%",
    }
    top_3_table = format_table(top_3_growth[sku_cols].rename(columns=sku_renames), sku_fmt)
    bottom_3_table = format_table(bottom_3_skus[sku_cols].rename(columns=sku_renames), sku_fmt)

    report = f"""# QBR Exception Brief — 4-Week Synthetic CPG Performance

**Period Covered:** {weeks[0]} through {weeks[-1]} (4 weeks)  
**Data Governance Audit:** 500 POS rows audited; zero fan-out inflation; `Dollar_Sales` verified at **${total_pos_dollars:,.2f}**.

---

## Executive Snapshot
- **Total POS Dollar Sales:** ${total_pos_dollars:,.2f}
- **Total POS Unit Sales:** {total_pos_units:,} units
- **Total Client Shipments:** ${total_ship_dollars:,.2f} ({total_ship_units:,} units)
- **Overall Unit Sell-Through (POS Units / Shipped Units):** {overall_unit_sell_through:.1f}%
- **Promo Velocity Lift:** Promotional observations averaged **{unit_lift_pct:+.1f}%** more units and **{dollar_lift_pct:+.1f}%** more dollars per market-week than non-promo observations (**{tdp_lift_pct:+.1f}%** TDP lift).

---

## 1. Retailer Performance & Shipments vs. POS Sell-Through
{ret_table}

---

## 2. Category Performance & Shipments vs. POS Sell-Through
{cat_table}

---

## 3. Promo vs. Non-Promo Lift
{promo_table}

---

## 4. SKU Exception Flags (Weeks 3–4 vs. Weeks 1–2 Dollar Growth)

### Top 3 Growth Drivers
{top_3_table}

### Bottom 3 Underperforming SKUs
{bottom_3_table}

---

### Notes on Methodology
- `product_master.csv` had 3 UPCs zero-padded to 12 digits and 1 duplicate `SKU_ID` (`SKU-1005`) removed prior to joining.
- `client_shipments.csv` retailer abbreviations (`WMT`, `TGT`, `KR`) were standardized to `Walmart`, `Target`, and `Kroger`.
- Shipment totals in Sections 1 and 2 are aggregated directly from deduplicated weekly retailer-SKU shipments (`clean_data/client_shipments_clean.csv`) so regional POS rows never double-count wholesale shipments.
"""

    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(report, encoding="utf-8")
    print(f"=== STEP 4: Generated QBR Exception Brief -> {output_path} ===")


def main() -> None:
    raw_dir = Path("raw_data")
    clean_dir = Path("clean_data")
    outputs_dir = Path("outputs")

    master_clean = clean_product_master(
        raw_dir / "product_master.csv",
        clean_dir / "product_master_clean.csv",
    )
    shipments_clean = standardize_client_shipments(
        raw_dir / "client_shipments.csv",
        clean_dir / "client_shipments_clean.csv",
    )

    pos_raw = pd.read_csv(
        raw_dir / "pos_weekly_sales.csv",
        dtype={"SKU_ID": str, "UPC": str, "Retailer": str, "Promo_Flag": str},
    )
    assert (pos_raw["UPC"].str.len() == 12).all(), "POS UPCs must remain 12-digit strings."

    print("=== STEP 3: Join & Audit Pipeline ===")
    # Join 1: POS + Cleaned Product Master
    pos_with_master = audit_left_join(
        left_df=pos_raw,
        right_df=master_clean.drop(columns=["UPC"]),
        on=["SKU_ID"],
        label="POS + Clean Product Master",
    )

    # Join 2: (POS + Master) + Standardized Weekly Shipments
    ship_cols = ["Week_Ending", "Retailer", "SKU_ID", "Shipped_Cases", "Shipped_Units", "Shipment_Dollars"]
    final_merged = audit_left_join(
        left_df=pos_with_master,
        right_df=shipments_clean[ship_cols],
        on=["Week_Ending", "Retailer", "SKU_ID"],
        label="(POS + Master) + Clean Client Shipments",
        right_dollar_col="Shipment_Dollars",
    )

    outputs_dir.mkdir(parents=True, exist_ok=True)
    final_path = outputs_dir / "final_merged_pos.csv"
    final_merged.to_csv(final_path, index=False)
    print(f"Saved audited merged dataset -> {final_path}\n")

    build_qbr_brief(
        pos_enriched=final_merged,
        shipments_clean=shipments_clean,
        master_clean=master_clean,
        output_path=outputs_dir / "qbr_summary.md",
    )


if __name__ == "__main__":
    main()

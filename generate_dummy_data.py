"""Generate 100% synthetic CPG retail datasets in raw_data/ for reporting practice.

Creates three CSV files:
1. raw_data/pos_weekly_sales.csv  (500 rows across 4 weeks, 3 retailers, 15 SKUs)
2. raw_data/product_master.csv    (15 SKUs + 1 duplicate row, 3 UPCs missing leading zeros)
3. raw_data/client_shipments.csv  (weekly shipments with messy retailer abbreviations)
"""

import csv
import random
from pathlib import Path


def build_product_catalog() -> list[dict]:
    """Define 15 synthetic CPG SKUs across 3 categories and 4 fictional brands."""
    # Note: The first 3 UPCs intentionally start with '0' so we can simulate
    # leading-zero stripping inside product_master.csv while keeping full 12-digit
    # text strings in pos_weekly_sales.csv.
    return [
        {
            "SKU_ID": "SKU-1001",
            "UPC": "041200100112",
            "Product_Description": "Peak Crunch Sea Salt Kettle Chips 8oz",
            "Category": "Salty Snacks",
            "Brand": "Peak Crunch",
            "Base_Price": 4.29,
            "Units_Per_Case": 12,
        },
        {
            "SKU_ID": "SKU-1002",
            "UPC": "041200100228",
            "Product_Description": "Peak Crunch Jalapeno Cheddar Chips 8oz",
            "Category": "Salty Snacks",
            "Brand": "Peak Crunch",
            "Base_Price": 4.29,
            "Units_Per_Case": 12,
        },
        {
            "SKU_ID": "SKU-1003",
            "UPC": "041200100334",
            "Product_Description": "Peak Crunch Hickory BBQ Tortilla Strips 10oz",
            "Category": "Salty Snacks",
            "Brand": "Peak Crunch",
            "Base_Price": 4.79,
            "Units_Per_Case": 12,
        },
        {
            "SKU_ID": "SKU-1004",
            "UPC": "618500200411",
            "Product_Description": "Peak Crunch Baked White Cheddar Puffs 5.5oz",
            "Category": "Salty Snacks",
            "Brand": "Peak Crunch",
            "Base_Price": 3.99,
            "Units_Per_Case": 12,
        },
        {
            "SKU_ID": "SKU-1005",
            "UPC": "618500200527",
            "Product_Description": "MeadowCraft Rosemary Olive Oil Crackers 6oz",
            "Category": "Salty Snacks",
            "Brand": "MeadowCraft",
            "Base_Price": 4.99,
            "Units_Per_Case": 12,
        },
        {
            "SKU_ID": "SKU-2001",
            "UPC": "729100300115",
            "Product_Description": "SunSip Blood Orange Sparkling Water 8pk",
            "Category": "Sparkling Beverages",
            "Brand": "SunSip",
            "Base_Price": 5.99,
            "Units_Per_Case": 6,
        },
        {
            "SKU_ID": "SKU-2002",
            "UPC": "729100300221",
            "Product_Description": "SunSip Meyer Lemon Sparkling Water 8pk",
            "Category": "Sparkling Beverages",
            "Brand": "SunSip",
            "Base_Price": 5.99,
            "Units_Per_Case": 6,
        },
        {
            "SKU_ID": "SKU-2003",
            "UPC": "729100300337",
            "Product_Description": "SunSip Ginger Lime Prebiotic Soda 12oz 4pk",
            "Category": "Sparkling Beverages",
            "Brand": "SunSip",
            "Base_Price": 6.99,
            "Units_Per_Case": 6,
        },
        {
            "SKU_ID": "SKU-2004",
            "UPC": "729100300443",
            "Product_Description": "FizzWave Berry Hibiscus Energy Seltzer 16oz",
            "Category": "Sparkling Beverages",
            "Brand": "FizzWave",
            "Base_Price": 2.79,
            "Units_Per_Case": 24,
        },
        {
            "SKU_ID": "SKU-2005",
            "UPC": "729100300559",
            "Product_Description": "FizzWave Citrus Yuzu Zero Sugar Tonic 12oz",
            "Category": "Sparkling Beverages",
            "Brand": "FizzWave",
            "Base_Price": 2.49,
            "Units_Per_Case": 24,
        },
        {
            "SKU_ID": "SKU-3001",
            "UPC": "835400400118",
            "Product_Description": "TrailFuel Dark Chocolate Almond Bar 5pk",
            "Category": "Nutrition Bars",
            "Brand": "TrailFuel",
            "Base_Price": 6.49,
            "Units_Per_Case": 8,
        },
        {
            "SKU_ID": "SKU-3002",
            "UPC": "835400400224",
            "Product_Description": "TrailFuel Peanut Butter Crunch Bar 5pk",
            "Category": "Nutrition Bars",
            "Brand": "TrailFuel",
            "Base_Price": 6.49,
            "Units_Per_Case": 8,
        },
        {
            "SKU_ID": "SKU-3003",
            "UPC": "835400400330",
            "Product_Description": "TrailFuel Honey Oat Protein Granola Bites 7oz",
            "Category": "Nutrition Bars",
            "Brand": "TrailFuel",
            "Base_Price": 5.29,
            "Units_Per_Case": 10,
        },
        {
            "SKU_ID": "SKU-3004",
            "UPC": "835400400446",
            "Product_Description": "MeadowCraft Maple Pecan Breakfast Biscuits 6pk",
            "Category": "Nutrition Bars",
            "Brand": "MeadowCraft",
            "Base_Price": 4.49,
            "Units_Per_Case": 12,
        },
        {
            "SKU_ID": "SKU-3005",
            "UPC": "835400400552",
            "Product_Description": "MeadowCraft Tart Cherry Chia Bars 5pk",
            "Category": "Nutrition Bars",
            "Brand": "MeadowCraft",
            "Base_Price": 5.79,
            "Units_Per_Case": 8,
        },
    ]


def generate_pos_weekly_sales(
    output_path: Path,
    catalog: list[dict],
    weeks: list[str],
    retailers: list[str],
    regions: list[str],
    rng: random.Random,
    target_rows: int = 500,
) -> tuple[int, float]:
    """Generate 500 POS rows across 4 weeks, 3 retailers, 3 regions, and 15 SKUs."""
    # Build all (Week, Retailer, Region, SKU) combinations: 4 * 3 * 3 * 15 = 540
    all_combos = [
        (week, retailer, region, sku)
        for week in weeks
        for retailer in retailers
        for region in regions
        for sku in catalog
    ]
    # Sample exactly 500 combinations so the dataset has realistic regional distribution gaps
    # while keeping every week, retailer, and SKU well represented.
    selected_combos = rng.sample(all_combos, target_rows)
    selected_combos.sort(key=lambda item: (item[0], item[1], item[2], item[3]["SKU_ID"]))

    retailer_scale = {"Walmart": 1.45, "Kroger": 1.10, "Target": 0.90}
    fieldnames = [
        "Week_Ending",
        "Retailer",
        "Region",
        "SKU_ID",
        "UPC",
        "Dollar_Sales",
        "Unit_Sales",
        "TDPs",
        "Promo_Flag",
    ]

    total_dollars = 0.0
    with output_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()

        for week, retailer, region, sku in selected_combos:
            is_promo = rng.random() < 0.28
            promo_flag = "Y" if is_promo else "N"

            # Promotions boost unit velocity and slightly lower effective unit price
            base_units = rng.randint(180, 950)
            promo_lift = rng.uniform(1.25, 1.65) if is_promo else 1.0
            unit_sales = int(round(base_units * retailer_scale[retailer] * promo_lift))

            price_discount = rng.uniform(0.78, 0.88) if is_promo else rng.uniform(0.96, 1.04)
            dollar_sales = round(unit_sales * sku["Base_Price"] * price_discount, 2)
            tdps = round(rng.uniform(45.0, 210.0) * (1.15 if is_promo else 1.0), 1)

            total_dollars += dollar_sales
            writer.writerow(
                {
                    "Week_Ending": week,
                    "Retailer": retailer,
                    "Region": region,
                    "SKU_ID": sku["SKU_ID"],
                    "UPC": sku["UPC"],
                    "Dollar_Sales": f"{dollar_sales:.2f}",
                    "Unit_Sales": unit_sales,
                    "TDPs": f"{tdps:.1f}",
                    "Promo_Flag": promo_flag,
                }
            )

    return target_rows, round(total_dollars, 2)


def generate_product_master(output_path: Path, catalog: list[dict]) -> int:
    """Write 15 SKUs with intentional flaws: 3 stripped leading-zero UPCs + 1 duplicate row."""
    fieldnames = [
        "SKU_ID",
        "UPC",
        "Product_Description",
        "Category",
        "Brand",
        "Base_Price",
    ]

    rows = []
    for sku in catalog:
        upc = sku["UPC"]
        # Intentional Flaw #1: Strip leading '0' from the 3 UPCs that start with '0'
        # (simulates someone opening and saving a CSV in Excel as a numeric column).
        if upc.startswith("0"):
            upc = upc.lstrip("0")

        rows.append(
            {
                "SKU_ID": sku["SKU_ID"],
                "UPC": upc,
                "Product_Description": sku["Product_Description"],
                "Category": sku["Category"],
                "Brand": sku["Brand"],
                "Base_Price": f"{sku['Base_Price']:.2f}",
            }
        )

    # Intentional Flaw #2: Add 1 duplicate SKU row (creates fan-out risk during merges)
    duplicate_row = dict(rows[4])
    rows.insert(5, duplicate_row)

    with output_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)

    return len(rows)


def generate_client_shipments(
    output_path: Path,
    catalog: list[dict],
    weeks: list[str],
    rng: random.Random,
) -> tuple[int, float]:
    """Generate weekly shipment data using messy retailer abbreviations (WMT, TGT, KR)."""
    messy_retailer_map = {
        "Walmart": "WMT",
        "Target": "TGT",
        "Kroger": "KR",
    }
    fieldnames = [
        "Week_Ending",
        "Retailer_Abbrev",
        "SKU_ID",
        "UPC",
        "Shipped_Cases",
        "Shipped_Units",
        "Shipment_Dollars",
    ]

    row_count = 0
    total_shipment_dollars = 0.0
    with output_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()

        for week in weeks:
            for full_name, messy_abbrev in messy_retailer_map.items():
                for sku in catalog:
                    # ~90% of SKU-week-retailer combinations have an outbound shipment
                    if rng.random() < 0.10:
                        continue

                    cases = rng.randint(40, 260)
                    units = cases * sku["Units_Per_Case"]
                    # Wholesale invoice price is ~62% of retail MSRP
                    wholesale_unit_cost = sku["Base_Price"] * 0.62
                    shipment_dollars = round(units * wholesale_unit_cost, 2)

                    total_shipment_dollars += shipment_dollars
                    row_count += 1
                    writer.writerow(
                        {
                            "Week_Ending": week,
                            "Retailer_Abbrev": messy_abbrev,
                            "SKU_ID": sku["SKU_ID"],
                            "UPC": sku["UPC"],
                            "Shipped_Cases": cases,
                            "Shipped_Units": units,
                            "Shipment_Dollars": f"{shipment_dollars:.2f}",
                        }
                    )

    return row_count, round(total_shipment_dollars, 2)


def main() -> None:
    rng = random.Random(42)
    raw_dir = Path("raw_data")
    raw_dir.mkdir(parents=True, exist_ok=True)

    catalog = build_product_catalog()
    weeks = ["2026-11-07", "2026-11-14", "2026-11-21", "2026-11-28"]
    retailers = ["Walmart", "Target", "Kroger"]
    regions = ["Northeast", "Midwest", "West"]

    pos_path = raw_dir / "pos_weekly_sales.csv"
    master_path = raw_dir / "product_master.csv"
    shipments_path = raw_dir / "client_shipments.csv"

    pos_rows, pos_dollars = generate_pos_weekly_sales(
        pos_path, catalog, weeks, retailers, regions, rng, target_rows=500
    )
    master_rows = generate_product_master(master_path, catalog)
    ship_rows, ship_dollars = generate_client_shipments(
        shipments_path, catalog, weeks, rng
    )

    print(f"Created {pos_path}: {pos_rows} rows | Total Dollar Sales: ${pos_dollars:,.2f}")
    print(f"Created {master_path}: {master_rows} rows (15 unique SKUs + 1 duplicate)")
    print(f"Created {shipments_path}: {ship_rows} rows | Total Shipment Dollars: ${ship_dollars:,.2f}")


if __name__ == "__main__":
    main()

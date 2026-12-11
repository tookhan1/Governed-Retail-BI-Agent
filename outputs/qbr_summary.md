# QBR Exception Brief — 4-Week Synthetic CPG Performance

**Period Covered:** 2026-11-07 through 2026-11-28 (4 weeks)  
**Data Governance Audit:** 500 POS rows audited in DuckDB SQL; zero fan-out inflation; `Dollar_Sales` verified at **$1,762,681.87** (2 SQL join gates passed; 31 AI narrative claims verified).

---

## Executive Snapshot
- **Total POS Dollar Sales:** $1,762,681.87
- **Total POS Unit Sales:** 375,481 units
- **Total Client Shipments:** $822,434.03 (299,006 units)
- **Overall Unit Sell-Through (POS Units / Shipped Units):** 125.6%
- **Promo Velocity Lift:** Promotional observations averaged **+46.5%** more units and **+21.0%** more dollars per market-week than non-promo observations (**+9.5%** TDP lift).

---

## Agentic Root-Cause Insights (Verified Against DuckDB SQL)
- **Top Growth Driver (SKU-2001 — SunSip Blood Orange Sparkling Water 8pk):** POS sales rose **$30,689.03** (**+58.4%**) from $52,518.87 (Wks 1-2) to $83,207.90 (Wks 3-4), supported by promo observations shifting from 5 in H1 to 2 in H2.
- **Steepest Underperformer (SKU-2002 — SunSip Meyer Lemon Sparkling Water 8pk):** POS sales declined **$18,223.93** (**-23.2%**) from $78,642.61 (Wks 1-2) to $60,418.68 (Wks 3-4), coinciding with promo observations moving from 3 in H1 to 8 in H2.
- **Inventory Sell-Through Watch (Nutrition Bars):** Unit sell-through reached **166.7%** (126,650 POS units vs. 75,962 shipped units), signaling potential retail inventory drawdown if replenishment lags.

---

## 1. Retailer Performance & Shipments vs. POS Sell-Through
| Retailer | POS Dollars | POS Units | Ship Dollars | Ship Units | Unit Sell-Through % | POS / Ship $ |
| --- | --- | --- | --- | --- | --- | --- |
| Walmart | $719,404.80 | 155,633 | $291,024.81 | 104,334 | 149.2% | 2.47x |
| Kroger | $550,172.29 | 115,889 | $261,538.86 | 97,170 | 119.3% | 2.10x |
| Target | $493,104.78 | 103,959 | $269,870.36 | 97,502 | 106.6% | 1.83x |

---

## 2. Category Performance & Shipments vs. POS Sell-Through
| Category | POS Dollars | POS Units | Ship Dollars | Ship Units | Unit Sell-Through % | POS / Ship $ |
| --- | --- | --- | --- | --- | --- | --- |
| Nutrition Bars | $675,252.65 | 126,650 | $263,319.31 | 75,962 | 166.7% | 2.56x |
| Sparkling Beverages | $558,198.60 | 123,399 | $253,942.97 | 112,656 | 109.5% | 2.20x |
| Salty Snacks | $529,230.62 | 125,432 | $305,171.75 | 110,388 | 113.6% | 1.73x |

---

## 3. Promo vs. Non-Promo Lift
| Promo | Obs | Total POS $ | Total Units | Avg $ / Obs | Avg Units / Obs | Avg Retail Price | Avg TDPs |
| --- | --- | --- | --- | --- | --- | --- | --- |
| N | 367 | $1,225,261.39 | 245,274 | $3,338.59 | 668.3 | $5.00 | 130.6 |
| Y | 133 | $537,420.48 | 130,207 | $4,040.76 | 979.0 | $4.13 | 143.0 |

---

## 4. SKU Exception Flags (Weeks 3–4 vs. Weeks 1–2 Dollar Growth)

### Top 3 Growth Drivers
| SKU_ID | Description | Category | 4-Wk POS $ | Wks 1-2 $ | Wks 3-4 $ | H2 vs H1 $ | H2 vs H1 % |
| --- | --- | --- | --- | --- | --- | --- | --- |
| SKU-2001 | SunSip Blood Orange Sparkling Water 8pk | Sparkling Beverages | $135,726.77 | $52,518.87 | $83,207.90 | +$30,689.03 | +58.4% |
| SKU-2003 | SunSip Ginger Lime Prebiotic Soda 12oz 4pk | Sparkling Beverages | $158,954.82 | $65,120.93 | $93,833.89 | +$28,712.96 | +44.1% |
| SKU-3004 | MeadowCraft Maple Pecan Breakfast Biscuits 6pk | Nutrition Bars | $115,339.80 | $48,405.54 | $66,934.26 | +$18,528.72 | +38.3% |

### Bottom 3 Underperforming SKUs
| SKU_ID | Description | Category | 4-Wk POS $ | Wks 1-2 $ | Wks 3-4 $ | H2 vs H1 $ | H2 vs H1 % |
| --- | --- | --- | --- | --- | --- | --- | --- |
| SKU-2002 | SunSip Meyer Lemon Sparkling Water 8pk | Sparkling Beverages | $139,061.29 | $78,642.61 | $60,418.68 | -$18,223.93 | -23.2% |
| SKU-3005 | MeadowCraft Tart Cherry Chia Bars 5pk | Nutrition Bars | $150,907.73 | $81,603.55 | $69,304.18 | -$12,299.37 | -15.1% |
| SKU-1005 | MeadowCraft Rosemary Olive Oil Crackers 6oz | Salty Snacks | $118,774.25 | $65,408.75 | $53,365.50 | -$12,043.25 | -18.4% |

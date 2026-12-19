# 10-Minute Excel Dashboard Build Guide

Exact formulas to rebuild the interactive FAAC dashboard from scratch — or simply
open [`workbook/Nigeria_FAAC_Interactive_Dashboard.xlsx`](../workbook/Nigeria_FAAC_Interactive_Dashboard.xlsx),
which already implements every step below. To regenerate that workbook
programmatically, run `python3 scripts/build_interactive_dashboard.py`
(requires `openpyxl`).

The workbook has two tabs: **Data_Model** (verified historical figures + dynamic
FX formulas) and **Dashboard** (interactive dropdown, KPI cards and charts).

## Step 1: Build the Data_Model tab (cells A1:G8)

Enter the annual figures in columns A–E, then the dynamic formulas in F and G.
Column E (Tier Share) is 1.00 for all tiers combined; set it to a tier's share
(e.g. 0.52 for the Federal Government) to model a single tier.

| Row | A (Year) | B (Nominal FAAC ₦tn) | C (CBN FX) | D (Parallel FX) | E (Tier Share) | F (Active FX Rate) | G (USD-Equivalent FAAC $bn) |
|---|---|---:|---:|---:|---:|---|---|
| 2 | 2019 | 7.04 | 306.42 | 360.02 | 1.00 | `=IF(Dashboard!$B$6="Official (CBN)",C2,D2)` | `=(B2*1000*E2)/F2` |
| 3 | 2020 | 8.04 | 358.81 | 435.00 | 1.00 | `=IF(Dashboard!$B$6="Official (CBN)",C3,D3)` | `=(B3*1000*E3)/F3` |
| 4 | 2021 | 8.52 | 401.15 | 510.00 | 1.00 | `=IF(Dashboard!$B$6="Official (CBN)",C4,D4)` | `=(B4*1000*E4)/F4` |
| 5 | 2022 | 9.15 | 425.98 | 645.00 | 1.00 | `=IF(Dashboard!$B$6="Official (CBN)",C5,D5)` | `=(B5*1000*E5)/F5` |
| 6 | 2023 | 12.67 | 645.19 | 890.00 | 1.00 | `=IF(Dashboard!$B$6="Official (CBN)",C6,D6)` | `=(B6*1000*E6)/F6` |
| 7 | 2024 | 17.76 | 1478.90 | 1520.00 | 1.00 | `=IF(Dashboard!$B$6="Official (CBN)",C7,D7)` | `=(B7*1000*E7)/F7` |
| 8 | 2025 | 22.44 | 1517.09 | 1547.00 | 1.00 | `=IF(Dashboard!$B$6="Official (CBN)",C8,D8)` | `=(B8*1000*E8)/F8` |

**Interactive FX toggle:** on the Dashboard tab, select cell **B6**, go to
Data → Data Validation → List, and enter `Official (CBN),Parallel Market`.
Switching the dropdown recalculates every KPI card and chart automatically.

## Step 2: Dynamic KPI card formulas (Dashboard tab)

Helper cells hold the card values; link a rounded-rectangle shape to each one
(select the shape, then type `=` followed by the cell reference in the formula bar).

- **Card 1 — 2019 Total FAAC (helper C5):**
  `="₦" & TEXT(XLOOKUP(2019,Data_Model!A2:A8,Data_Model!B2:B8),"0.00") & " Trillion"`
- **Card 2 — 2025 Total FAAC (helper F5):**
  `="₦" & TEXT(XLOOKUP(2025,Data_Model!A2:A8,Data_Model!B2:B8),"0.00") & " Trillion"`
- **Card 3 — 2019 USD-equivalent value (helper J5):**
  `="$" & TEXT(INDEX(Data_Model!G2:G8,MATCH(2019,Data_Model!A2:A8,0)),"0.00") & " Billion"`
- **Card 4 — 2025 USD-equivalent value (helper N5):**
  `="$" & TEXT(INDEX(Data_Model!G2:G8,MATCH(2025,Data_Model!A2:A8,0)),"0.00") & " Billion"`
- **Dynamic subtitle — % change (helper N6):**
  `=TEXT((INDEX(Data_Model!G2:G8,MATCH(2025,Data_Model!A2:A8,0))-INDEX(Data_Model!G2:G8,MATCH(2019,Data_Model!A2:A8,0)))/INDEX(Data_Model!G2:G8,MATCH(2019,Data_Model!A2:A8,0)),"0.0%") & " change in USD-equivalent value at " & Dashboard!B6 & " rate"`

## Step 3: Charts

- **Combo chart (nominal naira vs USD-equivalent value):** select
  `Data_Model!A1:B8`, hold Ctrl and also select `Data_Model!G1:G8`.
  Insert → Recommended Charts → All Charts → Combo. Set nominal FAAC to
  Clustered Column (primary axis) and USD-equivalent FAAC to Line with Markers
  (secondary axis). Set the bars' Gap Width to 65%.
- **Purchasing-power benchmark chart:** build a 4-row mini-table —
  2019 CBN value of ₦700,000 (`=700000/Data_Model!C2` → $2,284),
  2019 parallel value (`=700000/Data_Model!D2` → $1,944),
  2025 CBN cost of $1,400 (`=1400*Data_Model!C8` → ₦2,123,926),
  2025 parallel cost of $1,400 (`=1400*Data_Model!D8` → ₦2,165,800) —
  then Insert → 2D Clustered Bar Chart and enable Data Labels → Outside End.

## Sources

National Bureau of Statistics (FAAC series), Office of the Accountant General
of the Federation (monthly FAAC distribution reports), Central Bank of Nigeria
(exchange-rate statistics), World Bank Open Data (official exchange rate, Nigeria).

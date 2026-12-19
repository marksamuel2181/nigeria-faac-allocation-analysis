# Nigeria FAAC Allocations Analysis: Nominal Growth vs USD-Equivalent Value (2019–2025)

**By [Mark Agbodesi Samuel CCSP](https://www.linkedin.com/in/mark-agbodesi-samuel-ccsp-015478116/)** — Business Analyst | MSc Business Analysis, Northumbria University | Customer Service Professional (CCSP) & Trainer

Nigeria's Federation Account Allocation Committee (FAAC) disbursements rose from **₦7.04 trillion in 2019** to **₦22.44 trillion in 2025** — a **218.8% nominal increase**. Yet converted at Central Bank of Nigeria (CBN) official exchange rates, the USD-equivalent value fell from **$22.98 billion** to **$14.79 billion**, a **35.6% decline**.

This project asks the question behind the headline: *what do those trillions actually buy?*

![FAAC analysis dashboard](images/faac-dashboard.jpg)

## Key findings

| Metric | 2019 | 2025 | Change |
|---|---:|---:|---:|
| Total FAAC allocation, nominal | ₦7.04tn | ₦22.44tn | +218.8% |
| CBN official FX rate, annual average | ₦306.42/$ | ₦1,517.09/$ | Naira value −79.8% |
| Parallel market FX rate, average | ₦360.02/$ | ₦1,547.00/$ | Naira value −76.7% |
| USD-equivalent FAAC value, official rate | $22.98bn | $14.79bn | −35.6% |
| Value of ₦700,000, official rate | $2,284 | $461 | −79.8% |
| Naira cost of $1,400, official rate | ₦428,988 | ₦2,123,926 | +395.1% |

## The full annual picture, 2019–2025

The endpoint comparison is only half the story. Across the full series, nominal
allocations rose every year, while USD-equivalent value fell almost every year —
bottoming out at **$12.01 billion in 2024** (−47.7% vs 2019) before partly
recovering to $14.79 billion in 2025 as nominal allocations jumped again.

| Year | Nominal FAAC (₦tn) | CBN official FX (₦/$) | Parallel FX (₦/$) | USD-equivalent, official ($bn) | USD-equivalent, parallel ($bn) |
|---|---:|---:|---:|---:|---:|
| 2019 | 7.04 | 306.42 | 360.02 | 22.98 | 19.55 |
| 2020 | 8.04 | 358.81 | 435.00 | 22.41 | 18.48 |
| 2021 | 8.52 | 401.15 | 510.00 | 21.24 | 16.71 |
| 2022 | 9.15 | 425.98 | 645.00 | 21.48 | 14.19 |
| 2023 | 12.67 | 645.19 | 890.00 | 19.64 | 14.24 |
| 2024 | 17.76 | 1,478.90 | 1,520.00 | 12.01 | 11.68 |
| 2025 | 22.44 | 1,517.09 | 1,547.00 | 14.79 | 14.51 |

## What's in this repository

- **`workbook/Nigeria_FAAC_Interactive_Dashboard.xlsx`** — the interactive dashboard. Switch the exchange-rate dropdown on the *Dashboard* sheet between **Official (CBN)** and **Parallel Market** and every KPI card and chart recalculates automatically.
- **`workbook/FAAC-Analysis-Dashboard-Mark-Agbodesi-Samuel.xlsx`** — the original published Excel dashboard with live formulas. Change an input on the *Data & Calculations* sheet and every derived figure updates.
- **`data/faac_annual_2019_2025.csv`** — the full annual series in open, machine-readable form.
- **`data/faac_summary_2019_2025.csv`** — the 2019 vs 2025 summary comparison.
- **`docs/excel-build-guide.md`** — the 10-minute build guide with the exact formulas, so anyone can rebuild the dashboard from scratch.
- **`scripts/build_interactive_dashboard.py`** — regenerates the interactive workbook programmatically (`python3 scripts/build_interactive_dashboard.py`, requires `openpyxl`).
- **`images/faac-dashboard.jpg`** — the dashboard as published.

## Method

1. **Scope with the W's** — What is being measured (nominal naira vs USD-equivalent external purchasing power), Who is affected (federal, state and local governments and citizens), Where (import-sensitive Nigeria), When (full-year 2019 baseline vs full-year 2025), and Why (whether higher allocations meant greater real delivery capacity).
2. **Gather and normalise** — 2019 FAAC from the National Bureau of Statistics (NBS) net series; 2025 compiled from monthly Office of the Accountant General of the Federation (OAGF) FAAC distribution reports; annual-average exchange rates from CBN statistics and parallel-market records.
3. **Convert** — USD-equivalent value = FAAC (₦) ÷ annual-average CBN official rate.
4. **Interpret honestly** — see limitations below.

## Limitations

- **Definitions:** FAAC totals can be presented gross or net of deductions, and include statutory allocations, VAT and derivation. The 2019 figure is the NBS net series; the 2025 figure is total disbursed from OAGF monthly reports. Exact percentages depend on a consistent definition; the direction of the finding is robust.
- **External vs domestic purchasing power:** USD conversion measures what allocations can buy in dollar-priced goods, equipment and obligations. It does not measure domestic purchasing power for salaries and local services, which needs CPI/deflator adjustment.
- **Annual averages:** Dividing annual totals by annual-average rates is an approximation. Monthly conversion — matching each disbursement to that month's rate — is the next iteration.

## Recommendations

1. Index capital budgets to real (FX- and inflation-adjusted) purchasing power, not nominal naira growth.
2. Prioritise domestic supply chains where imported inputs drive cost escalation.
3. Audit physical output per billion naira — roads, healthcare centres, school upgrades — not disbursement size.

## Read the full article

*The W's: The Greatest Asset of a Data Analyst*
- [LinkedIn](https://www.linkedin.com/pulse/ws-greatest-asset-data-analyst-mark-agbodesi-samuel-ccsp-lpcoe/)
- [Medium](https://medium.com/@marksamuel2181/the-ws-the-greatest-asset-of-a-data-analyst-4adb6dc41e50)

## Sources

- National Bureau of Statistics — FAAC 2019 series and monthly FAAC disbursement reports
- Office of the Accountant General of the Federation — monthly FAAC distribution reports, 2025
- Central Bank of Nigeria — exchange-rate statistics
- World Bank Open Data — official exchange rate, Nigeria

## Skills demonstrated

Business Analysis · Data Analysis · Microsoft Excel · Financial Analysis · Data Visualisation · Public Finance

---

*Questions or corrections welcome — open an issue or connect on [LinkedIn](https://www.linkedin.com/in/mark-agbodesi-samuel-ccsp-015478116/).*

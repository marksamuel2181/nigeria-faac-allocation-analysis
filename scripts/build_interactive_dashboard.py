"""Build Nigeria_FAAC_Interactive_Dashboard.xlsx.

Implements Mark Agbodesi Samuel's 10-minute Excel build guide:
a Data_Model sheet with the verified 2019-2025 annual series and dynamic
FX formulas, plus a Dashboard sheet with an Official (CBN) / Parallel
Market toggle (cell B6), KPI cards and charts that recalculate when the
toggle changes.

Requires: openpyxl
Usage:    python3 scripts/build_interactive_dashboard.py
"""

from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# year, nominal FAAC (NGN trillion), CBN official FX (NGN/USD), parallel FX (NGN/USD)
ANNUAL_SERIES = [
    (2019, 7.04, 306.42, 360.02),
    (2020, 8.04, 358.81, 435.00),
    (2021, 8.52, 401.15, 510.00),
    (2022, 9.15, 425.98, 645.00),
    (2023, 12.67, 645.19, 890.00),
    (2024, 17.76, 1478.90, 1520.00),
    (2025, 22.44, 1517.09, 1547.00),
]

NAVY = "0F2A44"
TEAL = "0E7C7B"
LIGHT = "EAF2F8"
WHITE = "FFFFFF"


def style_header(ws, row, cols):
    for col in range(1, cols + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = Font(bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def build(output_path: Path) -> None:
    wb = Workbook()

    # --- Data_Model -------------------------------------------------------
    dm = wb.active
    dm.title = "Data_Model"
    headers = [
        "Year",
        "Nominal FAAC (₦ trillion)",
        "CBN Official FX (₦/$)",
        "Parallel Market FX (₦/$)",
        "Tier Share (1.00 = all tiers)",
        "Active FX Rate (₦/$)",
        "USD-Equivalent FAAC ($ billion)",
    ]
    dm.append(headers)
    style_header(dm, 1, len(headers))
    dm.row_dimensions[1].height = 32

    for i, (year, nominal, cbn, parallel) in enumerate(ANNUAL_SERIES, start=2):
        dm.cell(row=i, column=1, value=year)
        dm.cell(row=i, column=2, value=nominal)
        dm.cell(row=i, column=3, value=cbn)
        dm.cell(row=i, column=4, value=parallel)
        dm.cell(row=i, column=5, value=1.00)
        dm.cell(row=i, column=6, value=f'=IF(Dashboard!$B$6="Official (CBN)",C{i},D{i})')
        dm.cell(row=i, column=7, value=f"=(B{i}*1000*E{i})/F{i}")
        for col in range(1, 8):
            dm.cell(row=i, column=col).alignment = Alignment(horizontal="center")
        dm.cell(row=i, column=2).number_format = "0.00"
        dm.cell(row=i, column=3).number_format = "#,##0.00"
        dm.cell(row=i, column=4).number_format = "#,##0.00"
        dm.cell(row=i, column=5).number_format = "0.00"
        dm.cell(row=i, column=6).number_format = "#,##0.00"
        dm.cell(row=i, column=7).number_format = "0.00"

    dm["A10"] = (
        "Sources: NBS FAAC series; OAGF monthly FAAC distribution reports; "
        "CBN exchange-rate statistics; World Bank Open Data. "
        "USD-equivalent = nominal FAAC (₦) / active FX rate; it measures external "
        "(USD) purchasing power, not domestic CPI-adjusted purchasing power."
    )
    dm.merge_cells("A10:G12")
    dm["A10"].alignment = Alignment(wrap_text=True, vertical="top")
    dm["A10"].font = Font(italic=True, size=9)
    for col, width in enumerate([10, 24, 22, 24, 26, 20, 30], start=1):
        dm.column_dimensions[get_column_letter(col)].width = width
    dm.freeze_panes = "A2"
    dm.sheet_properties.pageSetUpPr.fitToPage = True

    # --- Dashboard --------------------------------------------------------
    db = wb.create_sheet("Dashboard")
    db.merge_cells("A1:N1")
    db["A1"] = "NIGERIA FAAC ALLOCATION ANALYSIS (2019–2025)"
    db["A1"].font = Font(bold=True, size=16, color=NAVY)
    db.merge_cells("A2:N2")
    db["A2"] = (
        "Nominal naira growth vs USD-equivalent value  •  "
        "Analysis by Mark Agbodesi Samuel  •  Sources: NBS, OAGF, CBN, World Bank"
    )
    db["A2"].font = Font(italic=True, size=10, color="44546A")

    # KPI labels (row 4) and helper-cell values (row 5), per the build guide.
    kpis = [
        ("C", "2019 Total FAAC",
         '="₦" & TEXT(XLOOKUP(2019,Data_Model!A2:A8,Data_Model!B2:B8),"0.00") & " Trillion"'),
        ("F", "2025 Total FAAC",
         '="₦" & TEXT(XLOOKUP(2025,Data_Model!A2:A8,Data_Model!B2:B8),"0.00") & " Trillion"'),
        ("J", "2019 USD-Equivalent Value",
         '="$" & TEXT(INDEX(Data_Model!G2:G8,MATCH(2019,Data_Model!A2:A8,0)),"0.00") & " Billion"'),
        ("N", "2025 USD-Equivalent Value",
         '="$" & TEXT(INDEX(Data_Model!G2:G8,MATCH(2025,Data_Model!A2:A8,0)),"0.00") & " Billion"'),
    ]
    for col, label, formula in kpis:
        label_cell = db[f"{col}4"]
        label_cell.value = label
        label_cell.font = Font(bold=True, size=10, color=WHITE)
        label_cell.fill = PatternFill("solid", fgColor=TEAL)
        label_cell.alignment = Alignment(horizontal="center", wrap_text=True)
        value_cell = db[f"{col}5"]
        value_cell.value = formula
        value_cell.font = Font(bold=True, size=13, color=NAVY)
        value_cell.fill = PatternFill("solid", fgColor=LIGHT)
        value_cell.alignment = Alignment(horizontal="center")
    db.row_dimensions[4].height = 28

    # Dynamic subtitle: % change in USD-equivalent value at the active rate.
    db["N6"] = (
        '=TEXT((INDEX(Data_Model!G2:G8,MATCH(2025,Data_Model!A2:A8,0))'
        '-INDEX(Data_Model!G2:G8,MATCH(2019,Data_Model!A2:A8,0)))'
        '/INDEX(Data_Model!G2:G8,MATCH(2019,Data_Model!A2:A8,0)),"0.0%")'
        ' & " change in USD-equivalent value at " & Dashboard!B6 & " rate"'
    )
    db["N6"].font = Font(bold=True, size=10, color="C00000")
    db["N6"].alignment = Alignment(horizontal="center", wrap_text=True)

    # Interactive FX toggle (B6), per the build guide.
    db["A6"] = "Exchange-rate basis:"
    db["A6"].font = Font(bold=True, color=NAVY)
    db["B6"] = "Official (CBN)"
    db["B6"].font = Font(bold=True, color=NAVY)
    db["B6"].fill = PatternFill("solid", fgColor="FFF2CC")
    db["B6"].alignment = Alignment(horizontal="center")
    toggle = DataValidation(
        type="list",
        formula1='"Official (CBN),Parallel Market"',
        allow_blank=False,
        showDropDown=False,
        promptTitle="Exchange-rate basis",
        prompt="Switch between the CBN official rate and the parallel market rate. "
               "Every KPI and chart recalculates automatically.",
    )
    db.add_data_validation(toggle)
    toggle.add(db["B6"])
    db.merge_cells("C6:K6")
    db["C6"] = "← Switch the dropdown: every KPI card and chart recalculates automatically."
    db["C6"].font = Font(italic=True, size=9, color="44546A")

    # Annual table mirroring Data_Model (live formulas).
    db["A8"] = "Annual series (live from Data_Model)"
    db["A8"].font = Font(bold=True, size=11, color=NAVY)
    table_headers = ["Year", "Nominal FAAC (₦tn)", "Active FX (₦/$)",
                     "USD-Equivalent FAAC ($bn)"]
    for col, header in enumerate(table_headers, start=1):
        db.cell(row=9, column=col, value=header)
    style_header(db, 9, len(table_headers))
    for i in range(7):
        row = 10 + i
        src = 2 + i
        db.cell(row=row, column=1, value=f"=Data_Model!A{src}")
        db.cell(row=row, column=2, value=f"=Data_Model!B{src}")
        db.cell(row=row, column=3, value=f"=Data_Model!F{src}")
        db.cell(row=row, column=4, value=f"=Data_Model!G{src}")
        for col in range(1, 5):
            db.cell(row=row, column=col).alignment = Alignment(horizontal="center")
        db.cell(row=row, column=2).number_format = "0.00"
        db.cell(row=row, column=3).number_format = "#,##0.00"
        db.cell(row=row, column=4).number_format = "0.00"

    # Purchasing-power benchmark mini-table (per the build guide, Step 3).
    bench_row = 19
    db.cell(row=bench_row, column=1, value="Purchasing-power benchmarks").font = Font(
        bold=True, size=11, color=NAVY)
    benchmarks = [
        ("Value of ₦700,000 in 2019 (CBN official)", "=700000/Data_Model!C2", '"$"#,##0'),
        ("Value of ₦700,000 in 2019 (parallel)", "=700000/Data_Model!D2", '"$"#,##0'),
        ("Naira cost of $1,400 in 2025 (CBN official)", "=1400*Data_Model!C8", '"₦"#,##0'),
        ("Naira cost of $1,400 in 2025 (parallel)", "=1400*Data_Model!D8", '"₦"#,##0'),
    ]
    for i, (label, formula, fmt) in enumerate(benchmarks):
        row = bench_row + 1 + i
        db.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
        db.cell(row=row, column=1, value=label)
        value = db.cell(row=row, column=4, value=formula)
        value.number_format = fmt
        value.font = Font(bold=True, color=NAVY)
        value.alignment = Alignment(horizontal="right")

    db.merge_cells("A25:N28")
    db["A25"] = (
        "Method & limitations: USD-equivalent value = FAAC (₦) ÷ annual-average exchange rate. "
        "This measures external (USD) purchasing power, not domestic CPI-adjusted purchasing power. "
        "FAAC totals can be presented gross or net of deductions across official series, so definitions "
        "must be stated for like-for-like comparison. Monthly conversion is the next iteration."
    )
    db["A25"].alignment = Alignment(wrap_text=True, vertical="top")
    db["A25"].font = Font(italic=True, size=9)

    for col in range(1, 15):
        db.column_dimensions[get_column_letter(col)].width = 13
    db.column_dimensions["A"].width = 22
    db.column_dimensions["B"].width = 20
    db.sheet_properties.pageSetUpPr.fitToPage = True
    db.page_setup.orientation = "landscape"
    db.page_setup.fitToWidth = 1
    db.page_setup.fitToHeight = 1
    db.print_title_rows = "1:2"

    # --- Charts -----------------------------------------------------------
    # Left combo chart: nominal naira columns (primary) + USD line (secondary).
    bars = BarChart()
    bars.type = "col"
    bars.title = "Nominal FAAC (₦tn) vs USD-Equivalent Value ($bn)"
    bars.y_axis.title = "Nominal FAAC (₦ trillion)"
    bars.x_axis.title = "Year"
    bars.gapWidth = 65
    nominal = Reference(dm, min_col=2, min_row=1, max_row=8)
    years = Reference(dm, min_col=1, min_row=2, max_row=8)
    bars.add_data(nominal, titles_from_data=True)
    bars.set_categories(years)
    bars.shape = 4
    bars.height = 8
    bars.width = 15

    line = LineChart()
    usd = Reference(dm, min_col=7, min_row=1, max_row=8)
    line.add_data(usd, titles_from_data=True)
    line.y_axis.axId = 200
    line.y_axis.title = "USD-equivalent FAAC ($ billion)"
    line.series[0].marker.symbol = "circle"
    line.series[0].smooth = False
    bars += line
    db.add_chart(bars, "F8")

    # Right benchmark bar chart.
    bench_chart = BarChart()
    bench_chart.type = "bar"
    bench_chart.title = "Purchasing-Power Benchmarks (2019 vs 2025)"
    bench_values = Reference(db, min_col=4, min_row=bench_row, max_row=bench_row + 4)
    bench_labels = Reference(db, min_col=1, min_row=bench_row + 1, max_row=bench_row + 4)
    bench_chart.add_data(bench_values, titles_from_data=True)
    bench_chart.set_categories(bench_labels)
    bench_chart.dataLabels = DataLabelList()
    bench_chart.dataLabels.showVal = True
    bench_chart.legend = None
    bench_chart.height = 8
    bench_chart.width = 15
    db.add_chart(bench_chart, "F24")

    wb.active = wb["Dashboard"]
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"Wrote {output_path}")


if __name__ == "__main__":
    repo_root = Path(__file__).resolve().parent.parent
    build(repo_root / "workbook" / "Nigeria_FAAC_Interactive_Dashboard.xlsx")

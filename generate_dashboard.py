from pathlib import Path
import csv
from datetime import datetime

from openpyxl import Workbook
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles import (
    Alignment, Border, Font, PatternFill, Side
)
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins

BASE = Path(__file__).resolve().parent
NAVY = "14243A"
NAVY_DARK = "0B1728"
TEAL = "12B8A6"
TEAL_DARK = "0D9488"
PALE = "EAF3F5"
PALE_BLUE = "E7EEF5"
WHITE = "FFFFFF"
INK = "203247"
MUTED = "64748B"
BORDER = "D7E2EA"
GREEN = "8AA64F"

with (BASE / "sales_data.csv").open(newline="", encoding="utf-8") as handle:
    data = list(csv.DictReader(handle))

wb = Workbook()
sales = wb.active
sales.title = "Sales Data"
headers = [
    "Order Date", "Order ID", "Region", "State", "Channel", "Category",
    "Product", "Units", "Unit Price", "Unit Cost", "Revenue", "Total Cost",
    "Profit", "Profit Margin", "Payment"
]
sales.append(headers)

for row_num, item in enumerate(data, 2):
    values = [
        datetime.strptime(item["Order_Date"], "%Y-%m-%d"),
        item["Order_ID"], item["Region"], item["State"], item["Sales_Channel"],
        item["Category"], item["Product"], int(item["Units_Sold"]),
        float(item["Unit_Price"]), float(item["Unit_Cost"])
    ]
    for col_num, value in enumerate(values, 1):
        sales.cell(row_num, col_num, value)
    sales.cell(row_num, 11, f"=H{row_num}*I{row_num}")
    sales.cell(row_num, 12, f"=H{row_num}*J{row_num}")
    sales.cell(row_num, 13, f"=K{row_num}-L{row_num}")
    sales.cell(row_num, 14, f"=IFERROR(M{row_num}/K{row_num},0)")
    sales.cell(row_num, 15, item["Payment_Mode"])

last_row = sales.max_row
for cell in sales[1]:
    cell.fill = PatternFill("solid", fgColor=NAVY)
    cell.font = Font(name="Aptos", color=WHITE, bold=True, size=10)
    cell.alignment = Alignment(horizontal="center", vertical="center")
sales.row_dimensions[1].height = 30
widths = [15, 15, 13, 17, 17, 19, 23, 10, 14, 14, 16, 16, 16, 15, 16]
for index, width in enumerate(widths, 1):
    sales.column_dimensions[get_column_letter(index)].width = width
for row_num in range(2, last_row + 1):
    sales.cell(row_num, 1).number_format = "dd-mmm-yyyy"
    for col_num in (9, 10, 11, 12, 13):
        sales.cell(row_num, col_num).number_format = '₹#,##0.00'
    sales.cell(row_num, 14).number_format = "0.0%"
    for cell in sales[row_num]:
        cell.font = Font(name="Aptos", size=10, color=INK)
        cell.alignment = Alignment(vertical="center")
table = Table(displayName="SalesTable", ref=f"A1:O{last_row}")
table.tableStyleInfo = TableStyleInfo(
    name="TableStyleMedium2", showFirstColumn=False,
    showLastColumn=False, showRowStripes=True, showColumnStripes=False
)
sales.add_table(table)
sales.freeze_panes = "A2"
sales.sheet_view.showGridLines = False
sales.sheet_view.zoomScale = 90
sales.conditional_formatting.add(
    f"M2:M{last_row}",
    DataBarRule(start_type="min", end_type="max", color=TEAL)
)
sales.auto_filter.ref = f"A1:O{last_row}"

analysis = wb.create_sheet("Analysis")
analysis.append([
    "Month", "Revenue", "Profit", "Units Sold", "",
    "Region", "Revenue", "Profit", "", "Category", "Revenue"
])
for month in range(1, 13):
    r = month + 1
    analysis.cell(r, 1, f'=TEXT(DATE(2025,{month},1),"mmm")')
    analysis.cell(r, 2, f'=SUMIFS(\'Sales Data\'!$K$2:$K${last_row},\'Sales Data\'!$A$2:$A${last_row},">="&DATE(2025,{month},1),\'Sales Data\'!$A$2:$A${last_row},"<"&EDATE(DATE(2025,{month},1),1))')
    analysis.cell(r, 3, f'=SUMIFS(\'Sales Data\'!$M$2:$M${last_row},\'Sales Data\'!$A$2:$A${last_row},">="&DATE(2025,{month},1),\'Sales Data\'!$A$2:$A${last_row},"<"&EDATE(DATE(2025,{month},1),1))')
    analysis.cell(r, 4, f'=SUMIFS(\'Sales Data\'!$H$2:$H${last_row},\'Sales Data\'!$A$2:$A${last_row},">="&DATE(2025,{month},1),\'Sales Data\'!$A$2:$A${last_row},"<"&EDATE(DATE(2025,{month},1),1))')
for r, name in enumerate(["North", "South", "East", "West"], 2):
    analysis.cell(r, 6, name)
    analysis.cell(r, 7, f"=SUMIF('Sales Data'!$C$2:$C${last_row},F{r},'Sales Data'!$K$2:$K${last_row})")
    analysis.cell(r, 8, f"=SUMIF('Sales Data'!$C$2:$C${last_row},F{r},'Sales Data'!$M$2:$M${last_row})")
for r, name in enumerate(["Electronics", "Furniture", "Office Supplies", "Accessories"], 2):
    analysis.cell(r, 10, name)
    analysis.cell(r, 11, f"=SUMIF('Sales Data'!$F$2:$F${last_row},J{r},'Sales Data'!$K$2:$K${last_row})")
for cell in analysis[1]:
    cell.fill = PatternFill("solid", fgColor=NAVY)
    cell.font = Font(name="Aptos", color=WHITE, bold=True)
    cell.alignment = Alignment(horizontal="center")
for col in range(1, 12):
    analysis.column_dimensions[get_column_letter(col)].width = 21
analysis.sheet_view.showGridLines = False
analysis.freeze_panes = "A2"
for row in analysis.iter_rows(min_row=2):
    for cell in row:
        cell.font = Font(name="Aptos", color=INK, size=10)
for row in range(2, 14):
    for col in (2, 3, 7, 8, 11):
        analysis.cell(row, col).number_format = '₹#,##0'
    analysis.cell(row, 4).number_format = '#,##0'

dashboard = wb.create_sheet("Dashboard", 0)
dashboard.sheet_view.showGridLines = False
dashboard.sheet_view.zoomScale = 85
dashboard.sheet_properties.tabColor = TEAL
sales.sheet_properties.tabColor = "64748B"
analysis.sheet_properties.tabColor = "8AA64F"

# Premium title area
dashboard.merge_cells("A1:O2")
title = dashboard["A1"]
title.value = "SALES PERFORMANCE DASHBOARD"
title.fill = PatternFill("solid", fgColor=NAVY_DARK)
title.font = Font(name="Aptos Display", size=23, bold=True, color=WHITE)
title.alignment = Alignment(horizontal="left", vertical="center", indent=1)
dashboard.merge_cells("A3:O3")
subtitle = dashboard["A3"]
subtitle.value = "EXECUTIVE OVERVIEW  |  FY 2025  |  FICTIONAL RETAIL DATASET"
subtitle.fill = PatternFill("solid", fgColor=NAVY)
subtitle.font = Font(name="Aptos", size=9, bold=True, color="B8D7E0")
subtitle.alignment = Alignment(horizontal="left", vertical="center", indent=2)
dashboard.row_dimensions[1].height = 25
dashboard.row_dimensions[2].height = 18
dashboard.row_dimensions[3].height = 24

# Five consistently sized KPI cards. Keep the first value in A5 for validation.
kpis = [
    ("TOTAL REVENUE", f"=SUM('Sales Data'!K2:K{last_row})", '₹#,##0'),
    ("TOTAL PROFIT", f"=SUM('Sales Data'!M2:M{last_row})", '₹#,##0'),
    ("TOTAL ORDERS", f"=COUNTA('Sales Data'!B2:B{last_row})", '#,##0'),
    ("UNITS SOLD", f"=SUM('Sales Data'!H2:H{last_row})", '#,##0'),
    ("PROFIT MARGIN", f"=IFERROR(SUM('Sales Data'!M2:M{last_row})/SUM('Sales Data'!K2:K{last_row}),0)", '0.0%')
]
starts = [1, 4, 7, 10, 13]
for (label, formula, number_format), start_col in zip(kpis, starts):
    end_col = start_col + 2
    dashboard.merge_cells(start_row=4, start_column=start_col, end_row=4, end_column=end_col)
    dashboard.merge_cells(start_row=5, start_column=start_col, end_row=6, end_column=end_col)
    label_cell = dashboard.cell(4, start_col, label)
    label_cell.fill = PatternFill("solid", fgColor=TEAL_DARK)
    label_cell.font = Font(name="Aptos", size=9, bold=True, color=WHITE)
    label_cell.alignment = Alignment(horizontal="center", vertical="center")
    value_cell = dashboard.cell(5, start_col, formula)
    value_cell.fill = PatternFill("solid", fgColor=PALE)
    value_cell.font = Font(name="Aptos Display", size=19, bold=True, color=NAVY)
    value_cell.alignment = Alignment(horizontal="center", vertical="center")
    value_cell.number_format = number_format
    for row in range(4, 7):
        for col in range(start_col, end_col + 1):
            dashboard.cell(row, col).border = Border(
                left=Side(style="thin", color=WHITE),
                right=Side(style="thin", color=WHITE),
                top=Side(style="thin", color=WHITE),
                bottom=Side(style="thin", color=WHITE)
            )
dashboard.row_dimensions[4].height = 23
dashboard.row_dimensions[5].height = 25
dashboard.row_dimensions[6].height = 18
for col in range(1, 16):
    dashboard.column_dimensions[get_column_letter(col)].width = 12.5

# Section headings
for cell_range, label in [
    ("A8:G8", "MONTHLY PERFORMANCE"),
    ("I8:O8", "REGIONAL PERFORMANCE"),
    ("A26:G26", "CATEGORY PERFORMANCE"),
    ("I26:O26", "PROJECT NOTES & SCOPE")
]:
    dashboard.merge_cells(cell_range)
    cell = dashboard[cell_range.split(":")[0]]
    cell.value = label
    cell.fill = PatternFill("solid", fgColor=NAVY)
    cell.font = Font(name="Aptos", size=10, bold=True, color=WHITE)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
dashboard.row_dimensions[8].height = 24
dashboard.row_dimensions[26].height = 24

# Charts use consistent sizing, restrained colors and clean legends.
monthly = LineChart()
monthly.title = "Revenue and Profit by Month"
monthly.style = 13
monthly.height = 8.2
monthly.width = 16.8
monthly.legend.position = "b"
monthly.y_axis.title = "Amount (INR)"
monthly.x_axis.title = "Month"
monthly.add_data(Reference(analysis, min_col=2, max_col=3, min_row=1, max_row=13), titles_from_data=True)
monthly.set_categories(Reference(analysis, min_col=1, min_row=2, max_row=13))
monthly.display_blanks = "zero"
monthly.smooth = False
dashboard.add_chart(monthly, "A9")

region = BarChart()
region.type = "bar"
region.style = 13
region.title = "Revenue by Region"
region.height = 8.2
region.width = 16.8
region.legend = None
region.x_axis.title = "Revenue (INR)"
region.add_data(Reference(analysis, min_col=7, min_row=1, max_row=5), titles_from_data=True)
region.set_categories(Reference(analysis, min_col=6, min_row=2, max_row=5))
dashboard.add_chart(region, "I9")

category = BarChart()
category.type = "col"
category.style = 13
category.title = "Revenue by Product Category"
category.height = 8.2
category.width = 16.8
category.legend = None
category.y_axis.title = "Revenue (INR)"
category.add_data(Reference(analysis, min_col=11, min_row=1, max_row=5), titles_from_data=True)
category.set_categories(Reference(analysis, min_col=10, min_row=2, max_row=5))
dashboard.add_chart(category, "A27")

# Scope and reading guide
dashboard.merge_cells("I27:O27")
dashboard["I27"] = "PROJECT SCOPE"
dashboard["I27"].font = Font(name="Aptos", size=10, bold=True, color=TEAL_DARK)
dashboard["I27"].alignment = Alignment(vertical="center")
notes = [
    ("DATASET", "144 fictional sales orders | FY 2025"),
    ("COVERAGE", "Monthly, regional and category performance"),
    ("METRICS", "Revenue, cost, profit, orders and units"),
    ("TOOLS", "Excel dashboard, Python automation and SQL"),
    ("IMPORTANT", "Illustrative data only; not actual company results.")
]
for idx, (heading, detail) in enumerate(notes, 28):
    dashboard.merge_cells(start_row=idx, start_column=9, end_row=idx, end_column=10)
    dashboard.merge_cells(start_row=idx, start_column=11, end_row=idx, end_column=15)
    left = dashboard.cell(idx, 9, heading)
    left.fill = PatternFill("solid", fgColor=PALE_BLUE)
    left.font = Font(name="Aptos", size=9, bold=True, color=NAVY)
    left.alignment = Alignment(vertical="center", indent=1)
    right = dashboard.cell(idx, 11, detail)
    right.fill = PatternFill("solid", fgColor="F5F8FA")
    right.font = Font(name="Aptos", size=9, color=INK)
    right.alignment = Alignment(vertical="center", wrap_text=True, indent=1)
    dashboard.row_dimensions[idx].height = 31
    for col in range(9, 16):
        dashboard.cell(idx, col).border = Border(bottom=Side(style="hair", color=BORDER))

dashboard.freeze_panes = "A4"
dashboard.sheet_properties.pageSetUpPr.fitToPage = True
dashboard.page_setup.orientation = "landscape"
dashboard.page_setup.paperSize = dashboard.PAPERSIZE_A3
dashboard.page_setup.fitToWidth = 1
dashboard.page_setup.fitToHeight = 1
dashboard.page_margins = PageMargins(left=0.25, right=0.25, top=0.4, bottom=0.4, header=0.15, footer=0.15)
dashboard.print_area = "A1:O44"
dashboard.sheet_view.selection[0].activeCell = "A1"
dashboard.sheet_view.selection[0].sqref = "A1"

try:
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
except AttributeError:
    pass

output = BASE / "Sales_Performance_Analysis_Dashboard.xlsx"
wb.save(output)
print(f"Created {output} with {len(data)} records and 5 KPI cards")

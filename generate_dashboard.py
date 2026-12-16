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

# Full-sheet executive dashboard: consistent 19-column grid, large KPI cards and
# four balanced charts. The data and calculation logic above remain unchanged.
dashboard.sheet_view.showGridLines = False
dashboard.sheet_view.zoomScale = 75
dashboard.sheet_properties.tabColor = TEAL
sales.sheet_properties.tabColor = "64748B"
analysis.sheet_properties.tabColor = "8AA64F"

for col in range(1, 20):
    dashboard.column_dimensions[get_column_letter(col)].width = 12.8
for row in range(1, 51):
    dashboard.row_dimensions[row].height = 22
for row in range(1, 3):
    dashboard.row_dimensions[row].height = 27
dashboard.row_dimensions[3].height = 24

# Canvas background and title band
for row in dashboard.iter_rows(min_row=1, max_row=50, min_col=1, max_col=19):
    for cell in row:
        cell.fill = PatternFill("solid", fgColor="F3F6FA")
dashboard.merge_cells("A1:S2")
dashboard["A1"] = "SALES PERFORMANCE DASHBOARD"
dashboard["A1"].fill = PatternFill("solid", fgColor=NAVY_DARK)
dashboard["A1"].font = Font(name="Aptos Display", size=24, bold=True, color=WHITE)
dashboard["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
dashboard.merge_cells("A3:S3")
dashboard["A3"] = "EXECUTIVE OVERVIEW     |     FY 2025     |     RETAIL SALES PERFORMANCE"
dashboard["A3"].fill = PatternFill("solid", fgColor=NAVY)
dashboard["A3"].font = Font(name="Aptos", size=10, bold=True, color="C6D8E5")
dashboard["A3"].alignment = Alignment(horizontal="left", vertical="center", indent=2)

# KPI cards: equal width, clear label/value hierarchy and whitespace gutters.
kpis = [
    ("TOTAL REVENUE", f"=SUM('Sales Data'!K2:K{last_row})", '₹#,##0'),
    ("TOTAL PROFIT", f"=SUM('Sales Data'!M2:M{last_row})", '₹#,##0'),
    ("TOTAL ORDERS", f"=COUNTA('Sales Data'!B2:B{last_row})", '#,##0'),
    ("UNITS SOLD", f"=SUM('Sales Data'!H2:H{last_row})", '#,##0'),
    ("PROFIT MARGIN", f"=IFERROR(SUM('Sales Data'!M2:M{last_row})/SUM('Sales Data'!K2:K{last_row}),0)", '0.0%')
]
starts = [1, 5, 9, 13, 17]
for (label, formula, number_format), start_col in zip(kpis, starts):
    end_col = start_col + 2
    dashboard.merge_cells(start_row=4, start_column=start_col, end_row=4, end_column=end_col)
    dashboard.merge_cells(start_row=5, start_column=start_col, end_row=6, end_column=end_col)
    label_cell = dashboard.cell(4, start_col, label)
    label_cell.fill = PatternFill("solid", fgColor=TEAL_DARK)
    label_cell.font = Font(name="Aptos", size=9, bold=True, color=WHITE)
    label_cell.alignment = Alignment(horizontal="center", vertical="center")
    value_cell = dashboard.cell(5, start_col, formula)
    value_cell.fill = PatternFill("solid", fgColor=WHITE)
    value_cell.font = Font(name="Aptos Display", size=20, bold=True, color=NAVY)
    value_cell.alignment = Alignment(horizontal="center", vertical="center")
    value_cell.number_format = number_format
    for rr in range(4, 7):
        for cc in range(start_col, end_col + 1):
            dashboard.cell(rr, cc).border = Border(
                left=Side(style="medium", color="F3F6FA"),
                right=Side(style="medium", color="F3F6FA"),
                top=Side(style="medium", color="F3F6FA"),
                bottom=Side(style="medium", color="F3F6FA")
            )
dashboard.row_dimensions[5].height = 25
dashboard.row_dimensions[6].height = 29
dashboard.row_dimensions[7].height = 18

# Section headers above each chart zone
for cell_range, label in [
    ("A9:I9", "01  |  MONTHLY SALES TREND"),
    ("K9:S9", "02  |  REGIONAL PERFORMANCE"),
    ("A28:I28", "03  |  CATEGORY CONTRIBUTION"),
    ("K28:S28", "04  |  PROFIT BY REGION")
]:
    dashboard.merge_cells(cell_range)
    cell = dashboard[cell_range.split(":")[0]]
    cell.value = label
    cell.fill = PatternFill("solid", fgColor=NAVY)
    cell.font = Font(name="Aptos", size=10, bold=True, color=WHITE)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
for rr in (9, 28):
    dashboard.row_dimensions[rr].height = 25

# Chart 1: monthly revenue and profit
monthly = LineChart()
monthly.title = "Monthly Revenue vs Profit"
monthly.style = 13
monthly.height = 8.4
monthly.width = 18.2
monthly.legend.position = "t"
monthly.y_axis.title = "Amount (INR)"
monthly.x_axis.title = "Month"
monthly.x_axis.tickLblPos = "low"
monthly.x_axis.tickLblSkip = 1
monthly.y_axis.tickLblPos = "nextTo"
monthly.add_data(Reference(analysis, min_col=2, max_col=3, min_row=1, max_row=13), titles_from_data=True)
monthly.set_categories(Reference(analysis, min_col=1, min_row=2, max_row=13))
monthly.display_blanks = "zero"
monthly.smooth = False
dashboard.add_chart(monthly, "A10")

# Chart 2: regional revenue
region = BarChart()
region.type = "bar"
region.style = 13
region.title = "Revenue by Region"
region.height = 8.4
region.width = 18.2
region.legend = None
region.x_axis.title = "Revenue (INR)"
region.y_axis.tickLblPos = "low"
region.y_axis.tickLblSkip = 1
region.dLbls = DataLabelList()
region.dLbls.showVal = True
region.add_data(Reference(analysis, min_col=7, min_row=1, max_row=5), titles_from_data=True)
region.set_categories(Reference(analysis, min_col=6, min_row=2, max_row=5))
dashboard.add_chart(region, "K10")

# Chart 3: category revenue
category = BarChart()
category.type = "col"
category.style = 13
category.title = "Revenue by Product Category"
category.height = 8.4
category.width = 18.2
category.legend = None
category.y_axis.title = "Revenue (INR)"
category.x_axis.tickLblPos = "low"
category.x_axis.tickLblSkip = 1
category.dLbls = DataLabelList()
category.dLbls.showVal = True
category.add_data(Reference(analysis, min_col=11, min_row=1, max_row=5), titles_from_data=True)
category.set_categories(Reference(analysis, min_col=10, min_row=2, max_row=5))
dashboard.add_chart(category, "A29")

# Chart 4: regional profit, using the existing Analysis summary
profit_region = BarChart()
profit_region.type = "bar"
profit_region.style = 13
profit_region.title = "Profit by Region"
profit_region.height = 8.4
profit_region.width = 18.2
profit_region.legend = None
profit_region.x_axis.title = "Profit (INR)"
profit_region.y_axis.tickLblPos = "low"
profit_region.y_axis.tickLblSkip = 1
profit_region.dLbls = DataLabelList()
profit_region.dLbls.showVal = True
profit_region.add_data(Reference(analysis, min_col=8, min_row=1, max_row=5), titles_from_data=True)
profit_region.set_categories(Reference(analysis, min_col=6, min_row=2, max_row=5))
dashboard.add_chart(profit_region, "K29")

# Footer: scope and honest sample-data disclosure
dashboard.merge_cells("A48:S48")
dashboard["A48"] = "DATA NOTE  |  144 fictional sample orders from FY 2025  |  Illustrative portfolio project — not actual company performance"
dashboard["A48"].fill = PatternFill("solid", fgColor=NAVY_DARK)
dashboard["A48"].font = Font(name="Aptos", size=9, color="D7E5EE", italic=True)
dashboard["A48"].alignment = Alignment(horizontal="center", vertical="center")
dashboard.row_dimensions[48].height = 27

dashboard.freeze_panes = "A5"
dashboard.sheet_properties.pageSetUpPr.fitToPage = True
dashboard.page_setup.orientation = "landscape"
dashboard.page_setup.paperSize = dashboard.PAPERSIZE_A3
dashboard.page_setup.fitToWidth = 1
dashboard.page_setup.fitToHeight = 1
dashboard.page_margins = PageMargins(left=0.2, right=0.2, top=0.25, bottom=0.25, header=0.1, footer=0.1)
dashboard.print_area = "A1:S48"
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

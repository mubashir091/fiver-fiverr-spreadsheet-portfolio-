import csv
from pathlib import Path
from datetime import datetime, date
from collections import defaultdict

from openpyxl import Workbook, load_workbook
from openpyxl.styles import (
    Font, PatternFill, Border, Side, Alignment
)
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter


# =========================================================
# PATHS
# =========================================================

BASE_DIR = Path(__file__).resolve().parent
DATA_FILE = BASE_DIR / "sample_data" / "sales.csv"
OUTPUT_DIR = BASE_DIR / "output"
OUTPUT_DIR.mkdir(exist_ok=True)

OUTPUT_FILE = OUTPUT_DIR / "sales_performance_dashboard_v2.xlsx"


# =========================================================
# DESIGN
# =========================================================

NAVY = "17365D"
BLUE = "4472C4"
LIGHT_BLUE = "D9EAF7"
PALE_BLUE = "EAF2F8"
WHITE = "FFFFFF"
GREEN = "70AD47"
LIGHT_GREEN = "E2F0D9"
ORANGE = "F4B183"
LIGHT_ORANGE = "FCE4D6"
GREY = "666666"
LIGHT_GREY = "F2F2F2"
RED = "C00000"

thin_grey = Side(style="thin", color="D9E1F2")


def title_style(cell):
    cell.font = Font(name="Aptos Display", size=18, bold=True, color=WHITE)
    cell.fill = PatternFill("solid", fgColor=NAVY)
    cell.alignment = Alignment(vertical="center")


def header_style(cell):
    cell.font = Font(bold=True, color=WHITE)
    cell.fill = PatternFill("solid", fgColor=BLUE)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = Border(bottom=thin_grey)


def section_style(cell):
    cell.font = Font(bold=True, color=WHITE)
    cell.fill = PatternFill("solid", fgColor=NAVY)
    cell.alignment = Alignment(horizontal="left")


def format_sheet(ws):
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A2"


# =========================================================
# LOAD AND VALIDATE DATA
# =========================================================

required_columns = [
    "Order_ID",
    "Order_Date",
    "Customer",
    "Product",
    "Category",
    "Region",
    "Sales_Rep",
    "Quantity",
    "Unit_Price",
    "Unit_Cost",
]

if not DATA_FILE.exists():
    raise FileNotFoundError(f"Sales CSV not found: {DATA_FILE}")

sales = []

with open(DATA_FILE, "r", newline="", encoding="utf-8-sig") as file:
    reader = csv.DictReader(file)

    missing = [col for col in required_columns if col not in (reader.fieldnames or [])]
    if missing:
        raise ValueError(f"Missing CSV columns: {', '.join(missing)}")

    for row in reader:
        order_date = datetime.strptime(
            row["Order_Date"].strip(), "%Y-%m-%d"
        ).date()

        quantity = float(row["Quantity"])
        unit_price = float(row["Unit_Price"])
        unit_cost = float(row["Unit_Cost"])

        sales.append({
            "Order_ID": row["Order_ID"].strip(),
            "Order_Date": order_date,
            "Customer": row["Customer"].strip(),
            "Product": row["Product"].strip(),
            "Category": row["Category"].strip(),
            "Region": row["Region"].strip(),
            "Sales_Rep": row["Sales_Rep"].strip(),
            "Quantity": quantity,
            "Unit_Price": unit_price,
            "Unit_Cost": unit_cost,
            "Revenue": quantity * unit_price,
            "Total_Cost": quantity * unit_cost,
            "Profit": quantity * (unit_price - unit_cost),
        })

if not sales:
    raise ValueError("The sales CSV contains no data rows.")

sales.sort(key=lambda x: x["Order_Date"])

products = sorted({r["Product"] for r in sales})
regions = sorted({r["Region"] for r in sales})
representatives = sorted({r["Sales_Rep"] for r in sales})

min_date = min(r["Order_Date"] for r in sales)
max_date = max(r["Order_Date"] for r in sales)

# Excel formulas use a safe fixed range so new rows can be added later.
MAX_DATA_ROWS = max(1000, len(sales) + 100)


# =========================================================
# CREATE WORKBOOK
# =========================================================

wb = Workbook()

dashboard = wb.active
dashboard.title = "Dashboard"

data_ws = wb.create_sheet("Sales Data")
monthly_ws = wb.create_sheet("Monthly Trends")
product_ws = wb.create_sheet("Product Analysis")
region_ws = wb.create_sheet("Region Analysis")
rep_ws = wb.create_sheet("Rep Analysis")
instructions_ws = wb.create_sheet("Instructions")
lists_ws = wb.create_sheet("Lists")


# =========================================================
# SALES DATA SHEET
# =========================================================

format_sheet(data_ws)

data_headers = required_columns + [
    "Revenue",
    "Total_Cost",
    "Profit",
    "Profit_Margin",
    "Month",
]

data_ws.append(data_headers)

for col in data_ws[1]:
    header_style(col)

for row_num, item in enumerate(sales, start=2):
    data_ws.append([
        item["Order_ID"],
        item["Order_Date"],
        item["Customer"],
        item["Product"],
        item["Category"],
        item["Region"],
        item["Sales_Rep"],
        item["Quantity"],
        item["Unit_Price"],
        item["Unit_Cost"],
        f"=H{row_num}*I{row_num}",
        f"=H{row_num}*J{row_num}",
        f"=K{row_num}-L{row_num}",
        f'=IFERROR(M{row_num}/K{row_num},0)',
        f'=DATE(YEAR(B{row_num}),MONTH(B{row_num}),1)',
    ])

for row in data_ws.iter_rows(min_row=2, max_row=len(sales) + 1):
    row[1].number_format = "dd-mmm-yyyy"
    for index in [8, 9, 10, 11, 12]:
        row[index].number_format = '#,##0.00'
    row[13].number_format = "0.0%"
    row[14].number_format = "mmm-yyyy"

table_ref = f"A1:{get_column_letter(len(data_headers))}{len(sales) + 1}"
table = Table(displayName="SalesTable", ref=table_ref)
table.tableStyleInfo = TableStyleInfo(
    name="TableStyleMedium2",
    showFirstColumn=False,
    showLastColumn=False,
    showRowStripes=True,
    showColumnStripes=False,
)
data_ws.add_table(table)

data_widths = {
    "A": 13, "B": 15, "C": 20, "D": 18, "E": 17,
    "F": 15, "G": 17, "H": 12, "I": 14, "J": 14,
    "K": 15, "L": 15, "M": 15, "N": 16, "O": 15,
}
for col, width in data_widths.items():
    data_ws.column_dimensions[col].width = width

data_ws.freeze_panes = "A2"
data_ws.auto_filter.ref = table_ref


# =========================================================
# HIDDEN DROPDOWN LISTS
# =========================================================

format_sheet(lists_ws)

lists_ws["A1"] = "Products"
lists_ws["B1"] = "Regions"
lists_ws["C1"] = "Sales Representatives"

for cell in lists_ws[1]:
    header_style(cell)

for i, value in enumerate(["All"] + products, start=2):
    lists_ws.cell(i, 1, value)

for i, value in enumerate(["All"] + regions, start=2):
    lists_ws.cell(i, 2, value)

for i, value in enumerate(["All"] + representatives, start=2):
    lists_ws.cell(i, 3, value)

lists_ws.sheet_state = "hidden"


# =========================================================
# DASHBOARD
# =========================================================

dashboard.sheet_view.showGridLines = False
dashboard.freeze_panes = "A4"

dashboard.merge_cells("A1:H1")
dashboard["A1"] = "SALES PERFORMANCE DASHBOARD — V2"
title_style(dashboard["A1"])
dashboard.row_dimensions[1].height = 34

dashboard.merge_cells("A2:H2")
dashboard["A2"] = "Interactive business performance overview | Change filters to update results"
dashboard["A2"].font = Font(italic=True, color=GREY, size=10)

# Filter labels
filter_labels = {
    "A4": "Start Date",
    "C4": "End Date",
    "E4": "Product",
    "G4": "Region",
    "A6": "Sales Representative",
}

for cell_ref, label in filter_labels.items():
    dashboard[cell_ref] = label
    dashboard[cell_ref].font = Font(bold=True, color=NAVY)

# Filter values
dashboard["B4"] = min_date
dashboard["D4"] = max_date
dashboard["F4"] = "All"
dashboard["H4"] = "All"
dashboard["B6"] = "All"

for cell_ref in ["B4", "D4", "F4", "H4", "B6"]:
    dashboard[cell_ref].fill = PatternFill("solid", fgColor=PALE_BLUE)
    dashboard[cell_ref].border = Border(
        left=thin_grey, right=thin_grey,
        top=thin_grey, bottom=thin_grey
    )
    dashboard[cell_ref].alignment = Alignment(horizontal="center")

dashboard["B4"].number_format = "dd-mmm-yyyy"
dashboard["D4"].number_format = "dd-mmm-yyyy"

# Date validation
date_validation = DataValidation(
    type="date",
    operator="between",
    formula1="DATE(2000,1,1)",
    formula2="DATE(2100,12,31)",
    allow_blank=False,
)
date_validation.error = "Enter a valid date."
date_validation.errorTitle = "Invalid date"
dashboard.add_data_validation(date_validation)
date_validation.add(dashboard["B4"])
date_validation.add(dashboard["D4"])

# Dropdown validations
product_validation = DataValidation(
    type="list",
    formula1=f"=Lists!$A$2:$A${len(products) + 2}",
    allow_blank=False,
)
region_validation = DataValidation(
    type="list",
    formula1=f"=Lists!$B$2:$B${len(regions) + 2}",
    allow_blank=False,
)
rep_validation = DataValidation(
    type="list",
    formula1=f"=Lists!$C$2:$C${len(representatives) + 2}",
    allow_blank=False,
)

dashboard.add_data_validation(product_validation)
dashboard.add_data_validation(region_validation)
dashboard.add_data_validation(rep_validation)

product_validation.add(dashboard["F4"])
region_validation.add(dashboard["H4"])
rep_validation.add(dashboard["B6"])

# KPI cards
kpis = [
    ("A8:B8", "A9:B10", "TOTAL REVENUE"),
    ("C8:D8", "C9:D10", "TOTAL PROFIT"),
    ("E8:F8", "E9:F10", "TOTAL ORDERS"),
    ("G8:H8", "G9:H10", "UNITS SOLD"),
    ("A12:B12", "A13:B14", "PROFIT MARGIN"),
    ("C12:D12", "C13:D14", "AVERAGE ORDER VALUE"),
    ("E12:H12", "E13:H14", "TOP PRODUCT"),
]

for label_range, value_range, label in kpis:
    dashboard.merge_cells(label_range)
    dashboard.merge_cells(value_range)

    label_cell = dashboard[label_range.split(":")[0]]
    value_cell = dashboard[value_range.split(":")[0]]

    label_cell.value = label
    label_cell.font = Font(bold=True, color=WHITE, size=10)
    label_cell.fill = PatternFill("solid", fgColor=BLUE)
    label_cell.alignment = Alignment(horizontal="center", vertical="center")

    value_cell.fill = PatternFill("solid", fgColor=PALE_BLUE)
    value_cell.font = Font(bold=True, color=NAVY, size=18)
    value_cell.alignment = Alignment(horizontal="center", vertical="center")

# Formula ranges
end_row = MAX_DATA_ROWS + 1

date_range = f"'Sales Data'!$B$2:$B${end_row}"
product_range = f"'Sales Data'!$D$2:$D${end_row}"
region_range = f"'Sales Data'!$F$2:$F${end_row}"
rep_range = f"'Sales Data'!$G$2:$G${end_row}"
order_range = f"'Sales Data'!$A$2:$A${end_row}"
quantity_range = f"'Sales Data'!$H$2:$H${end_row}"
revenue_range = f"'Sales Data'!$K$2:$K${end_row}"
profit_range = f"'Sales Data'!$M$2:$M${end_row}"

criteria_product = '$F$4'
criteria_region = '$H$4'
criteria_rep = '$B$6'

criteria = (
    f'{date_range},">="&$B$4,'
    f'{date_range},"<="&$D$4,'
    f'{product_range},IF({criteria_product}="All","*",{criteria_product}),'
    f'{region_range},IF({criteria_region}="All","*",{criteria_region}),'
    f'{rep_range},IF({criteria_rep}="All","*",{criteria_rep})'
)

dashboard["A9"] = f"=SUMIFS({revenue_range},{criteria})"
dashboard["C9"] = f"=SUMIFS({profit_range},{criteria})"
dashboard["E9"] = f"=COUNTIFS({date_range},\">=\"&$B$4,{date_range},\"<=\"&$D$4,{product_range},IF($F$4=\"All\",\"*\",$F$4),{region_range},IF($H$4=\"All\",\"*\",$H$4),{rep_range},IF($B$6=\"All\",\"*\",$B$6))"
dashboard["G9"] = f"=SUMIFS({quantity_range},{criteria})"
dashboard["A13"] = "=IFERROR(C9/A9,0)"
dashboard["C13"] = "=IFERROR(A9/E9,0)"
dashboard["E13"] = '=IFERROR(INDEX(\'Product Analysis\'!$A$2:$A$100,MATCH(MAX(\'Product Analysis\'!$B$2:$B$100),\'Product Analysis\'!$B$2:$B$100,0)),"No data")'

for cell in ["A9", "C9", "E9", "G9", "A13", "C13", "E13"]:
    dashboard[cell].font = Font(bold=True, size=18, color=NAVY)
    dashboard[cell].alignment = Alignment(horizontal="center", vertical="center")

for cell in ["A9", "C9", "C13"]:
    dashboard[cell].number_format = '"$"#,##0.00'

dashboard["A13"].number_format = "0.0%"

# Dashboard chart area labels
dashboard.merge_cells("A16:D16")
dashboard["A16"] = "MONTHLY REVENUE AND PROFIT"
section_style(dashboard["A16"])

dashboard.merge_cells("E16:H16")
dashboard["E16"] = "REVENUE BY PRODUCT"
section_style(dashboard["E16"])


# =========================================================
# MONTHLY TRENDS
# =========================================================

format_sheet(monthly_ws)

monthly_ws.append(["Month", "Revenue", "Profit", "Orders", "Units Sold"])
for cell in monthly_ws[1]:
    header_style(cell)

year = min_date.year

for month in range(1, 13):
    row = month + 1
    monthly_ws.cell(row, 1, date(year, month, 1))
    monthly_ws.cell(row, 1).number_format = "mmm-yyyy"

    monthly_ws.cell(
        row, 2,
        f'=SUMIFS({revenue_range},{date_range},">="&A{row},{date_range},"<"&EDATE(A{row},1),{product_range},IF(Dashboard!$F$4="All","*",Dashboard!$F$4),{region_range},IF(Dashboard!$H$4="All","*",Dashboard!$H$4),{rep_range},IF(Dashboard!$B$6="All","*",Dashboard!$B$6),{date_range},">="&Dashboard!$B$4,{date_range},"<="&Dashboard!$D$4)'
    )

    monthly_ws.cell(
        row, 3,
        f'=SUMIFS({profit_range},{date_range},">="&A{row},{date_range},"<"&EDATE(A{row},1),{product_range},IF(Dashboard!$F$4="All","*",Dashboard!$F$4),{region_range},IF(Dashboard!$H$4="All","*",Dashboard!$H$4),{rep_range},IF(Dashboard!$B$6="All","*",Dashboard!$B$6),{date_range},">="&Dashboard!$B$4,{date_range},"<="&Dashboard!$D$4)'
    )

    monthly_ws.cell(
        row, 4,
        f'=COUNTIFS({date_range},">="&A{row},{date_range},"<"&EDATE(A{row},1),{product_range},IF(Dashboard!$F$4="All","*",Dashboard!$F$4),{region_range},IF(Dashboard!$H$4="All","*",Dashboard!$H$4),{rep_range},IF(Dashboard!$B$6="All","*",Dashboard!$B$6),{date_range},">="&Dashboard!$B$4,{date_range},"<="&Dashboard!$D$4)'
    )

    monthly_ws.cell(
        row, 5,
        f'=SUMIFS({quantity_range},{date_range},">="&A{row},{date_range},"<"&EDATE(A{row},1),{product_range},IF(Dashboard!$F$4="All","*",Dashboard!$F$4),{region_range},IF(Dashboard!$H$4="All","*",Dashboard!$H$4),{rep_range},IF(Dashboard!$B$6="All","*",Dashboard!$B$6),{date_range},">="&Dashboard!$B$4,{date_range},"<="&Dashboard!$D$4)'
    )

monthly_ws.column_dimensions["A"].width = 18
for col in ["B", "C", "D", "E"]:
    monthly_ws.column_dimensions[col].width = 18


# =========================================================
# PRODUCT ANALYSIS
# =========================================================

format_sheet(product_ws)

product_headers = ["Product", "Revenue", "Profit", "Units Sold", "Orders"]
product_ws.append(product_headers)

for cell in product_ws[1]:
    header_style(cell)

for row, product in enumerate(products, start=2):
    product_ws.cell(row, 1, product)

    product_ws.cell(
        row, 2,
        f'=SUMIFS({revenue_range},{product_range},A{row},{date_range},">="&Dashboard!$B$4,{date_range},"<="&Dashboard!$D$4,{region_range},IF(Dashboard!$H$4="All","*",Dashboard!$H$4),{rep_range},IF(Dashboard!$B$6="All","*",Dashboard!$B$6))'
    )

    product_ws.cell(
        row, 3,
        f'=SUMIFS({profit_range},{product_range},A{row},{date_range},">="&Dashboard!$B$4,{date_range},"<="&Dashboard!$D$4,{region_range},IF(Dashboard!$H$4="All","*",Dashboard!$H$4),{rep_range},IF(Dashboard!$B$6="All","*",Dashboard!$B$6))'
    )

    product_ws.cell(
        row, 4,
        f'=SUMIFS({quantity_range},{product_range},A{row},{date_range},">="&Dashboard!$B$4,{date_range},"<="&Dashboard!$D$4,{region_range},IF(Dashboard!$H$4="All","*",Dashboard!$H$4),{rep_range},IF(Dashboard!$B$6="All","*",Dashboard!$B$6))'
    )

    product_ws.cell(
        row, 5,
        f'=COUNTIFS({product_range},A{row},{date_range},">="&Dashboard!$B$4,{date_range},"<="&Dashboard!$D$4,{region_range},IF(Dashboard!$H$4="All","*",Dashboard!$H$4),{rep_range},IF(Dashboard!$B$6="All","*",Dashboard!$B$6))'
    )

for col in range(1, 6):
    product_ws.column_dimensions[get_column_letter(col)].width = 20


# =========================================================
# REGION ANALYSIS
# =========================================================

format_sheet(region_ws)
region_ws.append(["Region", "Revenue", "Profit", "Orders", "Units Sold"])

for cell in region_ws[1]:
    header_style(cell)

for row, region in enumerate(regions, start=2):
    region_ws.cell(row, 1, region)

    region_ws.cell(
        row, 2,
        f'=SUMIFS({revenue_range},{region_range},A{row},{date_range},">="&Dashboard!$B$4,{date_range},"<="&Dashboard!$D$4,{product_range},IF(Dashboard!$F$4="All","*",Dashboard!$F$4),{rep_range},IF(Dashboard!$B$6="All","*",Dashboard!$B$6))'
    )

    region_ws.cell(
        row, 3,
        f'=SUMIFS({profit_range},{region_range},A{row},{date_range},">="&Dashboard!$B$4,{date_range},"<="&Dashboard!$D$4,{product_range},IF(Dashboard!$F$4="All","*",Dashboard!$F$4),{rep_range},IF(Dashboard!$B$6="All","*",Dashboard!$B$6))'
    )

    region_ws.cell(
        row, 4,
        f'=COUNTIFS({region_range},A{row},{date_range},">="&Dashboard!$B$4,{date_range},"<="&Dashboard!$D$4,{product_range},IF(Dashboard!$F$4="All","*",Dashboard!$F$4),{rep_range},IF(Dashboard!$B$6="All","*",Dashboard!$B$6))'
    )

    region_ws.cell(
        row, 5,
        f'=SUMIFS({quantity_range},{region_range},A{row},{date_range},">="&Dashboard!$B$4,{date_range},"<="&Dashboard!$D$4,{product_range},IF(Dashboard!$F$4="All","*",Dashboard!$F$4),{rep_range},IF(Dashboard!$B$6="All","*",Dashboard!$B$6))'
    )

for col in range(1, 6):
    region_ws.column_dimensions[get_column_letter(col)].width = 20


# =========================================================
# SALES REPRESENTATIVE ANALYSIS
# =========================================================

format_sheet(rep_ws)
rep_ws.append(["Sales Representative", "Revenue", "Profit", "Orders", "Units Sold"])

for cell in rep_ws[1]:
    header_style(cell)

for row, rep in enumerate(representatives, start=2):
    rep_ws.cell(row, 1, rep)

    rep_ws.cell(
        row, 2,
        f'=SUMIFS({revenue_range},{rep_range},A{row},{date_range},">="&Dashboard!$B$4,{date_range},"<="&Dashboard!$D$4,{product_range},IF(Dashboard!$F$4="All","*",Dashboard!$F$4),{region_range},IF(Dashboard!$H$4="All","*",Dashboard!$H$4))'
    )

    rep_ws.cell(
        row, 3,
        f'=SUMIFS({profit_range},{rep_range},A{row},{date_range},">="&Dashboard!$B$4,{date_range},"<="&Dashboard!$D$4,{product_range},IF(Dashboard!$F$4="All","*",Dashboard!$F$4),{region_range},IF(Dashboard!$H$4="All","*",Dashboard!$H$4))'
    )

    rep_ws.cell(
        row, 4,
        f'=COUNTIFS({rep_range},A{row},{date_range},">="&Dashboard!$B$4,{date_range},"<="&Dashboard!$D$4,{product_range},IF(Dashboard!$F$4="All","*",Dashboard!$F$4),{region_range},IF(Dashboard!$H$4="All","*",Dashboard!$H$4))'
    )

    rep_ws.cell(
        row, 5,
        f'=SUMIFS({quantity_range},{rep_range},A{row},{date_range},">="&Dashboard!$B$4,{date_range},"<="&Dashboard!$D$4,{product_range},IF(Dashboard!$F$4="All","*",Dashboard!$F$4),{region_range},IF(Dashboard!$H$4="All","*",Dashboard!$H$4))'
    )

for col in range(1, 6):
    rep_ws.column_dimensions[get_column_letter(col)].width = 22


# =========================================================
# CHARTS
# =========================================================

monthly_chart = BarChart()
monthly_chart.type = "col"
monthly_chart.style = 10
monthly_chart.title = "Monthly Revenue and Profit"
monthly_chart.y_axis.title = "Amount"
monthly_chart.x_axis.title = "Month"
monthly_chart.height = 8
monthly_chart.width = 15

monthly_data = Reference(monthly_ws, min_col=2, max_col=3, min_row=1, max_row=13)
monthly_categories = Reference(monthly_ws, min_col=1, min_row=2, max_row=13)
monthly_chart.add_data(monthly_data, titles_from_data=True)
monthly_chart.

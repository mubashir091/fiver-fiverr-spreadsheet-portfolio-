
import csv
from pathlib import Path
from datetime import datetime, date

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.data_source import AxDataSource, StrRef
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from sales_logic import (
    build_distinct_order_formula,
    parse_finite_number,
)


# =========================================================
# PATHS AND SETTINGS
# =========================================================

BASE_DIR = Path(__file__).resolve().parent
DATA_FILE = BASE_DIR / "sample_data" / "sales.csv"
OUTPUT_DIR = BASE_DIR / "output"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

OUTPUT_FILE = OUTPUT_DIR / "sales_performance_dashboard_v2.xlsx"

MAX_DATA_ROWS = 2000
MAX_DIMENSION_ITEMS = 50

NAVY = "17365D"
BLUE = "4472C4"
LIGHT_BLUE = "D9EAF7"
PALE_BLUE = "EAF2F8"
WHITE = "FFFFFF"
GREEN = "70AD47"
LIGHT_GREEN = "E2F0D9"
RED = "C00000"
LIGHT_RED = "FCE4D6"
GREY = "666666"

THIN_GREY = Side(style="thin", color="D9E1F2")

CURRENCY_FORMAT = '"$"#,##0.00'
PERCENT_FORMAT = "0.0%"


# =========================================================
# FORMATTING HELPERS
# =========================================================

def fill(color):
    return PatternFill("solid", fgColor=color)


def style_title(cell):
    cell.font = Font(size=18, bold=True, color=WHITE)
    cell.fill = fill(NAVY)
    cell.alignment = Alignment(
        horizontal="center",
        vertical="center"
    )


def style_header(cell):
    cell.font = Font(bold=True, color=WHITE)
    cell.fill = fill(BLUE)
    cell.alignment = Alignment(
        horizontal="center",
        vertical="center"
    )
    cell.border = Border(bottom=THIN_GREY)


def style_section(cell):
    cell.font = Font(bold=True, color=WHITE)
    cell.fill = fill(NAVY)
    cell.alignment = Alignment(
        horizontal="center",
        vertical="center"
    )


def setup_sheet(ws):
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A2"


def add_table(ws, table_name):
    if ws.max_row < 2:
        return

    table = Table(
        displayName=table_name,
        ref=f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    )

    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False
    )

    ws.add_table(table)


# =========================================================
# LOAD AND VALIDATE SOURCE DATA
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
    "Unit_Cost"
]

if not DATA_FILE.exists():
    raise FileNotFoundError(
        f"CSV file not found: {DATA_FILE}"
    )

sales = []

with open(
    DATA_FILE,
    "r",
    newline="",
    encoding="utf-8-sig"
) as file:

    reader = csv.DictReader(file)

    missing = [
        column for column in required_columns
        if column not in (reader.fieldnames or [])
    ]

    if missing:
        raise ValueError(
            f"Missing required CSV columns: {missing}"
        )

    for csv_row_number, row in enumerate(reader, start=2):

        for field in ["Order_ID", "Customer", "Product", "Category", "Region", "Sales_Rep"]:
            if not (row.get(field) or "").strip():
                raise ValueError(
                    f"Blank {field} value on sales CSV row {csv_row_number}."
                )

        order_date = datetime.strptime(
            row["Order_Date"].strip(),
            "%Y-%m-%d"
        ).date()

        quantity = parse_finite_number(row["Quantity"], "Quantity", csv_row_number)
        unit_price = parse_finite_number(row["Unit_Price"], "Unit_Price", csv_row_number)
        unit_cost = parse_finite_number(row["Unit_Cost"], "Unit_Cost", csv_row_number)

        if quantity < 0 or unit_price < 0 or unit_cost < 0:
            raise ValueError(
                f"Negative sales values are not supported on CSV row {csv_row_number}."
            )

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
            "Unit_Cost": unit_cost
        })


if not sales:
    raise ValueError(
        "The sales CSV contains no data rows."
    )

if len(sales) > MAX_DATA_ROWS:
    raise ValueError(
        f"More than {MAX_DATA_ROWS} sales rows found. "
        "Increase MAX_DATA_ROWS before generating."
    )

sales.sort(key=lambda item: item["Order_Date"])

products = sorted({
    item["Product"] for item in sales
})

regions = sorted({
    item["Region"] for item in sales
})

representatives = sorted({
    item["Sales_Rep"] for item in sales
})

min_date = min(
    item["Order_Date"] for item in sales
)

max_date = max(
    item["Order_Date"] for item in sales
)


# =========================================================
# CREATE MONTHLY PERIODS
# =========================================================

months = []

year = min_date.year
month = min_date.month

while (year, month) <= (max_date.year, max_date.month):

    months.append(date(year, month, 1))

    if month == 12:
        year += 1
        month = 1
    else:
        month += 1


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
chart_data_ws = wb.create_sheet("Chart Data")
instructions_ws = wb.create_sheet("Instructions")
lists_ws = wb.create_sheet("Lists")


# =========================================================
# SALES DATA SHEET
# =========================================================

setup_sheet(data_ws)

headers = required_columns + [
    "Revenue",
    "Total_Cost",
    "Profit",
    "Profit_Margin",
    "Month"
]

data_ws.append(headers)

for cell in data_ws[1]:
    style_header(cell)

for row_num in range(2, MAX_DATA_ROWS + 2):
    item_index = row_num - 2
    item = sales[item_index] if item_index < len(sales) else None
    values = [
        item["Order_ID"], item["Order_Date"], item["Customer"], item["Product"],
        item["Category"], item["Region"], item["Sales_Rep"], item["Quantity"],
        item["Unit_Price"], item["Unit_Cost"]
    ] if item else [None] * 10
    data_ws.append(values + [
        f'=IF(COUNTA(A{row_num}:J{row_num})=0,"",H{row_num}*I{row_num})',
        f'=IF(COUNTA(A{row_num}:J{row_num})=0,"",H{row_num}*J{row_num})',
        f'=IF(COUNTA(A{row_num}:J{row_num})=0,"",K{row_num}-L{row_num})',
        f'=IFERROR(IF(COUNTA(A{row_num}:J{row_num})=0,"",M{row_num}/K{row_num}),0)',
        f'=IF(OR(B{row_num}="",NOT(ISNUMBER(B{row_num}))),"",DATE(YEAR(B{row_num}),MONTH(B{row_num}),1))'
    ])
    data_ws.cell(row_num, 2).number_format = "dd-mmm-yyyy"
    for col in [9, 10, 11, 12, 13]:
        data_ws.cell(row_num, col).number_format = CURRENCY_FORMAT
    data_ws.cell(row_num, 14).number_format = PERCENT_FORMAT
    data_ws.cell(row_num, 15).number_format = "mmm-yyyy"

column_widths = {
    "A": 13,
    "B": 15,
    "C": 21,
    "D": 18,
    "E": 17,
    "F": 15,
    "G": 19,
    "H": 12,
    "I": 15,
    "J": 15,
    "K": 15,
    "L": 15,
    "M": 15,
    "N": 16,
    "O": 15
}

for column, width in column_widths.items():
    data_ws.column_dimensions[column].width = width

data_ws.freeze_panes = "A2"

add_table(data_ws, "SalesTable")

# Subtle visual cue: blue-tinted input columns, green-tinted calculated columns.
# Apply to all prepared rows so the distinction remains clear as users add records.
for col in range(1, 11):
    for row_num in range(2, MAX_DATA_ROWS + 2):
        data_ws.cell(row_num, col).fill = fill("F3F7FC")
for col in range(11, 16):
    for row_num in range(2, MAX_DATA_ROWS + 2):
        data_ws.cell(row_num, col).fill = fill("F1F7EE")
for col in range(1, 11):
    data_ws.cell(1, col).fill = fill(BLUE)
for col in range(11, 16):
    data_ws.cell(1, col).fill = fill("548235")

# Default print/export includes the currently populated records only.
# The Excel table and formulas still retain the complete 2,000-row capacity.
data_ws.sheet_properties.pageSetUpPr.fitToPage = True
data_ws.page_setup.orientation = "landscape"
data_ws.page_setup.paperSize = data_ws.PAPERSIZE_A4
data_ws.page_setup.fitToWidth = 1
data_ws.page_setup.fitToHeight = 0
data_ws.page_margins.left = 0.25
data_ws.page_margins.right = 0.25
data_ws.page_margins.top = 0.4
data_ws.page_margins.bottom = 0.4
data_ws.print_area = f"A1:O{len(sales) + 1}"
data_ws.print_title_rows = "1:1"
data_ws.print_options.horizontalCentered = True


# =========================================================
# DROPDOWN LISTS AND NAMED RANGES
# =========================================================

setup_sheet(lists_ws)

lists_ws.append([
    "Products",
    "Regions",
    "Sales Representatives"
])

for cell in lists_ws[1]:
    style_header(cell)

product_values = ["All"] + products + [""] * (MAX_DIMENSION_ITEMS - len(products))
region_values = ["All"] + regions + [""] * (MAX_DIMENSION_ITEMS - len(regions))
rep_values = ["All"] + representatives + [""] * (MAX_DIMENSION_ITEMS - len(representatives))

for row, value in enumerate(product_values, start=2):
    lists_ws.cell(row, 1, value)

for row, value in enumerate(region_values, start=2):
    lists_ws.cell(row, 2, value)

for row, value in enumerate(rep_values, start=2):
    lists_ws.cell(row, 3, value)


# Named ranges allow dropdowns to use another worksheet safely.

wb.defined_names.add(
    DefinedName(
        "ProductList",
        attr_text=f"'Lists'!$A$2:$A${MAX_DIMENSION_ITEMS + 2}"
    )
)

wb.defined_names.add(
    DefinedName(
        "RegionList",
        attr_text=f"'Lists'!$B$2:$B${MAX_DIMENSION_ITEMS + 2}"
    )
)

wb.defined_names.add(
    DefinedName(
        "RepList",
        attr_text=f"'Lists'!$C$2:$C${MAX_DIMENSION_ITEMS + 2}"
    )
)

lists_ws.sheet_state = "visible"
for column in ["A", "B", "C"]:
    lists_ws.column_dimensions[column].width = 28


# =========================================================
# DASHBOARD TITLE AND FILTERS
# =========================================================

dashboard.sheet_view.showGridLines = False
dashboard.freeze_panes = "A4"

dashboard.merge_cells("A1:H1")
dashboard["A1"] = "SALES PERFORMANCE DASHBOARD — V2"

style_title(dashboard["A1"])

dashboard.row_dimensions[1].height = 36

dashboard.merge_cells("A2:H2")

dashboard["A2"] = (
    "Interactive business performance overview | "
    "Use the filters to explore sales results"
)

dashboard["A2"].font = Font(
    italic=True,
    color=GREY,
    size=10
)

dashboard["A2"].alignment = Alignment(
    horizontal="center"
)


filter_labels = {
    "A4": "Start Date",
    "C4": "End Date",
    "E4": "Product",
    "G4": "Region",
    "A6": "Sales Rep"
}

for cell_ref, label in filter_labels.items():

    dashboard[cell_ref] = label

    dashboard[cell_ref].font = Font(
        bold=True,
        color=NAVY
    )


dashboard["B4"] = min_date
dashboard["D4"] = max_date

dashboard["F4"] = "All"
dashboard["H4"] = "All"
dashboard["B6"] = "All"


for cell_ref in ["B4", "D4", "F4", "H4", "B6"]:

    cell = dashboard[cell_ref]

    cell.fill = fill(PALE_BLUE)

    cell.border = Border(
        left=THIN_GREY,
        right=THIN_GREY,
        top=THIN_GREY,
        bottom=THIN_GREY
    )

    cell.alignment = Alignment(
        horizontal="center"
    )


dashboard["B4"].number_format = "dd-mmm-yyyy"
dashboard["D4"].number_format = "dd-mmm-yyyy"


# Date validation

date_validation = DataValidation(
    type="date",
    operator="between",
    formula1="DATE(2000,1,1)",
    formula2="DATE(2100,12,31)",
    allow_blank=False
)

date_validation.error = "Enter a valid date."
date_validation.errorTitle = "Invalid date"

date_validation.showErrorMessage = True

dashboard.add_data_validation(date_validation)

date_validation.add(dashboard["B4"])
date_validation.add(dashboard["D4"])


# Dropdown validation using named ranges

def add_dropdown(cell_ref, range_name):

    validation = DataValidation(
        type="list",
        formula1=f"={range_name}",
        allow_blank=False
    )

    validation.error = "Select a value from the dropdown."
    validation.errorTitle = "Invalid selection"
    validation.showErrorMessage = True

    dashboard.add_data_validation(validation)

    validation.add(dashboard[cell_ref])


add_dropdown("F4", "ProductList")
add_dropdown("H4", "RegionList")
add_dropdown("B6", "RepList")


# =========================================================
# FORMULA RANGE HELPERS
# =========================================================

end_row = MAX_DATA_ROWS + 1

date_range = f"'Sales Data'!$B$2:$B${end_row}"
order_range = f"'Sales Data'!$A$2:$A${end_row}"
product_range = f"'Sales Data'!$D$2:$D${end_row}"
region_range = f"'Sales Data'!$F$2:$F${end_row}"
rep_range = f"'Sales Data'!$G$2:$G${end_row}"


def distinct_order_formula(extra_pairs=(), extra_conditions=()):
    criteria_pairs = [
        (date_range, '">="&Dashboard!$B$4'),
        (date_range, '"<="&Dashboard!$D$4'),
        (product_range, 'IF(Dashboard!$F$4="All","*",Dashboard!$F$4)'),
        (region_range, 'IF(Dashboard!$H$4="All","*",Dashboard!$H$4)'),
        (rep_range, 'IF(Dashboard!$B$6="All","*",Dashboard!$B$6)'),
    ]
    match_conditions = [
        f"{date_range}>=Dashboard!$B$4",
        f"{date_range}<=Dashboard!$D$4",
        f'((Dashboard!$F$4="All")+({product_range}=Dashboard!$F$4)>0)',
        f'((Dashboard!$H$4="All")+({region_range}=Dashboard!$H$4)>0)',
        f'((Dashboard!$B$6="All")+({rep_range}=Dashboard!$B$6)>0)',
        f'{order_range}<>""',
    ]
    criteria_pairs.extend(extra_pairs)
    match_conditions.extend(extra_conditions)
    return build_distinct_order_formula(order_range, criteria_pairs, match_conditions)


quantity_range = f"'Sales Data'!$H$2:$H${end_row}"
revenue_range = f"'Sales Data'!$K$2:$K${end_row}"
profit_range = f"'Sales Data'!$M$2:$M${end_row}"


def filter_criteria(
    product_filter="Dashboard!$F$4",
    region_filter="Dashboard!$H$4",
    rep_filter="Dashboard!$B$6"
):

    return [
        f'{date_range},">="&Dashboard!$B$4',
        f'{date_range},"<="&Dashboard!$D$4',

        f'{product_range},'
        f'IF({product_filter}="All","*",{product_filter})',

        f'{region_range},'
        f'IF({region_filter}="All","*",{region_filter})',

        f'{rep_range},'
        f'IF({rep_filter}="All","*",{rep_filter})'
    ]


# =========================================================
# KPI CARDS
# =========================================================

kpis = [
    ("A8:B8", "A9:B10", "TOTAL REVENUE"),
    ("C8:D8", "C9:D10", "TOTAL PROFIT"),
    ("E8:F8", "E9:F10", "TOTAL ORDERS"),
    ("G8:H8", "G9:H10", "UNITS SOLD"),
    ("A12:B12", "A13:B14", "PROFIT MARGIN"),
    ("C12:D12", "C13:D14", "AVERAGE ORDER VALUE"),
    ("E12:H12", "E13:H14", "TOP PRODUCT")
]

for label_range, value_range, label in kpis:

    dashboard.merge_cells(label_range)
    dashboard.merge_cells(value_range)

    label_cell = dashboard[
        label_range.split(":")[0]
    ]

    value_cell = dashboard[
        value_range.split(":")[0]
    ]

    label_cell.value = label

    label_cell.font = Font(
        bold=True,
        color=WHITE,
        size=10
    )

    label_cell.fill = fill(BLUE)

    label_cell.alignment = Alignment(
        horizontal="center",
        vertical="center"
    )

    value_cell.fill = fill(PALE_BLUE)

    value_cell.font = Font(
        bold=True,
        color=NAVY,
        size=18
    )

    value_cell.alignment = Alignment(
        horizontal="center",
        vertical="center"
    )


criteria = ",".join(filter_criteria())

dashboard["A9"] = (
    f"=SUMIFS({revenue_range},{criteria})"
)

dashboard["C9"] = (
    f"=SUMIFS({profit_range},{criteria})"
)

dashboard["E9"] = distinct_order_formula()

dashboard["G9"] = (
    f"=SUMIFS({quantity_range},{criteria})"
)

dashboard["A13"] = "=IFERROR(C9/A9,0)"

dashboard["C13"] = "=IFERROR(A9/E9,0)"


# Top product uses the complete product analysis range.

product_last_row = MAX_DIMENSION_ITEMS + 1

product_revenue_range = (
    f"'Product Analysis'!$B$2:$B${product_last_row}"
)

product_name_range = (
    f"'Product Analysis'!$A$2:$A${product_last_row}"
)

dashboard["E13"] = (
    f'=IF(MAX({product_revenue_range})=0,"No data",'
    f'INDEX({product_name_range},'
    f'MATCH(MAX({product_revenue_range}),'
    f'{product_revenue_range},0)))'
)


for cell_ref in [
    "A9", "C9", "E9", "G9",
    "A13", "C13", "E13"
]:

    dashboard[cell_ref].font = Font(
        bold=True,
        size=18,
        color=NAVY
    )

    dashboard[cell_ref].alignment = Alignment(
        horizontal="center",
        vertical="center"
    )


for cell_ref in ["A9", "C9", "C13"]:
    dashboard[cell_ref].number_format = CURRENCY_FORMAT

dashboard["A13"].number_format = PERCENT_FORMAT

dashboard["E9"].number_format = "#,##0"
dashboard["G9"].number_format = "#,##0"


# =========================================================
# MONTHLY TRENDS
# =========================================================

setup_sheet(monthly_ws)

monthly_ws.append([
    "Month",
    "Revenue",
    "Profit",
    "Orders",
    "Units Sold"
])

for cell in monthly_ws[1]:
    style_header(cell)


for row, month_date in enumerate(months, start=2):

    monthly_ws.cell(row, 1, month_date)

    monthly_ws.cell(
        row, 1
    ).number_format = "mmm-yyyy"

    monthly_criteria = [

        f'{date_range},">="&A{row}',

        f'{date_range},"<"&EDATE(A{row},1)',

        f'{date_range},">="&Dashboard!$B$4',

        f'{date_range},"<="&Dashboard!$D$4',

        f'{product_range},'
        f'IF(Dashboard!$F$4="All","*",Dashboard!$F$4)',

        f'{region_range},'
        f'IF(Dashboard!$H$4="All","*",Dashboard!$H$4)',

        f'{rep_range},'
        f'IF(Dashboard!$B$6="All","*",Dashboard!$B$6)'
    ]

    args = ",".join(monthly_criteria)

    monthly_ws.cell(
        row, 2,
        f"=SUMIFS({revenue_range},{args})"
    )

    monthly_ws.cell(
        row, 3,
        f"=SUMIFS({profit_range},{args})"
    )

    monthly_ws.cell(
        row, 4,
        distinct_order_formula(
            extra_pairs=[
                (date_range, '">="&A' + str(row)),
                (date_range, '"<"&EDATE(A' + str(row) + ',1)'),
            ],
            extra_conditions=[
                date_range + '>=A' + str(row),
                date_range + '<EDATE(A' + str(row) + ',1)',
            ],
        ),
    )

    monthly_ws.cell(
        row, 5,
        f"=SUMIFS({quantity_range},{args})"
    )


for col in range(1, 6):
    monthly_ws.column_dimensions[
        get_column_letter(col)
    ].width = 21


# =========================================================
# PRODUCT ANALYSIS
# =========================================================

setup_sheet(product_ws)

product_ws.append([
    "Product",
    "Revenue",
    "Profit",
    "Units Sold",
    "Orders",
    "Chart Rank"
])

for cell in product_ws[1]:
    style_header(cell)


for row in range(2, MAX_DIMENSION_ITEMS + 2):

    list_row = row + 1
    product_ws.cell(row, 1, '=IF(Lists!A' + str(list_row) + '="","",Lists!A' + str(list_row) + ')')

    args_list = filter_criteria()

    args_list.append(
        f"{product_range},A{row}"
    )

    args = ",".join(args_list)

    product_ws.cell(
        row, 2,
        f"=SUMIFS({revenue_range},{args})"
    )

    product_ws.cell(
        row, 3,
        f"=SUMIFS({profit_range},{args})"
    )

    product_ws.cell(
        row, 4,
        f"=SUMIFS({quantity_range},{args})"
    )

    product_ws.cell(
        row, 5,
        distinct_order_formula(
            extra_pairs=[(product_range, 'A' + str(row))],
            extra_conditions=[product_range + '=A' + str(row)],
        ),
    )

    # Stable unique rank: revenue rank plus row-order tie breaker.
    product_ws.cell(
        row, 6,
        f'=IF(OR(A{row}="",B{row}<=0),"",RANK(B{row},$B$2:$B$51,0)+COUNTIF($B$2:B{row},B{row})-1)',
    )


for col in range(1, 6):
    product_ws.column_dimensions[
        get_column_letter(col)
    ].width = 21

product_ws.column_dimensions["F"].hidden = True

# Compact Top 10 helper range keeps the chart readable and uses ordinary cell references.
setup_sheet(chart_data_ws)
chart_data_ws.append(["Product", "Revenue"])
for cell in chart_data_ws[1]:
    style_header(cell)

for row in range(2, 12):
    chart_data_ws.cell(
        row, 1,
        f'=IFERROR(INDEX(\'Product Analysis\'!$A$2:$A$51,'
        f'MATCH(ROWS($A$2:A{row}),\'Product Analysis\'!$F$2:$F$51,0)),"")',
    )
    chart_data_ws.cell(
        row, 2,
        f'=IF(A{row}="","",INDEX(\'Product Analysis\'!$B$2:$B$51,'
        f'MATCH(ROWS($A$2:A{row}),\'Product Analysis\'!$F$2:$F$51,0)))',
    )
chart_data_ws.column_dimensions["A"].width = 24
chart_data_ws.column_dimensions["B"].width = 18
chart_data_ws.sheet_state = "visible"


# =========================================================
# REGION ANALYSIS
# =========================================================

setup_sheet(region_ws)

region_ws.append([
    "Region",
    "Revenue",
    "Profit",
    "Orders",
    "Units Sold"
])

for cell in region_ws[1]:
    style_header(cell)


for row in range(2, MAX_DIMENSION_ITEMS + 2):

    list_row = row + 1
    region_ws.cell(row, 1, '=IF(Lists!B' + str(list_row) + '="","",Lists!B' + str(list_row) + ')')

    args_list = filter_criteria()

    args_list.append(
        f"{region_range},A{row}"
    )

    args = ",".join(args_list)

    region_ws.cell(
        row, 2,
        f"=SUMIFS({revenue_range},{args})"
    )

    region_ws.cell(
        row, 3,
        f"=SUMIFS({profit_range},{args})"
    )

    region_ws.cell(
        row, 4,
        distinct_order_formula(
            extra_pairs=[(region_range, 'A' + str(row))],
            extra_conditions=[region_range + '=A' + str(row)],
        ),
    )

    region_ws.cell(
        row, 5,
        f"=SUMIFS({quantity_range},{args})"
    )


for col in range(1, 6):
    region_ws.column_dimensions[
        get_column_letter(col)
    ].width = 21


# =========================================================
# SALES REPRESENTATIVE ANALYSIS
# =========================================================

setup_sheet(rep_ws)

rep_ws.append([
    "Sales Representative",
    "Revenue",
    "Profit",
    "Orders",
    "Units Sold"
])

for cell in rep_ws[1]:
    style_header(cell)


for row in range(2, MAX_DIMENSION_ITEMS + 2):

    list_row = row + 1
    rep_ws.cell(row, 1, '=IF(Lists!C' + str(list_row) + '="","",Lists!C' + str(list_row) + ')')

    args_list = filter_criteria()

    args_list.append(
        f"{rep_range},A{row}"
    )

    args = ",".join(args_list)

    rep_ws.cell(
        row, 2,
        f"=SUMIFS({revenue_range},{args})"
    )

    rep_ws.cell(
        row, 3,
        f"=SUMIFS({profit_range},{args})"
    )

    rep_ws.cell(
        row, 4,
        distinct_order_formula(
            extra_pairs=[(rep_range, 'A' + str(row))],
            extra_conditions=[rep_range + '=A' + str(row)],
        ),
    )

    rep_ws.cell(
        row, 5,
        f"=SUMIFS({quantity_range},{args})"
    )


for col in range(1, 6):
    rep_ws.column_dimensions[
        get_column_letter(col)
    ].width = 23



# =========================================================
# DASHBOARD CHARTS
# =========================================================

dashboard.merge_cells("A16:D16")

dashboard["A16"] = "MONTHLY REVENUE AND PROFIT"

style_section(dashboard["A16"])

dashboard.merge_cells("E16:H16")

dashboard["E16"] = "TOP 10 PRODUCTS BY REVENUE"

style_section(dashboard["E16"])


# Monthly revenue and profit chart

if months:

    monthly_chart = BarChart()

    monthly_chart.type = "col"
    monthly_chart.style = 10

    monthly_chart.title = "Monthly Revenue and Profit"

    monthly_chart.y_axis.title = "Amount"
    monthly_chart.x_axis.title = "Month"

    monthly_chart.height = 8
    monthly_chart.width = 13.2
    # Explicit axis positions improve consistency across spreadsheet renderers.
    monthly_chart.x_axis.axPos = "b"
    monthly_chart.y_axis.axPos = "l"

    monthly_data = Reference(
        monthly_ws,
        min_col=2,
        max_col=3,
        min_row=1,
        max_row=len(months) + 1
    )

    monthly_categories = Reference(
        monthly_ws,
        min_col=1,
        min_row=2,
        max_row=len(months) + 1
    )

    monthly_chart.add_data(
        monthly_data,
        titles_from_data=True
    )
    monthly_chart.set_categories(monthly_categories)


    dashboard.add_chart(monthly_chart, "A17")

if products:
    product_chart = BarChart()
    product_chart.type = "bar"
    product_chart.style = 11
    product_chart.title = "Top 10 Products by Revenue"
    # In a horizontal bar chart, OpenPyXL maps x_axis to the category axis
    # and y_axis to the numeric value axis; keep rendered labels aligned.
    product_chart.x_axis.title = "Product"
    product_chart.y_axis.title = "Revenue"
    product_chart.height = 8
    product_chart.width = 13.2
    # Keep chart data on a visible helper sheet for mobile spreadsheet apps.
    product_chart.visible_cells_only = True
    # A horizontal bar chart uses a left category axis and bottom value axis.
    product_chart.x_axis.axPos = "l"
    product_chart.y_axis.axPos = "b"

    product_data = Reference(
        chart_data_ws,
        min_col=2,
        min_row=1,
        max_row=11,
    )
    product_categories = Reference(
        chart_data_ws,
        min_col=1,
        min_row=2,
        max_row=11,
    )
    product_chart.add_data(product_data, titles_from_data=True)
    # Explicit string reference keeps product labels as text categories.
    product_chart.series[0].cat = AxDataSource(
        strRef=StrRef(f="'Chart Data'!$A$2:$A$11")
    )

    dashboard.add_chart(product_chart, "E17")


# =========================================================
# NUMBER FORMATTING AND CONDITIONAL FORMATTING
# =========================================================

for ws in [monthly_ws, product_ws, region_ws, rep_ws]:
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            if cell.column in [2, 3]:
                cell.number_format = CURRENCY_FORMAT

    ws.freeze_panes = "A2"
    ws.sheet_view.showGridLines = False

for ws in [product_ws, region_ws, rep_ws]:
    ws.conditional_formatting.add(
        f"B2:B{ws.max_row}",
        CellIsRule(
            operator="greaterThan",
            formula=["0"],
            fill=fill(LIGHT_GREEN),
        ),
    )


# =========================================================
# REPORT PRINT LAYOUTS
# =========================================================

def configure_report_print(ws, end_column, end_row, orientation="landscape"):
    """Keep report printing compact without removing prepared formula rows."""
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = orientation
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    # Allow longer client datasets to continue onto additional pages.
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = 0.3
    ws.page_margins.right = 0.3
    ws.page_margins.top = 0.45
    ws.page_margins.bottom = 0.45
    ws.print_area = f"A1:{end_column}{max(1, end_row)}"
    ws.print_title_rows = "1:1"
    ws.print_options.horizontalCentered = True
    ws.sheet_view.showGridLines = False


# Print only populated analysis rows; keep all 50 prepared slots and formulas.
configure_report_print(monthly_ws, "E", len(months) + 1)
configure_report_print(product_ws, "E", len(products) + 1)
configure_report_print(region_ws, "E", len(regions) + 1)
configure_report_print(rep_ws, "E", len(representatives) + 1)


# =========================================================
# INSTRUCTIONS SHEET
# =========================================================

setup_sheet(instructions_ws)

instructions = [
    ["SALES PERFORMANCE DASHBOARD V2"],
    ["Purpose", "Explore sales performance using interactive filters."],
    ["Start Date", "Choose the first date of the reporting period."],
    ["End Date", "Choose the last date of the reporting period."],
    ["Product", "Choose a product or All."],
    ["Region", "Choose a region or All."],
    ["Sales Representative", "Choose a representative or All."],
    ["KPIs", "Revenue, profit, orders, units, margin and average order value."],
    ["Charts", "Monthly revenue/profit and the top 10 products by revenue."],
    ["Chart Data", "Visible automatic chart-source sheet. Do not edit its formulas; it is kept visible for better mobile-app compatibility."],
    ["Sales Data", "Contains the original sales records and calculated fields."],
    
    [
        "New Data",
        "Enter new records in the next blank row on Sales Data (up to 2,000 rows). Columns A:J are inputs; K:O are calculated. The default print area covers the current sample rows; expand it to the last populated row before printing additional records.",
    ],
    [
        "New Categories",
        "Add products, regions or sales representatives in the next blank row of the matching column on the visible Lists sheet. The dashboard dropdowns and analysis support up to 50 values per dimension.",
    ],
    [
        "Important",
        "Dashboard filters update KPIs and charts. Monthly Trends covers months in the source CSV; regenerate from an expanded CSV to add new months.",
    ],
]

for row in instructions:
    instructions_ws.append(row)

instructions_ws.merge_cells("A1:B1")
style_title(instructions_ws["A1"])
instructions_ws.column_dimensions["A"].width = 24
instructions_ws.column_dimensions["B"].width = 85

for row in instructions_ws.iter_rows(min_row=2):
    row[0].font = Font(bold=True, color=NAVY)
    row[0].fill = fill(LIGHT_BLUE)
    row[0].alignment = Alignment(vertical="top")
    row[1].alignment = Alignment(wrap_text=True, vertical="top")

for row_num in range(2, instructions_ws.max_row + 1):
    instructions_ws.row_dimensions[row_num].height = 30

# Keep the complete guide readable on one landscape page.
instructions_ws.sheet_properties.pageSetUpPr.fitToPage = True
instructions_ws.page_setup.orientation = "landscape"
instructions_ws.page_setup.paperSize = instructions_ws.PAPERSIZE_A4
instructions_ws.page_setup.fitToWidth = 1
instructions_ws.page_setup.fitToHeight = 1
instructions_ws.page_margins.left = 0.3
instructions_ws.page_margins.right = 0.3
instructions_ws.page_margins.top = 0.35
instructions_ws.page_margins.bottom = 0.35
instructions_ws.print_area = f"A1:B{instructions_ws.max_row}"
instructions_ws.print_title_rows = "1:1"
instructions_ws.print_options.horizontalCentered = True

# =========================================================
# FINAL DASHBOARD FORMATTING
# =========================================================

for col in range(1, 9):
    dashboard.column_dimensions[get_column_letter(col)].width = 17

for row_num in [9, 10, 13, 14]:
    dashboard.row_dimensions[row_num].height = 25

dashboard.sheet_view.zoomScale = 85

# Extend the worksheet's used-cell range through the chart objects.
# Some mobile spreadsheet renderers use this range when scrolling.
for row_num in range(17, 35):
    for col_num in range(1, 9):
        cell = dashboard.cell(row=row_num, column=col_num, value="")
        # A harmless blank-cell style makes the range persist in the XLSX dimension.
        cell.fill = fill(WHITE)

# Keep the complete dashboard and both charts together when printed or exported.
dashboard.sheet_properties.pageSetUpPr.fitToPage = True
dashboard.page_setup.orientation = "landscape"
dashboard.page_setup.fitToWidth = 1
dashboard.page_setup.fitToHeight = 1
dashboard.page_margins.left = 0.25
dashboard.page_margins.right = 0.25
dashboard.page_margins.top = 0.35
dashboard.page_margins.bottom = 0.35
dashboard.print_area = "A1:H34"
dashboard.print_options.horizontalCentered = True

# =========================================================
# WORKBOOK CALCULATION SETTINGS
# =========================================================

try:
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
except AttributeError:
    pass

# =========================================================
# SAVE WORKBOOK
# =========================================================

wb.save(OUTPUT_FILE)

print("Sales Performance Dashboard V2 created successfully.")
print(f"Output file: {OUTPUT_FILE}")
print(f"Sales records: {len(sales)}")
print(f"Products: {len(products)}")
print(f"Regions: {len(regions)}")
print(f"Sales representatives: {len(representatives)}")

    

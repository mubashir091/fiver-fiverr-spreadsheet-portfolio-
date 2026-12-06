from pathlib import Path
from datetime import date
from collections import defaultdict

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.utils import get_column_letter
from openpyxl.workbook.properties import CalcProperties

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table as PDFTable, TableStyle, PageBreak

# ============================================================
# BUSINESS FINANCE MANAGER | FICTIONAL DEMO DATA
# ============================================================
BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "output"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
WORKBOOK_PATH = OUTPUT_DIR / "business_finance_manager.xlsx"
PDF_PATH = OUTPUT_DIR / "business_finance_report.pdf"

YEAR = 2026
CURRENCY = "USD"
CURRENCY_FORMAT = '$#,##0.00;[Red]-$#,##0.00'
DATE_FORMAT = "dd-mmm-yyyy"
MONTH_FORMAT = "mmm yyyy"

NAVY = "17365D"
BLUE = "4472C4"
LIGHT_BLUE = "D9EAF7"
PALE_BLUE = "EAF2F8"
TEAL = "0F6B78"
GREEN = "548235"
LIGHT_GREEN = "E2F0D9"
RED = "C00000"
LIGHT_RED = "FCE4D6"
GOLD = "BF9000"
LIGHT_GOLD = "FFF2CC"
WHITE = "FFFFFF"
DARK = "263238"
GREY = "667085"
LIGHT_GREY = "F2F4F7"
BORDER = "D0D7DE"

CATEGORIES = ["Sales", "Services", "Rent", "Marketing", "Salaries", "Utilities", "Supplies", "Transport", "Other"]
EXPENSE_CATEGORIES = ["Rent", "Marketing", "Salaries", "Utilities", "Supplies", "Transport", "Other"]
PAYMENT_METHODS = ["Cash", "Bank", "Card", "Online"]

# Fictional sample transactions: replace these with real business records.
TRANSACTIONS = [
    (date(2026, 1, 3), "Income", "Sales", "Product sales", 8500, "Bank"),
    (date(2026, 1, 5), "Expense", "Rent", "Office rent", 1800, "Bank"),
    (date(2026, 1, 8), "Expense", "Marketing", "Online advertising", 650, "Card"),
    (date(2026, 1, 12), "Income", "Services", "Consulting income", 3200, "Bank"),
    (date(2026, 1, 15), "Expense", "Utilities", "Electricity and internet", 350, "Cash"),
    (date(2026, 2, 2), "Income", "Sales", "Product sales", 9200, "Bank"),
    (date(2026, 2, 4), "Expense", "Rent", "Office rent", 1800, "Bank"),
    (date(2026, 2, 9), "Expense", "Salaries", "Staff salaries", 2400, "Bank"),
    (date(2026, 2, 14), "Income", "Services", "Consulting income", 4100, "Bank"),
    (date(2026, 2, 18), "Expense", "Marketing", "Social media campaign", 500, "Card"),
    (date(2026, 3, 3), "Income", "Sales", "Product sales", 10500, "Bank"),
    (date(2026, 3, 5), "Expense", "Rent", "Office rent", 1800, "Bank"),
    (date(2026, 3, 10), "Expense", "Utilities", "Monthly utilities", 420, "Cash"),
    (date(2026, 3, 16), "Income", "Services", "Consulting income", 3800, "Bank"),
    (date(2026, 3, 20), "Expense", "Supplies", "Office supplies", 280, "Cash"),
    (date(2026, 4, 2), "Income", "Sales", "Product sales", 9800, "Bank"),
    (date(2026, 4, 6), "Expense", "Rent", "Office rent", 1800, "Bank"),
    (date(2026, 4, 11), "Expense", "Salaries", "Staff salaries", 2400, "Bank"),
    (date(2026, 4, 17), "Income", "Services", "Consulting income", 4500, "Bank"),
    (date(2026, 4, 22), "Expense", "Marketing", "Advertising campaign", 700, "Card"),
    (date(2026, 5, 3), "Income", "Sales", "Product sales", 11200, "Bank"),
    (date(2026, 5, 5), "Expense", "Rent", "Office rent", 1800, "Bank"),
    (date(2026, 5, 12), "Expense", "Utilities", "Monthly utilities", 390, "Cash"),
    (date(2026, 5, 18), "Income", "Services", "Consulting income", 4200, "Bank"),
]

MONTH_NAMES = [date(YEAR, m, 1).strftime("%b %Y") for m in range(1, 13)]


def style_title(ws, cell_range, text):
    ws.merge_cells(cell_range)
    cell = ws[cell_range.split(":")[0]]
    cell.value = text
    cell.font = Font(name="Aptos Display", size=19, bold=True, color=WHITE)
    cell.fill = PatternFill("solid", fgColor=NAVY)
    cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[cell.row].height = 36


def style_section(cell):
    cell.font = Font(name="Aptos", size=11, bold=True, color=WHITE)
    cell.fill = PatternFill("solid", fgColor=TEAL)
    cell.alignment = Alignment(vertical="center")


def style_header_row(ws, row_num, start_col, end_col):
    for col in range(start_col, end_col + 1):
        cell = ws.cell(row_num, col)
        cell.font = Font(name="Aptos", size=10, bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=BLUE)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(bottom=Side(style="thin", color=WHITE))
    ws.row_dimensions[row_num].height = 30


def apply_base_sheet(ws):
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5


def add_table(ws, name, ref):
    table = Table(displayName=name, ref=ref)
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2", showFirstColumn=False,
        showLastColumn=False, showRowStripes=True, showColumnStripes=False
    )
    ws.add_table(table)


# -------------------------- Workbook -------------------------
wb = Workbook()
dash = wb.active
dash.title = "Dashboard"
transactions_ws = wb.create_sheet("Transactions")
budget_ws = wb.create_sheet("Monthly Budget")
pl_ws = wb.create_sheet("Profit & Loss")
cf_ws = wb.create_sheet("Cash Flow")
guide_ws = wb.create_sheet("Instructions")

for sheet in wb.worksheets:
    apply_base_sheet(sheet)

# TRANSACTIONS
style_title(transactions_ws, "A1:G1", "TRANSACTION REGISTER")
transactions_ws["A2"] = "Enter one transaction per row. Use positive amounts; choose Income or Expense in the Type column."
transactions_ws.merge_cells("A2:G2")
transactions_ws["A2"].font = Font(italic=True, color=GREY, size=10)
headers = ["Date", "Type", "Category", "Description", "Amount", "Payment Method", "Month"]
for col, value in enumerate(headers, start=1):
    transactions_ws.cell(4, col, value)
style_header_row(transactions_ws, 4, 1, 7)

for row_idx, record in enumerate(TRANSACTIONS, start=5):
    for col_idx, value in enumerate(record, start=1):
        transactions_ws.cell(row_idx, col_idx, value)
    transactions_ws.cell(row_idx, 7, f'=IF(A{row_idx}="","",TEXT(A{row_idx},"mmm yyyy"))')

# Extend the transaction table and formulas to support up to 1,000 entries.
for row_idx in range(5, 1005):
    if row_idx > 4 + len(TRANSACTIONS):
        transactions_ws.cell(row_idx, 7, f'=IF(A{row_idx}="","",TEXT(A{row_idx},"mmm yyyy"))')
    transactions_ws.cell(row_idx, 1).number_format = DATE_FORMAT
    transactions_ws.cell(row_idx, 5).number_format = CURRENCY_FORMAT
    for col_idx in range(1, 8):
        transactions_ws.cell(row_idx, col_idx).alignment = Alignment(vertical="center")

add_table(transactions_ws, "TransactionsTable", "A4:G1004")
transactions_ws.freeze_panes = "A5"
transactions_ws.auto_filter.ref = "A4:G1004"

# Input validations
v_type = DataValidation(type="list", formula1='"Income,Expense"', allow_blank=True)
v_category = DataValidation(type="list", formula1='"' + ",".join(CATEGORIES) + '"', allow_blank=True)
v_payment = DataValidation(type="list", formula1='"' + ",".join(PAYMENT_METHODS) + '"', allow_blank=True)
v_amount = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=True)
v_date = DataValidation(type="date", operator="between", formula1=f"DATE({YEAR},1,1)", formula2=f"DATE({YEAR},12,31)", allow_blank=True)
for validation in [v_type, v_category, v_payment, v_amount, v_date]:
    transactions_ws.add_data_validation(validation)
v_type.add("B5:B1004")
v_category.add("C5:C1004")
v_payment.add("F5:F1004")
v_amount.add("E5:E1004")
v_date.add("A5:A1004")
v_type.error = "Choose Income or Expense from the list."
v_category.error = "Choose a category from the list."
v_amount.error = "Enter an amount greater than zero."
v_date.error = f"For this sample workbook, enter a date in {YEAR}."

# Highlight partially completed entries so missing required fields are easy to spot.
transactions_ws.conditional_formatting.add(
    "A5:G1004",
    FormulaRule(
        formula=['AND(COUNTA($A5:$F5)>0,OR($A5="",$B5="",$C5="",$E5=""))'],
        fill=PatternFill("solid", fgColor=LIGHT_GOLD),
        font=Font(color=DARK),
    ),
)

transactions_ws.column_dimensions["A"].width = 16
transactions_ws.column_dimensions["B"].width = 15
transactions_ws.column_dimensions["C"].width = 18
transactions_ws.column_dimensions["D"].width = 32
transactions_ws.column_dimensions["E"].width = 17
transactions_ws.column_dimensions["F"].width = 19
transactions_ws.column_dimensions["G"].width = 16

# MONTHLY BUDGET: one budget line per month and expense category.
style_title(budget_ws, "A1:G1", "MONTHLY BUDGET & ACTUALS")
budget_ws["A2"] = "Edit the planned budget amounts for each month. Actuals are calculated from the Transactions sheet."
budget_ws.merge_cells("A2:G2")
budget_ws["A2"].font = Font(italic=True, color=GREY, size=10)
budget_headers = ["Month", "Category", "Planned Budget", "Actual Expenses", "Variance", "Status", "Usage %"]
for col, value in enumerate(budget_headers, start=1):
    budget_ws.cell(4, col, value)
style_header_row(budget_ws, 4, 1, 7)

monthly_budget_defaults = {
    "Rent": 2000, "Marketing": 800, "Salaries": 2500,
    "Utilities": 500, "Supplies": 400, "Transport": 300, "Other": 500,
}
row = 5
for month in range(1, 13):
    month_date = date(YEAR, month, 1)
    for category in EXPENSE_CATEGORIES:
        budget_ws.cell(row, 1, month_date)
        budget_ws.cell(row, 2, category)
        budget_ws.cell(row, 3, monthly_budget_defaults[category])
        budget_ws.cell(row, 4, f'=SUMIFS(Transactions!$E$5:$E$1004,Transactions!$B$5:$B$1004,"Expense",Transactions!$C$5:$C$1004,B{row},Transactions!$A$5:$A$1004,">="&A{row},Transactions!$A$5:$A$1004,"<"&EDATE(A{row},1))')
        budget_ws.cell(row, 5, f"=C{row}-D{row}")
        budget_ws.cell(row, 6, f'=IF(E{row}<0,"Over Budget",IF(D{row}=0,"No Spending","Within Budget"))')
        budget_ws.cell(row, 7, f'=IFERROR(D{row}/C{row},0)')
        budget_ws.cell(row, 1).number_format = MONTH_FORMAT
        for col in range(3, 6):
            budget_ws.cell(row, col).number_format = CURRENCY_FORMAT
        budget_ws.cell(row, 7).number_format = "0.0%"
        row += 1

budget_last = row - 1
add_table(budget_ws, "MonthlyBudgetTable", f"A4:G{budget_last}")
budget_ws.freeze_panes = "A5"
budget_ws.conditional_formatting.add(f"F5:F{budget_last}", FormulaRule(formula=['$F5="Over Budget"'], fill=PatternFill("solid", fgColor=LIGHT_RED), font=Font(color=RED, bold=True)))
budget_ws.conditional_formatting.add(f"F5:F{budget_last}", FormulaRule(formula=['$F5="Within Budget"'], fill=PatternFill("solid", fgColor=LIGHT_GREEN), font=Font(color=GREEN, bold=True)))
budget_ws.conditional_formatting.add(f"E5:E{budget_last}", CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", fgColor=LIGHT_RED)))
for col, width in {"A":16,"B":18,"C":19,"D":19,"E":17,"F":20,"G":14}.items():
    budget_ws.column_dimensions[col].width = width

# PROFIT & LOSS
style_title(pl_ws, "A1:F1", "PROFIT & LOSS STATEMENT")
pl_ws["A2"] = "Monthly income and expense summary calculated from the transaction register."
pl_ws.merge_cells("A2:F2")
pl_ws["A2"].font = Font(italic=True, color=GREY, size=10)
pl_headers = ["Month", "Income", "Expenses", "Net Profit", "Profit Margin", "Expense Ratio"]
for col, value in enumerate(pl_headers, start=1):
    pl_ws.cell(4, col, value)
style_header_row(pl_ws, 4, 1, 6)
for month in range(1, 13):
    r = month + 4
    pl_ws.cell(r, 1, date(YEAR, month, 1))
    pl_ws.cell(r, 2, f'=SUMIFS(Transactions!$E$5:$E$1004,Transactions!$B$5:$B$1004,"Income",Transactions!$A$5:$A$1004,">="&A{r},Transactions!$A$5:$A$1004,"<"&EDATE(A{r},1))')
    pl_ws.cell(r, 3, f'=SUMIFS(Transactions!$E$5:$E$1004,Transactions!$B$5:$B$1004,"Expense",Transactions!$A$5:$A$1004,">="&A{r},Transactions!$A$5:$A$1004,"<"&EDATE(A{r},1))')
    pl_ws.cell(r, 4, f"=B{r}-C{r}")
    pl_ws.cell(r, 5, f"=IFERROR(D{r}/B{r},0)")
    pl_ws.cell(r, 6, f"=IFERROR(C{r}/B{r},0)")
    pl_ws.cell(r, 1).number_format = MONTH_FORMAT
    for c in range(2, 5):
        pl_ws.cell(r, c).number_format = CURRENCY_FORMAT
    pl_ws.cell(r, 5).number_format = "0.0%"
    pl_ws.cell(r, 6).number_format = "0.0%"
pl_ws["A17"] = "YEAR TOTAL"
for col in range(2, 5):
    letter = get_column_letter(col)
    pl_ws.cell(17, col, f"=SUM({letter}5:{letter}16)")
    pl_ws.cell(17, col).number_format = CURRENCY_FORMAT
pl_ws["E17"] = "=IFERROR(D17/B17,0)"
pl_ws["F17"] = "=IFERROR(C17/B17,0)"
pl_ws["E17"].number_format = "0.0%"
pl_ws["F17"].number_format = "0.0%"
for c in range(1, 7):
    pl_ws.cell(17, c).font = Font(bold=True, color=NAVY)
    pl_ws.cell(17, c).fill = PatternFill("solid", fgColor=LIGHT_BLUE)
pl_ws.freeze_panes = "A5"
for col, width in {"A":17,"B":19,"C":19,"D":19,"E":17,"F":17}.items():
    pl_ws.column_dimensions[col].width = width

# CASH FLOW
style_title(cf_ws, "A1:G1", "CASH FLOW STATEMENT")
cf_ws["A2"] = "Set the opening cash balance in January. Later opening balances roll forward from the prior month's closing balance."
cf_ws.merge_cells("A2:G2")
cf_ws["A2"].font = Font(italic=True, color=GREY, size=10)
cf_headers = ["Month", "Opening Cash", "Cash Inflow", "Cash Outflow", "Net Cash Flow", "Closing Cash", "Reconciliation"]
for col, value in enumerate(cf_headers, start=1):
    cf_ws.cell(4, col, value)
style_header_row(cf_ws, 4, 1, 7)
for month in range(1, 13):
    r = month + 4
    cf_ws.cell(r, 1, date(YEAR, month, 1))
    if month == 1:
        cf_ws.cell(r, 2, 5000)  # Fictional opening cash balance; user can change it.
    else:
        cf_ws.cell(r, 2, f"=F{r-1}")
    cf_ws.cell(r, 3, f"='Profit & Loss'!B{month+4}")
    cf_ws.cell(r, 4, f"='Profit & Loss'!C{month+4}")
    cf_ws.cell(r, 5, f"=C{r}-D{r}")
    cf_ws.cell(r, 6, f"=B{r}+E{r}")
    cf_ws.cell(r, 7, f'=IF(ABS(F{r}-(B{r}+E{r}))<0.01,"OK","CHECK")')
    cf_ws.cell(r, 1).number_format = MONTH_FORMAT
    for c in range(2, 7):
        cf_ws.cell(r, c).number_format = CURRENCY_FORMAT
cf_ws["A17"] = "YEAR MOVEMENT"
for col in range(3, 6):
    letter = get_column_letter(col)
    cf_ws.cell(17, col, f"=SUM({letter}5:{letter}16)")
    cf_ws.cell(17, col).number_format = CURRENCY_FORMAT
cf_ws["B17"] = "=B5"
cf_ws["F17"] = "=F16"
for c in range(1, 8):
    cf_ws.cell(17, c).font = Font(bold=True, color=NAVY)
    cf_ws.cell(17, c).fill = PatternFill("solid", fgColor=LIGHT_BLUE)
cf_ws.freeze_panes = "A5"
for col, width in {"A":17,"B":19,"C":19,"D":19,"E":19,"F":19,"G":18}.items():
    cf_ws.column_dimensions[col].width = width

# DASHBOARD
style_title(dash, "A1:L1", "BUSINESS FINANCE MANAGER")
dash.merge_cells("A2:L2")
dash["A2"] = f"Management overview | Reporting currency: {CURRENCY} | Sample data: fictional {YEAR} transactions"
dash["A2"].font = Font(italic=True, color=GREY, size=10)
dash["A2"].alignment = Alignment(horizontal="left")

# User-controlled filters. Change the start/end dates for any reporting period.
dash["A4"] = "Start Date"
dash["B4"] = date(YEAR, 1, 1)
dash["C4"] = "End Date"
dash["D4"] = date(YEAR, 12, 31)
dash["E4"] = "Category"
dash["F4"] = "All"
for cell_ref in ["A4", "C4", "E4"]:
    dash[cell_ref].font = Font(bold=True, color=WHITE)
    dash[cell_ref].fill = PatternFill("solid", fgColor=TEAL)
    dash[cell_ref].alignment = Alignment(horizontal="center")
for cell_ref in ["B4", "D4", "F4"]:
    dash[cell_ref].font = Font(bold=True, color=NAVY)
    dash[cell_ref].fill = PatternFill("solid", fgColor=LIGHT_BLUE)
    dash[cell_ref].alignment = Alignment(horizontal="center")
dash["B4"].number_format = DATE_FORMAT
dash["D4"].number_format = DATE_FORMAT

filter_date = DataValidation(type="date", operator="between", formula1=f"DATE({YEAR},1,1)", formula2=f"DATE({YEAR},12,31)", allow_blank=False)
filter_category = DataValidation(type="list", formula1='"All,' + ",".join(CATEGORIES) + '"', allow_blank=False)
dash.add_data_validation(filter_date)
dash.add_data_validation(filter_category)
filter_date.add("B4")
filter_date.add("D4")
filter_category.add("F4")
valid_date_order = DataValidation(type="custom", formula1="=D4>=B4", allow_blank=False)
valid_date_order.error = "End Date must be on or after Start Date."
valid_date_order.errorTitle = "Invalid reporting period"
dash.add_data_validation(valid_date_order)
valid_date_order.add("D4")
dash["B4"].comment = None

# KPI cards: values respond to the selected date range and category.
kpi_specs = [
    ("A6", "A7", "TOTAL INCOME", '=IF($F$4="All",SUMIFS(Transactions!$E$5:$E$1004,Transactions!$B$5:$B$1004,"Income",Transactions!$A$5:$A$1004,">="&$B$4,Transactions!$A$5:$A$1004,"<="&$D$4),SUMIFS(Transactions!$E$5:$E$1004,Transactions!$B$5:$B$1004,"Income",Transactions!$C$5:$C$1004,$F$4,Transactions!$A$5:$A$1004,">="&$B$4,Transactions!$A$5:$A$1004,"<="&$D$4))'),
    ("D6", "D7", "TOTAL EXPENSES", '=IF($F$4="All",SUMIFS(Transactions!$E$5:$E$1004,Transactions!$B$5:$B$1004,"Expense",Transactions!$A$5:$A$1004,">="&$B$4,Transactions!$A$5:$A$1004,"<="&$D$4),SUMIFS(Transactions!$E$5:$E$1004,Transactions!$B$5:$B$1004,"Expense",Transactions!$C$5:$C$1004,$F$4,Transactions!$A$5:$A$1004,">="&$B$4,Transactions!$A$5:$A$1004,"<="&$D$4))'),
    ("G6", "G7", "NET PROFIT", "=A7-D7"),
    ("J6", "J7", "PROFIT MARGIN", "=IFERROR(G7/A7,0)"),
    ("A9", "A10", "BUDGET REMAINING", '=IF(OR($F$4="Sales",$F$4="Services"),"N/A",IF($F$4="All",SUMIFS(\'Monthly Budget\'!$C$5:$C$88,\'Monthly Budget\'!$A$5:$A$88,">="&EOMONTH($B$4,-1)+1,\'Monthly Budget\'!$A$5:$A$88,"<="&EOMONTH($D$4,0))-SUMIFS(\'Monthly Budget\'!$D$5:$D$88,\'Monthly Budget\'!$A$5:$A$88,">="&EOMONTH($B$4,-1)+1,\'Monthly Budget\'!$A$5:$A$88,"<="&EOMONTH($D$4,0)),SUMIFS(\'Monthly Budget\'!$C$5:$C$88,\'Monthly Budget\'!$B$5:$B$88,$F$4,\'Monthly Budget\'!$A$5:$A$88,">="&EOMONTH($B$4,-1)+1,\'Monthly Budget\'!$A$5:$A$88,"<="&EOMONTH($D$4,0))-SUMIFS(\'Monthly Budget\'!$D$5:$D$88,\'Monthly Budget\'!$B$5:$B$88,$F$4,\'Monthly Budget\'!$A$5:$A$88,">="&EOMONTH($B$4,-1)+1,\'Monthly Budget\'!$A$5:$A$88,"<="&EOMONTH($D$4,0))))'),
    ("D9", "D10", "CLOSING CASH (AS OF END DATE)", '=\'Cash Flow\'!$B$5+SUMIFS(Transactions!$E$5:$E$1004,Transactions!$B$5:$B$1004,"Income",Transactions!$A$5:$A$1004,">="&DATE(YEAR($D$4),1,1),Transactions!$A$5:$A$1004,"<="&$D$4)-SUMIFS(Transactions!$E$5:$E$1004,Transactions!$B$5:$B$1004,"Expense",Transactions!$A$5:$A$1004,">="&DATE(YEAR($D$4),1,1),Transactions!$A$5:$A$1004,"<="&$D$4)'),
    ("G9", "G10", "PLANNED BUDGET", '=IF(OR($F$4="Sales",$F$4="Services"),"N/A",IF($F$4="All",SUMIFS(\'Monthly Budget\'!$C$5:$C$88,\'Monthly Budget\'!$A$5:$A$88,">="&EOMONTH($B$4,-1)+1,\'Monthly Budget\'!$A$5:$A$88,"<="&EOMONTH($D$4,0)),SUMIFS(\'Monthly Budget\'!$C$5:$C$88,\'Monthly Budget\'!$B$5:$B$88,$F$4,\'Monthly Budget\'!$A$5:$A$88,">="&EOMONTH($B$4,-1)+1,\'Monthly Budget\'!$A$5:$A$88,"<="&EOMONTH($D$4,0))))'),
    ("J9", "J10", "BUDGET USED", '=IF(OR($F$4="Sales",$F$4="Services"),"N/A",IFERROR((G10-A10)/G10,0))'),
]

for label_cell, value_cell, label, formula in kpi_specs:
    dash[label_cell] = label
    dash[value_cell] = formula
    dash[label_cell].font = Font(bold=True, color=WHITE, size=9)
    dash[label_cell].fill = PatternFill("solid", fgColor=BLUE)
    dash[label_cell].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    dash[value_cell].font = Font(bold=True, color=NAVY, size=15)
    dash[value_cell].fill = PatternFill("solid", fgColor=PALE_BLUE)
    dash[value_cell].alignment = Alignment(horizontal="center", vertical="center")
    dash[value_cell].number_format = "0.0%" if "MARGIN" in label or "USED" in label else CURRENCY_FORMAT
    dash.row_dimensions[dash[label_cell].row].height = 23
    dash.row_dimensions[dash[value_cell].row].height = 32

# Chart source: monthly totals follow the selected category.
dash.merge_cells("A11:L11")
dash["A11"] = "Budget KPIs compare full calendar months touched by the selected dates, using full-month actual expenses. Other KPIs and charts use exact dates. Closing cash is cumulative through the End Date and is not category-filtered. Dashboard filters are dropdown-based in this version; native Excel slicers are not included."
dash["A11"].font = Font(italic=True, color=GREY, size=9)
dash["A11"].alignment = Alignment(wrap_text=True, vertical="center")
dash.row_dimensions[11].height = 28

dash["A13"] = "MONTHLY PERFORMANCE (selected category)"
dash.merge_cells("A13:F13")
style_section(dash["A13"])
chart_headers = ["Month", "Income", "Expenses", "Net Profit"]
for c, val in enumerate(chart_headers, start=1):
    dash.cell(14, c, val)
style_header_row(dash, 14, 1, 4)
for month in range(1, 13):
    r = month + 14
    dash.cell(r, 1, date(YEAR, month, 1))
    dash.cell(r, 2, f'=IF($F$4="All",SUMIFS(Transactions!$E$5:$E$1004,Transactions!$B$5:$B$1004,"Income",Transactions!$A$5:$A$1004,">="&MAX(A{r},$B$4),Transactions!$A$5:$A$1004,"<"&MIN(EDATE(A{r},1),$D$4+1)),SUMIFS(Transactions!$E$5:$E$1004,Transactions!$B$5:$B$1004,"Income",Transactions!$C$5:$C$1004,$F$4,Transactions!$A$5:$A$1004,">="&MAX(A{r},$B$4),Transactions!$A$5:$A$1004,"<"&MIN(EDATE(A{r},1),$D$4+1)))')
    dash.cell(r, 3, f'=IF($F$4="All",SUMIFS(Transactions!$E$5:$E$1004,Transactions!$B$5:$B$1004,"Expense",Transactions!$A$5:$A$1004,">="&MAX(A{r},$B$4),Transactions!$A$5:$A$1004,"<"&MIN(EDATE(A{r},1),$D$4+1)),SUMIFS(Transactions!$E$5:$E$1004,Transactions!$B$5:$B$1004,"Expense",Transactions!$C$5:$C$1004,$F$4,Transactions!$A$5:$A$1004,">="&MAX(A{r},$B$4),Transactions!$A$5:$A$1004,"<"&MIN(EDATE(A{r},1),$D$4+1)))')
    dash.cell(r, 4, f"=B{r}-C{r}")
    dash.cell(r, 1).number_format = MONTH_FORMAT
    for c in range(2, 5):
        dash.cell(r, c).number_format = CURRENCY_FORMAT

bar = BarChart()
bar.type = "col"
bar.style = 10
bar.title = "Income vs Expenses by Month"
bar.y_axis.title = CURRENCY
bar.x_axis.title = "Month"
bar.height = 8
bar.width = 16
bar_data = Reference(dash, min_col=2, max_col=3, min_row=14, max_row=26)
bar_cats = Reference(dash, min_col=1, min_row=15, max_row=26)
bar.add_data(bar_data, titles_from_data=True)
bar.set_categories(bar_cats)
bar.legend.position = "b"
dash.add_chart(bar, "F13")

line = LineChart()
line.style = 13
line.title = "Monthly Net Profit"
line.y_axis.title = CURRENCY
line.x_axis.title = "Month"
line.height = 8
line.width = 16
line_data = Reference(dash, min_col=4, min_row=14, max_row=26)
line.add_data(line_data, titles_from_data=True)
line.set_categories(bar_cats)
line.legend = None
dash.add_chart(line, "A29")

# Hide chart calculation helper table while keeping it available to charts.
dash.column_dimensions["A"].width = 19
dash.column_dimensions["B"].width = 17
dash.column_dimensions["C"].width = 17
dash.column_dimensions["D"].width = 19
dash.column_dimensions["E"].width = 16
dash.column_dimensions["F"].width = 16
dash.column_dimensions["G"].width = 16
dash.column_dimensions["H"].width = 16
dash.column_dimensions["I"].width = 4
dash.column_dimensions["J"].width = 17
dash.column_dimensions["K"].width = 15
dash.column_dimensions["L"].width = 15
dash.freeze_panes = "A5"
dash.sheet_view.zoomScale = 85

# INSTRUCTIONS
style_title(guide_ws, "A1:F1", "USER GUIDE & WORKBOOK NOTES")
sections = [
    ("1. Getting started", [
        "This workbook is a demonstration finance manager built with fictional 2026 sample transactions.",
        f"The reporting currency in this sample is {CURRENCY}. Change labels and number formats if your business uses another currency.",
        "Start on the Dashboard. Set the Start Date, End Date and Category filters to review a reporting period.",
    ]),
    ("2. Entering transactions", [
        "Open Transactions and add one transaction per row beneath the existing sample records.",
        f"Enter a real Excel date in {YEAR}, choose Income or Expense, choose a category, add a description and enter a positive amount. This sample workbook is set up for {YEAR}.",
        "Choose the payment method. The Month column is calculated automatically. Do not type over its formulas.",
        "The register is prepared for up to 1,000 transaction rows. Keep the column structure unchanged so reports continue to work.",
    ]),
    ("3. Monthly budgets", [
        "Open Monthly Budget and edit the Planned Budget amounts for each month and expense category.",
        "Actual Expenses, Variance, Status and Usage % calculate from the transaction register.",
        "A negative variance means actual expenses exceeded the planned budget.",
    ]),
    ("4. Profit & Loss", [
        "The Profit & Loss sheet summarizes income, expenses, net profit, profit margin and expense ratio by month.",
        "Net Profit = Income minus Expenses. Profit Margin = Net Profit divided by Income.",
    ]),
    ("5. Cash Flow", [
        f"The January opening cash balance is a fictional example of $5,000 for {YEAR}. Replace it with the actual opening cash balance for your reporting year.",
        "Each later month's opening cash rolls forward from the previous month's closing cash.",
        "Closing Cash = Opening Cash + Cash Inflow - Cash Outflow. This simple model assumes all recorded income and expenses affect cash in the same period.",
    ]),
    ("6. Important limitations", [
        "This is a management template, not accounting, tax, payroll or audit software.",
        "It does not currently track accounts receivable, accounts payable, loans, depreciation, inventory valuation, tax or bank reconciliation.",
        "Use a qualified accounting process for statutory reporting and verify all entries before making business decisions.",
        "Microsoft Excel is the primary target platform. This version uses Excel Tables, formulas, charts and dropdown filters; dashboard filters are formula-driven dropdowns, not native Excel slicers. WPS compatibility is secondary and supported where practical. Verify formulas, charts, validations and formatting in the client’s target spreadsheet application before delivery.",
    ]),
]
row = 3
for heading, bullets in sections:
    guide_ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    cell = guide_ws.cell(row, 1, heading)
    style_section(cell)
    row += 1
    for bullet in bullets:
        guide_ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        guide_ws.cell(row, 1, "• " + bullet)
        guide_ws.cell(row, 1).alignment = Alignment(wrap_text=True, vertical="top")
        guide_ws.cell(row, 1).font = Font(color=DARK, size=10)
        guide_ws.row_dimensions[row].height = 30 if len(bullet) > 105 else 22
        row += 1
    row += 1
for col in range(1, 7):
    guide_ws.column_dimensions[get_column_letter(col)].width = 18
guide_ws.column_dimensions["A"].width = 24
guide_ws.freeze_panes = "A3"

# Final polish AFTER all general styling so titles retain their intended hierarchy.
for sheet in wb.worksheets:
    for row_cells in sheet.iter_rows():
        for cell in row_cells:
            if cell.value is not None and cell.alignment == Alignment():
                cell.alignment = Alignment(vertical="center")
    sheet.sheet_properties.pageSetUpPr.fitToPage = True

# Re-apply key title styling after all formatting passes.
for sheet, title_cell in [(dash, "A1"), (transactions_ws, "A1"), (budget_ws, "A1"), (pl_ws, "A1"), (cf_ws, "A1"), (guide_ws, "A1")]:
    sheet[title_cell].font = Font(name="Aptos Display", size=19, bold=True, color=WHITE)
    sheet[title_cell].fill = PatternFill("solid", fgColor=NAVY)
    sheet[title_cell].alignment = Alignment(horizontal="left", vertical="center")

wb.calculation = CalcProperties(calcMode="auto", fullCalcOnLoad=True, forceFullCalc=True)
wb.save(WORKBOOK_PATH)

# ---------------------- PDF Sample Report --------------------
# The PDF is a static report for the included sample data. It is not linked live to Excel.
monthly = defaultdict(lambda: {"income": 0.0, "expenses": 0.0})
for tx_date, tx_type, category, description, amount, payment in TRANSACTIONS:
    key = tx_date.strftime("%b %Y")
    monthly[key]["income" if tx_type == "Income" else "expenses"] += amount

total_income = sum(v["income"] for v in monthly.values())
total_expenses = sum(v["expenses"] for v in monthly.values())
net_profit = total_income - total_expenses
profit_margin = net_profit / total_income if total_income else 0
opening_cash = 5000
closing_cash = opening_cash + net_profit

styles = getSampleStyleSheet()
styles.add(ParagraphStyle(name="ReportTitleCustom", parent=styles["Title"], fontName="Helvetica-Bold", fontSize=19, leading=23, textColor=colors.HexColor("#17365D"), alignment=TA_LEFT, spaceAfter=5))
styles.add(ParagraphStyle(name="Subtle", parent=styles["Normal"], fontSize=9, textColor=colors.HexColor("#667085"), leading=13))
styles.add(ParagraphStyle(name="SectionCustom", parent=styles["Heading2"], fontSize=12, textColor=colors.HexColor("#0F6B78"), spaceBefore=10, spaceAfter=6))

doc = SimpleDocTemplate(str(PDF_PATH), pagesize=landscape(A4), rightMargin=15*mm, leftMargin=15*mm, topMargin=14*mm, bottomMargin=14*mm)
story = [
    Paragraph("Business Finance Report", styles["ReportTitleCustom"]),
    Paragraph(f"Sample management report | {YEAR} | Currency: {CURRENCY} | All included records are fictional", styles["Subtle"]),
    Spacer(1, 8*mm),
    Paragraph("Financial Summary", styles["SectionCustom"]),
]
kpi_data = [
    ["Total Income", "Total Expenses", "Net Profit", "Profit Margin", "Closing Cash"],
    [f"${total_income:,.2f}", f"${total_expenses:,.2f}", f"${net_profit:,.2f}", f"{profit_margin:.1%}", f"${closing_cash:,.2f}"],
]
kpi_table = PDFTable(kpi_data, colWidths=[48*mm]*5, rowHeights=[10*mm, 14*mm])
kpi_table.setStyle(TableStyle([
    ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#17365D")),
    ("TEXTCOLOR", (0,0), (-1,0), colors.white),
    ("BACKGROUND", (0,1), (-1,1), colors.HexColor("#EAF2F8")),
    ("TEXTCOLOR", (0,1), (-1,1), colors.HexColor("#17365D")),
    ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
    ("FONTNAME", (0,1), (-1,1), "Helvetica-Bold"),
    ("FONTSIZE", (0,0), (-1,-1), 9),
    ("ALIGN", (0,0), (-1,-1), "CENTER"),
    ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
    ("BOX", (0,0), (-1,-1), 0.5, colors.HexColor("#D0D7DE")),
    ("INNERGRID", (0,0), (-1,-1), 0.4, colors.white),
]))
story += [kpi_table, Spacer(1, 6*mm), Paragraph("Monthly Profit & Loss", styles["SectionCustom"])]
report_rows = [["Month", "Income", "Expenses", "Net Profit", "Profit Margin"]]
for month in range(1, 13):
    label = date(YEAR, month, 1).strftime("%b %Y")
    vals = monthly[label]
    profit = vals["income"] - vals["expenses"]
    margin = profit / vals["income"] if vals["income"] else 0
    report_rows.append([label, f"${vals['income']:,.2f}", f"${vals['expenses']:,.2f}", f"${profit:,.2f}", f"{margin:.1%}"])
report_rows.append(["YEAR TOTAL", f"${total_income:,.2f}", f"${total_expenses:,.2f}", f"${net_profit:,.2f}", f"{profit_margin:.1%}"])
report_table = PDFTable(report_rows, colWidths=[40*mm, 42*mm, 42*mm, 42*mm, 42*mm], repeatRows=1)
report_table.setStyle(TableStyle([
    ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#4472C4")),
    ("TEXTCOLOR", (0,0), (-1,0), colors.white),
    ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
    ("FONTNAME", (0,-1), (-1,-1), "Helvetica-Bold"),
    ("BACKGROUND", (0,-1), (-1,-1), colors.HexColor("#D9EAF7")),
    ("FONTSIZE", (0,0), (-1,-1), 8),
    ("ALIGN", (1,1), (-1,-1), "RIGHT"),
    ("ALIGN", (0,0), (0,-1), "LEFT"),
    ("ROWBACKGROUNDS", (0,1), (-1,-2), [colors.white, colors.HexColor("#F2F4F7")]),
    ("GRID", (0,0), (-1,-1), 0.4, colors.HexColor("#D0D7DE")),
    ("TOPPADDING", (0,0), (-1,-1), 5),
    ("BOTTOMPADDING", (0,0), (-1,-1), 5),
]))
story += [report_table, Spacer(1, 5*mm), Paragraph("Notes", styles["SectionCustom"]),
          Paragraph("This PDF is a static summary of the fictional sample transactions included with the workbook. It does not update when the workbook is edited. The workbook is designed primarily for Microsoft Excel, with WPS compatibility supported where practical. Dashboard filters in this version are dropdown-based rather than native Excel slicers. The cash closing figure assumes all recorded income and expenses affect cash in the same period and starts from the sample opening balance shown in the Cash Flow sheet.", styles["Subtle"])]
doc.build(story)

print(f"Excel workbook created: {WORKBOOK_PATH}")
print(f"PDF sample report created: {PDF_PATH}")
print(f"Sample totals | Income: {total_income:.2f} | Expenses: {total_expenses:.2f} | Net profit: {net_profit:.2f}")

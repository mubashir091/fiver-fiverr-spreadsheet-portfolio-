from pathlib import Path
from datetime import date, datetime
from xml.sax.saxutils import escape
from collections import defaultdict
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.workbook.properties import CalcProperties
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table as PDFTable, TableStyle
from finance_logic import summarize_inventory_cogs

# Shared portfolio styling (design-only integration; finance logic remains local).
import sys
from copy import copy
REPO_ROOT = Path(__file__).resolve().parents[2]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))
from template.design_system import (
    PALETTE, FONT_NAME, apply_workbook_theme, style_header, style_chart,
)


BASE = Path(__file__).resolve().parent
OUT = BASE / "output"
OUT.mkdir(parents=True, exist_ok=True)
XLSX = OUT / "business_finance_manager.xlsx"
PDF = OUT / "business_finance_report.pdf"
YEAR, CURRENCY, TAX_RATE = 2026, "USD", 0.10
BUSINESS_NAME = "Sample Business"
CUR_FMT = '#,##0.00;[Red]-#,##0.00'
DATE_FMT = "dd-mmm-yyyy"
NAVY, BLUE, TEAL = "17365D", "4472C4", "0F6B78"
PALE, LIGHT, WHITE, DARK, GREY = "EAF2F8", "D9EAF7", "FFFFFF", "263238", "667085"
RED, GREEN, GOLD = "C00000", "548235", "BF9000"
ACCOUNTS = ["Cash", "Bank", "Accounts Receivable", "Inventory", "Accounts Payable", "Sales Revenue", "Service Revenue", "Cost of Goods Sold", "Rent Expense", "Payroll Expense", "Tax Payable", "Owner Capital"]
CATEGORIES = ["Sales", "Services", "Rent", "Marketing", "Salaries", "Utilities", "Supplies", "Inventory", "Transport", "Other"]
PAYMENTS = ["Cash", "Bank", "Card", "Online", "Transfer"]
STAGES = ["Open", "Partially Paid", "Paid", "Overdue", "Void"]

def title(ws, area, text):
    ws.merge_cells(area)
    c = ws[area.split(":")[0]]
    c.value = text
    c.font = Font(name="Aptos Display", size=18, bold=True, color=WHITE)
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[c.row].height = 34

def header(ws, row, cols):
    for c in range(1, cols + 1):
        x = ws.cell(row, c)
        x.font = Font(bold=True, color=WHITE)
        x.fill = PatternFill("solid", fgColor=BLUE)
        x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 30

def table(ws, name, ref):
    t = Table(displayName=name, ref=ref)
    t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True, showColumnStripes=False)
    ws.add_table(t)

def setup(ws):
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A5"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

def widths(ws, values):
    for col, width in values.items():
        ws.column_dimensions[col].width = width

wb = Workbook()
dash = wb.active
dash.title = "Dashboard"
names = ["Settings", "Chart of Accounts", "Journal", "Receivables", "Payables", "Bank Statement", "Payroll", "Tax", "Inventory", "Transactions", "Monthly Budget", "Profit & Loss", "Cash Flow", "Instructions", "Reconciliation"]
sheets = {n: wb.create_sheet(n) for n in names}
for ws in wb.worksheets:
    setup(ws)

# SETTINGS
ws = sheets["Settings"]
title(ws, "A1:H1", "BUSINESS SETTINGS")
for r in [["Setting", "Value", "Description"], ["Reporting Year", YEAR, "Change to the business reporting year."], ["Currency Code", CURRENCY, "Three-letter ISO currency code, e.g. USD, PKR, GBP."], ["Default Tax Rate", TAX_RATE, "Editable demonstration rate; verify local rules before use."], ["Opening Cash Balance", 5000, "Opening cash/bank amount for the reporting year."], ["Business Name", BUSINESS_NAME, "Replace with the client business name."], ["Data Capacity", "Transactions: 1,000 rows; Journal: 500 lines; AR/AP: 200 rows.", "Import or paste client data into the prepared input tables."]]:
    ws.append(r)
header(ws, 2, 3)
ws["E2"] = "Editable Transaction Categories"
ws["F2"] = "Dashboard Filter Options"
ws["G2"] = "COGS Sales Category"
ws["H2"] = "Inventory Purchase Category"
for i, category in enumerate(CATEGORIES, 3):
    ws.cell(i, 5, category)
    ws.cell(i + 1, 6, f"=E{i}")
ws["F3"] = "All"
ws["G3"] = "Sales"
ws["H3"] = "Inventory"
header(ws, 2, 8)
category_setting_validation = DataValidation(type="list", formula1="=FinanceCategories", allow_blank=False)
ws.add_data_validation(category_setting_validation)
category_setting_validation.add("G3")
category_setting_validation.add("H3")
wb.defined_names.add(DefinedName("FinanceCategories", attr_text="'Settings'!$E$3:$E$12"))
wb.defined_names.add(DefinedName("FinanceDashboardCategories", attr_text="'Settings'!$F$3:$F$13"))
ws["B5"].number_format = "0.0%"
ws["B6"].number_format = CUR_FMT
reporting_year_validation = DataValidation(type="whole", operator="between", formula1="2000", formula2="2100", allow_blank=False)
ws.add_data_validation(reporting_year_validation)
reporting_year_validation.add("B3")
currency_validation = DataValidation(
    type="custom",
    formula1="=AND(LEN(B4)=3,CODE(UPPER(LEFT(B4,1)))>=65,CODE(UPPER(LEFT(B4,1)))<=90,CODE(UPPER(MID(B4,2,1)))>=65,CODE(UPPER(MID(B4,2,1)))<=90,CODE(UPPER(RIGHT(B4,1)))>=65,CODE(UPPER(RIGHT(B4,1)))<=90)",
    allow_blank=False,
)
ws.add_data_validation(currency_validation)
currency_validation.add("B4")
tax_rate_validation = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=False)
ws.add_data_validation(tax_rate_validation)
tax_rate_validation.add("B5")
opening_cash_validation = DataValidation(
    type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=False,
)
ws.add_data_validation(opening_cash_validation)
opening_cash_validation.add("B6")
widths(ws, {"A":18,"B":22,"C":38,"E":16,"F":17,"G":16,"H":17})
for row_number in range(3, 8):
    ws.cell(row_number, 2).alignment = Alignment(vertical="center", indent=1)
    ws.cell(row_number, 3).alignment = Alignment(wrap_text=True, vertical="center", indent=2)
    ws.row_dimensions[row_number].height = 30
# The numeric Reporting Year is right-aligned by Excel; add extra internal padding
# so its final digit does not visually touch the Description column in print.
ws["B3"].alignment = Alignment(horizontal="right", vertical="center", indent=3)
ws["B8"].alignment = Alignment(wrap_text=True, vertical="center")
ws["C8"].alignment = Alignment(wrap_text=True, vertical="center")
ws.row_dimensions[8].height = 42

# CHART OF ACCOUNTS
ws = sheets["Chart of Accounts"]
title(ws, "A1:D1", "CHART OF ACCOUNTS")
ws.append(["Account Code", "Account Name", "Account Type", "Normal Balance"])
header(ws, 2, 4)
coa = [
("1000","Cash","Asset","Debit"),("1010","Bank","Asset","Debit"),("1100","Accounts Receivable","Asset","Debit"),
("1200","Inventory","Asset","Debit"),("2000","Accounts Payable","Liability","Credit"),("2100","Tax Payable","Liability","Credit"),
("3000","Owner Capital","Equity","Credit"),("4000","Sales Revenue","Revenue","Credit"),("4100","Service Revenue","Revenue","Credit"),
("5000","Cost of Goods Sold","Expense","Debit"),("5100","Rent Expense","Expense","Debit"),("5200","Payroll Expense","Expense","Debit")]
for x in coa: ws.append(x)
table(ws, "AccountsTable", "A2:D14")
widths(ws, {"A":18,"B":30,"C":20,"D":20})

# JOURNAL: each business event is entered as balanced debit/credit lines.
def journal_entry_check_formula(row):
    return (
        f'=IF(COUNTA(A{row}:F{row})=0,"",'
        f'IF(OR(LEN(TRIM(B{row}&""))=0,NOT(ISNUMBER(A{row})),'
        f'LEN(TRIM(D{row}&""))=0,'
        f'AND(E{row}<>"",NOT(ISNUMBER(E{row}))),'
        f'AND(F{row}<>"",NOT(ISNUMBER(F{row}))),'
        f'AND(ISNUMBER(E{row}),E{row}<0),'
        f'AND(ISNUMBER(F{row}),F{row}<0),'
        f'AND(IFERROR(E{row},0)>0,IFERROR(F{row},0)>0),'
        f'AND(IFERROR(E{row},0)<=0,IFERROR(F{row},0)<=0)),'
        f'"CHECK",IF(ABS(SUMIF($B$5:$B$504,B{row},$E$5:$E$504)-'
        f'SUMIF($B$5:$B$504,B{row},$F$5:$F$504))<0.01,"BALANCED","CHECK")))'
    )


ws = sheets["Journal"]
title(ws, "A1:H1", "GENERAL JOURNAL | DOUBLE-ENTRY LEDGER")
ws["A2"] = "Enter one line per account. Each journal reference must have equal total debits and credits."
ws.merge_cells("A2:H2")
for j, value in enumerate(["Date", "Journal Ref", "Description", "Account", "Debit", "Credit", "Period", "Entry Check"], 1): ws.cell(4, j, value)
header(ws, 4, 8)
journal = [
(date(YEAR,1,3),"J001","Owner opening funds","Bank",5000,0),
(date(YEAR,1,3),"J001","Owner opening funds","Owner Capital",0,5000),
(date(YEAR,1,5),"J002","Office rent paid","Rent Expense",1800,0),
(date(YEAR,1,5),"J002","Office rent paid","Bank",0,1800),
(date(YEAR,1,12),"J003","Consulting invoice issued","Accounts Receivable",3200,0),
(date(YEAR,1,12),"J003","Consulting invoice issued","Service Revenue",0,3200),
(date(YEAR,1,20),"J004","Customer payment received","Bank",3200,0),
(date(YEAR,1,20),"J004","Customer payment received","Accounts Receivable",0,3200),
(date(YEAR,2,2),"J005","Product sales","Bank",9200,0),
(date(YEAR,2,2),"J005","Product sales","Sales Revenue",0,9200),
(date(YEAR,2,4),"J006","Rent paid","Rent Expense",1800,0),
(date(YEAR,2,4),"J006","Rent paid","Bank",0,1800),
(date(YEAR,1,2),"J007","Inventory supplier invoice","Inventory",1420,0),
(date(YEAR,1,2),"J007","Inventory supplier invoice","Accounts Payable",0,1420),
(date(YEAR,2,2),"J008","Inventory supplier payment","Accounts Payable",1420,0),
(date(YEAR,2,2),"J008","Inventory supplier payment","Bank",0,1420),
(date(YEAR,1,31),"J009","January payroll","Payroll Expense",2500,0),
(date(YEAR,1,31),"J009","January payroll","Bank",0,2375),
(date(YEAR,1,31),"J009","January payroll","Tax Payable",0,125),
(date(YEAR,2,28),"J010","February payroll","Payroll Expense",2500,0),
(date(YEAR,2,28),"J010","February payroll","Bank",0,2375),
(date(YEAR,2,28),"J010","February payroll","Tax Payable",0,125),
(date(YEAR,2,2),"J011","Inventory cost of goods sold","Cost of Goods Sold",203.3333333333,0),
(date(YEAR,2,2),"J011","Inventory cost of goods sold","Inventory",0,203.3333333333)]
for i, rec in enumerate(journal, 5):
    ws.append(list(rec)+[f'=IF(A{i}="","",TEXT(A{i},"mmm yyyy"))',journal_entry_check_formula(i)])
for i in range(5,505):
    if i > 4+len(journal):
        ws.cell(i,7, f'=IF(A{i}="","",TEXT(A{i},"mmm yyyy"))')
        ws.cell(i,8, journal_entry_check_formula(i))
    ws.cell(i,1).number_format = DATE_FMT
    for c in (5,6): ws.cell(i,c).number_format = CUR_FMT
table(ws,"JournalTable","A4:H504")
# Keep a compact journal control summary inside the normal print area.
# The original totals row remains at row 505 for the full working ledger.
ws.merge_cells("A3:D3")
ws["A3"] = "JOURNAL TOTALS | ALL ENTRIES"
ws["A3"].font = Font(bold=True, color=WHITE)
ws["A3"].fill = PatternFill("solid", fgColor=NAVY)
ws["A3"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
for cell, formula in {
    "E3": "=E505", "F3": "=F505", "G3": "=G505", "H3": "=H505",
}.items():
    ws[cell] = formula
    ws[cell].font = Font(bold=True, color=NAVY)
    ws[cell].fill = PatternFill("solid", fgColor=PALE)
    ws[cell].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
for cell in ("E3", "F3", "G3"):
    ws[cell].number_format = CUR_FMT
ws.row_dimensions[3].height = 30
ws.merge_cells("A505:D505")
ws["A505"] = "JOURNAL TOTALS"
ws["E505"] = "=SUM(E5:E504)"
ws["F505"] = "=SUM(F5:F504)"
ws["G505"] = "=E505-F505"
ws["H505"] = '=IF(ABS(G505)<0.01,"BALANCED","CHECK TOTALS")'
for c in range(1, 9):
    cell = ws.cell(505, c)
    cell.fill = PatternFill("solid", fgColor=NAVY)
    cell.font = Font(bold=True, color=WHITE)
    cell.alignment = Alignment(horizontal="center", vertical="center")
for c in (5, 6, 7):
    ws.cell(505, c).number_format = CUR_FMT
ws.row_dimensions[505].height = 24
dv = DataValidation(type="list", formula1="=INDIRECT(\"'Chart of Accounts'!$B$3:$B$14\")", allow_blank=True)
ws.add_data_validation(dv); dv.add("D5:D504")
ws.conditional_formatting.add("H5:H504", FormulaRule(formula=['$H5="CHECK"'], fill=PatternFill("solid", fgColor="FCE4D6")))
widths(ws, {"A":16,"B":15,"C":32,"D":28,"E":17,"F":18,"G":18,"H":19})
# Keep monetary values and period labels visually separated in both worksheet and print views.
for row_number in range(3, 506):
    ws.cell(row_number, 6).alignment = Alignment(horizontal="right", vertical="center", indent=1)
    ws.cell(row_number, 7).alignment = Alignment(horizontal="left", vertical="center", indent=1)
# Center the date and journal reference independently for easier scanning in print and on screen.
for row_number in range(5, 505):
    ws.cell(row_number, 1).alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row_number, 2).alignment = Alignment(horizontal="center", vertical="center")

# AR / AP
def payment_balance_formula(row):
    return (
        f'=IF(COUNTA(A{row}:G{row})=0,"",'
        f'IF(OR(LEN(TRIM(A{row}&""))=0,NOT(ISNUMBER(F{row})),F{row}<=0,'
        f'AND(G{row}<>"",OR(NOT(ISNUMBER(G{row})),G{row}<0)),'
        f'AND(ISNUMBER(G{row}),G{row}>F{row})),"",'
        f'F{row}-IF(G{row}="",0,G{row})))'
    )


def payment_status_formula(row):
    return (
        f'=IF(COUNTA(A{row}:G{row},J{row})=0,"",'
        f'IF(LEN(TRIM(A{row}&""))=0,"MISSING REFERENCE",'
        f'IF(NOT(ISNUMBER(C{row})),"MISSING ISSUE DATE",'
        f'IF(NOT(ISNUMBER(D{row})),"MISSING DUE DATE",'
        f'IF(D{row}<C{row},"DUE DATE BEFORE ISSUE",'
        f'IF(OR(NOT(ISNUMBER(F{row})),F{row}<=0),"INVALID AMOUNT",'
        f'IF(AND(G{row}<>"",OR(NOT(ISNUMBER(G{row})),G{row}<0)),"INVALID PAYMENT",'
        f'IF(AND(ISNUMBER(G{row}),G{row}>F{row}),"OVERPAID",'
        f'IF(AND(J{row}<>"",NOT(ISNUMBER(J{row}))),"INVALID PAYMENT DATE",'
        f'IF(AND(ISNUMBER(G{row}),G{row}>0,NOT(ISNUMBER(J{row}))),"MISSING PAYMENT DATE",'
        f'IF(AND(ISNUMBER(J{row}),J{row}<C{row}),"PAYMENT DATE BEFORE ISSUE",'
        f'IF(H{row}<=0,"Paid",IF(TODAY()>D{row},"Overdue",'
        f'IF(G{row}>0,"Partially Paid","Open"))))))))))))))'
    )


for sheet_name, label, party, code in [("Receivables","ACCOUNTS RECEIVABLE","Customer","AR"),("Payables","ACCOUNTS PAYABLE","Supplier","AP")]:
    ws = sheets[sheet_name]
    title(ws,"A1:J1",label)
    ws.append(["Invoice/Bill No.",party,"Issue Date","Due Date","Description","Original Amount","Amount Paid","Balance","Status","Last Payment Date"])
    header(ws,2,10)
    sample = (
        [
            ("AR-001","Sample customer",date(YEAR,1,12),date(YEAR,1,31),"Consulting invoice J003",3200,3200,date(YEAR,1,20)),
        ] if sheet_name == "Receivables" else [
            ("AP-001","Sample supplier",date(YEAR,1,2),date(YEAR,2,2),"Inventory purchases J007/J008",1420,1420,date(YEAR,2,2)),
        ]
    )
    for r, x in enumerate(sample,3):
        ws.append(list(x[:7])+[payment_balance_formula(r),payment_status_formula(r),x[7]])
    for r in range(3,205):
        ws.cell(r,8,payment_balance_formula(r))
        ws.cell(r,9,payment_status_formula(r))
    for r in range(3,205):
        for c in (3,4,10): ws.cell(r,c).number_format=DATE_FMT
        for c in (6,7,8): ws.cell(r,c).number_format=CUR_FMT
    table(ws, sheet_name+"Table", "A2:J204")
    ws.conditional_formatting.add("I3:I204",FormulaRule(formula=['$I3="Overdue"'],fill=PatternFill("solid",fgColor="FCE4D6")))
    ws.conditional_formatting.add("I3:I204",FormulaRule(formula=['OR($I3="OVERPAID",$I3="MISSING DUE DATE",$I3="MISSING ISSUE DATE",$I3="MISSING PAYMENT DATE",$I3="MISSING REFERENCE")'],fill=PatternFill("solid",fgColor="FCE4D6")))
    widths(ws,{"A":18,"B":25,"C":16,"D":16,"E":32,"F":18,"G":18,"H":18,"I":24,"J":18})

# BANK STATEMENT & MATCHING
def bank_match_status_formula(row):
    return (
        f'=IF(COUNTA(A{row}:F{row})=0,"",'
        f'IF(NOT(ISNUMBER(A{row})),"INVALID DATE",'
        f'IF(LEN(TRIM(B{row}&""))=0,"MISSING BANK REF",'
        f'IF(OR(AND(D{row}<>"",NOT(ISNUMBER(D{row}))),'
        f'AND(E{row}<>"",NOT(ISNUMBER(E{row}))),'
        f'AND(ISNUMBER(D{row}),D{row}<0),AND(ISNUMBER(E{row}),E{row}<0),'
        f'AND(ISNUMBER(D{row}),ISNUMBER(E{row}),D{row}>0,E{row}>0),'
        f'AND(OR(D{row}="",D{row}=0),OR(E{row}="",E{row}=0))),'
        f'"CHECK AMOUNT",IF(F{row}="","UNMATCHED",'
        f'IF(COUNTIF(Journal!$B$5:$B$504,F{row})>0,"MATCHED","JOURNAL REF NOT FOUND"))))))'
    )


ws=sheets["Bank Statement"]
title(ws,"A1:G1","BANK STATEMENT & RECONCILIATION")
ws.append(["Statement Date","Bank Reference","Description","Money In","Money Out","Matched Journal Ref","Match Status"])
header(ws,2,7)
for r in range(3,203):
    ws.cell(r,7,bank_match_status_formula(r))
    ws.cell(r,1).number_format=DATE_FMT
    for c in (4,5): ws.cell(r,c).number_format=CUR_FMT
table(ws,"BankStatementTable","A2:G202")
ws["I2"]="Reconciliation guide"
ws["I3"]="Import or enter statement lines, then enter the matching Journal Ref. Review UNMATCHED rows and investigate timing, fees or missing entries."
ws["I3"].alignment=Alignment(wrap_text=True,vertical="top")
ws.column_dimensions["I"].width=65
ws.conditional_formatting.add("G3:G202",FormulaRule(formula=['$G3="UNMATCHED"'],fill=PatternFill("solid",fgColor="FFF2CC")))
ws.conditional_formatting.add("G3:G202",FormulaRule(formula=['$G3="JOURNAL REF NOT FOUND"'],fill=PatternFill("solid",fgColor="FCE4D6")))
widths(ws,{"A":17,"B":20,"C":34,"D":17,"E":17,"F":22,"G":20})

# PAYROLL
ws=sheets["Payroll"]
title(ws,"A1:J1","PAYROLL REGISTER")
ws.append(["Pay Date","Employee ID","Employee Name","Pay Period","Gross Pay","Deduction Rate","Deductions","Net Pay","Employer Cost","Notes"])
header(ws,2,10)
payroll=[(date(YEAR,1,31),"E001","Sample Employee",date(YEAR,1,1).strftime("%b %Y"),2500,0.05,"Illustrative only"),(date(YEAR,2,28),"E001","Sample Employee",date(YEAR,2,1).strftime("%b %Y"),2500,0.05,"Illustrative only")]
for r,x in enumerate(payroll,3):
    ws.append([*x[:6],f"=E{r}*F{r}",f"=E{r}-G{r}",f"=E{r}",x[6]])
for r in range(5,205):
    ws.cell(r,7,f'=IF(A{r}="","",E{r}*F{r})')
    ws.cell(r,8,f'=IF(A{r}="","",E{r}-G{r})')
    ws.cell(r,9,f'=IF(A{r}="","",E{r})')
for r in range(3,205):
    ws.cell(r,1).number_format=DATE_FMT
    ws.cell(r,6).number_format="0.0%"
    for c in (5,7,8,9): ws.cell(r,c).number_format=CUR_FMT
table(ws,"PayrollTable","A2:J204")
# Clearly labeled totals sit outside the input table, preserving all 202 entry rows.
ws.merge_cells("A205:D205")
ws["A205"]="PAYROLL TOTALS"
for cell, formula in {
    "E205": "=SUM(E3:E204)",
    "G205": "=SUM(G3:G204)",
    "H205": "=SUM(H3:H204)",
    "I205": "=SUM(I3:I204)",
}.items():
    ws[cell] = formula
    ws[cell].number_format = CUR_FMT
    ws[cell].alignment = Alignment(horizontal="center", vertical="center")
ws["J205"] = "Totals for all entered payroll records"
for cell in ws[205]:
    cell.fill = PatternFill("solid", fgColor=NAVY)
    cell.font = Font(bold=True, color=WHITE)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
for cell in ("E205", "G205", "H205", "I205"):
    ws[cell].number_format = CUR_FMT
ws.row_dimensions[205].height = 30

# A useful second-page summary replaces the nearly empty totals-only print page.
ws.merge_cells("A207:J207")
ws["A207"] = "PAYROLL SUMMARY"
ws["A207"].font = Font(bold=True, color=WHITE, size=15)
ws["A207"].fill = PatternFill("solid", fgColor=NAVY)
ws["A207"].alignment = Alignment(horizontal="left", vertical="center")
ws.row_dimensions[207].height = 30
ws.merge_cells("A208:J208")
ws["A208"] = "Live summary of the payroll records entered in the register above."
ws["A208"].font = Font(italic=True, color=GREY)
ws["A208"].alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[208].height = 24
summary_cards = [
    ("A210:C210", "Payroll Records", "D210:E210", '=COUNTIF(A3:A204,"<>")', "0"),
    ("F210:G210", "Gross Pay", "H210:J210", "=E205", CUR_FMT),
    ("A212:C212", "Total Deductions", "D212:E212", "=G205", CUR_FMT),
    ("F212:G212", "Net Pay", "H212:J212", "=H205", CUR_FMT),
    ("A214:C214", "Employer Cost", "D214:E214", "=I205", CUR_FMT),
    ("F214:G214", "Average Net Pay", "H214:J214", '=IFERROR(H205/COUNTIF(A3:A204,"<>"),0)', CUR_FMT),
]
for label_range, label_text, value_range, formula, number_format in summary_cards:
    ws.merge_cells(label_range)
    ws.merge_cells(value_range)
    label_cell = ws[label_range.split(":")[0]]
    value_cell = ws[value_range.split(":")[0]]
    label_cell.value = label_text
    label_cell.font = Font(bold=True, color=WHITE)
    label_cell.fill = PatternFill("solid", fgColor=BLUE)
    label_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    value_cell.value = formula
    value_cell.font = Font(bold=True, color=NAVY, size=13)
    value_cell.fill = PatternFill("solid", fgColor=PALE)
    value_cell.alignment = Alignment(horizontal="center", vertical="center")
    value_cell.number_format = number_format
for summary_row in (210, 212, 214):
    ws.row_dimensions[summary_row].height = 32

dv=DataValidation(type="decimal",operator="between",formula1="0",formula2="1",allow_blank=True)
ws.add_data_validation(dv);dv.add("F3:F204")
widths(ws,{"A":16,"B":15,"C":24,"D":17,"E":17,"F":17,"G":17,"H":17,"I":18,"J":30})

# TAX REGISTER
ws=sheets["Tax"]
title(ws,"A1:H1","TAX CALCULATION WORKSHEET")
ws["A2"]="Illustrative configurable tax estimate only. Confirm tax base, exemptions, filing rules and rates with local qualified guidance."
ws.merge_cells("A2:H2")
for j, value in enumerate(["Period","Taxable Sales/Income","Tax Rate","Output Tax","Eligible Input Tax","Estimated Net Tax","Payment Made","Estimated Balance"], 1): ws.cell(4, j, value)
header(ws,4,8)
for m in range(1,13):
    r=4+m
    ws.cell(r,1,f"=DATE(Settings!$B$3,{m},1)")
    ws.cell(r,2,f'=SUMIFS(Transactions!$E$3:$E$1004,Transactions!$B$3:$B$1004,"Income",Transactions!$A$3:$A$1004,">="&A{r},Transactions!$A$3:$A$1004,"<"&EDATE(A{r},1))')
    ws.cell(r,3,"=Settings!$B$5")
    ws.cell(r,4,f"=B{r}*C{r}")
    ws.cell(r,5,0)
    ws.cell(r,6,f"=D{r}-E{r}")
    ws.cell(r,7,0)
    ws.cell(r,8,f"=F{r}-G{r}")
    ws.cell(r,1).number_format="mmm yyyy"
    ws.cell(r,3).number_format="0.0%"
    for c in (2,4,5,6,7,8): ws.cell(r,c).number_format=CUR_FMT
table(ws,"TaxTable","A4:H16")
widths(ws,{"A":18,"B":23,"C":16,"D":18,"E":20,"F":20,"G":18,"H":20})

# INVENTORY - moving weighted average demonstration
ws=sheets["Inventory"]
title(ws,"A1:M1","INVENTORY & WEIGHTED-AVERAGE VALUATION")
ws["A2"]="Enter purchases and sales in date order. Column M shows current remaining stock value on the latest movement row for each SKU."
ws.merge_cells("A2:M2")
for j, value in enumerate(["Date","SKU","Item","Movement","Quantity","Unit Cost","Purchase Value","Sale COGS","Running Qty","Average Cost"], 1): ws.cell(4, j, value)
header(ws,4,10)
inv=[(date(YEAR,1,2),"SKU-001","Widget","Purchase",100,8),(date(YEAR,1,4),"SKU-002","Cable","Purchase",40,3),(date(YEAR,2,2),"SKU-001","Widget","Purchase",50,10),(date(YEAR,2,2),"SKU-001","Widget","Sale",20,0),(date(YEAR,2,2),"SKU-002","Cable","Sale",10,0)]
for x in inv: ws.append(list(x))
for r in range(5,208):
    if r==5:
        prior_qty="0"; prior_avg="0"
    else:
        prior_qty=f'(SUMIFS($E$5:$E${r-1},$B$5:$B${r-1},B{r},$D$5:$D${r-1},"Purchase")-SUMIFS($E$5:$E${r-1},$B$5:$B${r-1},B{r},$D$5:$D${r-1},"Sale"))'
        prior_avg=f'IFERROR(LOOKUP(2,1/($B$5:$B${r-1}=B{r}),$J$5:$J${r-1}),0)'
    ws.cell(r,7,f'=IF(AND(B{r}<>"",D{r}="Purchase"),E{r}*F{r},0)')
    ws.cell(r,8,f'=IF(AND(B{r}<>"",D{r}="Sale"),MIN(E{r},{prior_qty})*{prior_avg},0)')
    ws.cell(r,9,f'=IF(B{r}="","",{prior_qty}+IF(D{r}="Purchase",E{r},IF(D{r}="Sale",-E{r},0)))')
    ws.cell(r,10,f'=IF(B{r}="","",IF(I{r}<=0,0,IF(D{r}="Purchase",(({prior_qty})*({prior_avg})+G{r})/I{r},{prior_avg})))')
for r in range(5,208):
    ws.cell(r,1).number_format=DATE_FMT
    for c in (6,7,8,10): ws.cell(r,c).number_format=CUR_FMT
table(ws,"InventoryTable","A4:J207")
dv=DataValidation(type="list",formula1='"Purchase,Sale"',allow_blank=True)
ws.add_data_validation(dv);dv.add("D5:D207")
quantity_validation = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=True)
cost_validation = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
ws.add_data_validation(quantity_validation); quantity_validation.add("E5:E207")
ws.add_data_validation(cost_validation); cost_validation.add("F5:F207")
widths(ws,{"A":16,"B":16,"C":24,"D":16,"E":15,"F":17,"G":18,"H":18,"I":16,"J":18})

# TRANSACTION REGISTER (cash movements / quick reporting input)
ws=sheets["Transactions"]
title(ws,"A1:G1","CASH TRANSACTION REGISTER")
ws.append(["Date","Type","Category","Description","Amount","Payment Method","Reference"])
header(ws,2,7)
tx=[
    (date(YEAR,1,5),"Expense","Rent","Office rent",1800,"Bank","TX001"),
    (date(YEAR,1,20),"Income","Services","Consulting receipt",3200,"Bank","TX002"),
    (date(YEAR,2,2),"Income","Sales","Product sales",9200,"Bank","TX003"),
    (date(YEAR,2,2),"Expense","Inventory","Inventory supplier payment",1420,"Bank","TX004"),
    (date(YEAR,2,4),"Expense","Rent","Office rent",1800,"Bank","TX005"),
]
for x in tx: ws.append(x)
for r in range(5,1005):
    for c in (1,): ws.cell(r,c).number_format=DATE_FMT
    ws.cell(r,5).number_format=CUR_FMT
table(ws,"TransactionsTable","A2:G1004")
for col,vals in [("B",'"Income,Expense"'),("C","=FinanceCategories"),("F",'"'+",".join(PAYMENTS)+'"')]:
    dv=DataValidation(type="list",formula1=vals,allow_blank=True);ws.add_data_validation(dv);dv.add(f"{col}3:{col}1004")
widths(ws,{"A":16,"B":16,"C":20,"D":34,"E":18,"F":20,"G":18})

# BUDGET
ws=sheets["Monthly Budget"]
title(ws,"A1:G1","MONTHLY BUDGET & ACTUALS")
ws.append(["Month","Category","Planned Budget","Actual Expenses","Variance","Status","Usage %"])
header(ws,2,7)
for m in range(1,13):
    for cat,amt in [("Rent",2000),("Marketing",800),("Salaries",2500),("Utilities",500),("Supplies",400),("Transport",300),("Other",500)]:
        r=ws.max_row+1
        ws.append([f"=DATE(Settings!$B$3,{m},1)",cat,amt,f'=SUMIFS(Transactions!$E$3:$E$1004,Transactions!$B$3:$B$1004,"Expense",Transactions!$C$3:$C$1004,B{r},Transactions!$A$3:$A$1004,">="&A{r},Transactions!$A$3:$A$1004,"<"&EDATE(A{r},1))+IF(B{r}="Salaries",SUMIFS(Payroll!$I$3:$I$204,Payroll!$A$3:$A$204,">="&A{r},Payroll!$A$3:$A$204,"<"&EDATE(A{r},1)),0)',f"=C{r}-D{r}",f'=IF(E{r}<0,"Over Budget","Within Budget")',f"=IFERROR(D{r}/C{r},0)"])
        ws.cell(r,1).number_format="mmm yyyy"
        for c in (3,4,5): ws.cell(r,c).number_format=CUR_FMT
        ws.cell(r,7).number_format="0.0%"
table(ws,"BudgetTable","A2:G86")
widths(ws,{"A":17,"B":20,"C":20,"D":20,"E":18,"F":20,"G":15})

# PROFIT & LOSS, CASH FLOW
ws=sheets["Profit & Loss"]
title(ws,"A1:G1","PROFIT & LOSS")
ws.append(["Month","Income","Operating Expenses","Inventory COGS","Net Profit","Profit Margin","Expense Ratio"]);header(ws,2,7)
for m in range(1,13):
    r=m+2
    ws.append([
        f"=DATE(Settings!$B$3,{m},1)",
        f'=SUMIFS(Transactions!$E$3:$E$1004,Transactions!$B$3:$B$1004,"Income",Transactions!$A$3:$A$1004,">="&A{r},Transactions!$A$3:$A$1004,"<"&EDATE(A{r},1))',
        f'=SUMIFS(Transactions!$E$3:$E$1004,Transactions!$B$3:$B$1004,"Expense",Transactions!$C$3:$C$1004,"<>"&Settings!$H$3,Transactions!$A$3:$A$1004,">="&A{r},Transactions!$A$3:$A$1004,"<"&EDATE(A{r},1))+SUMIFS(Payroll!$I$3:$I$204,Payroll!$A$3:$A$204,">="&A{r},Payroll!$A$3:$A$204,"<"&EDATE(A{r},1))',
        f'=SUMIFS(Inventory!$H$5:$H$207,Inventory!$A$5:$A$207,">="&A{r},Inventory!$A$5:$A$207,"<"&EDATE(A{r},1))',
        f'=IF(SUMPRODUCT((Inventory!$K$5:$K$207<>"")*(Inventory!$K$5:$K$207<>"OK"))>0,"REVIEW INPUTS",B{r}-C{r}-D{r})',
        f'=IF(ISNUMBER(E{r}),IFERROR(E{r}/B{r},0),"REVIEW INPUTS")',
        f'=IF(ISNUMBER(E{r}),IFERROR((C{r}+D{r})/B{r},0),"REVIEW INPUTS")'
    ])
    ws.cell(r,1).number_format="mmm yyyy"
    for c in (2,3,4,5):ws.cell(r,c).number_format=CUR_FMT
    for c in (6,7):ws.cell(r,c).number_format="0.0%"
table(ws,"PLTable","A2:G14")
widths(ws, {"A":18, "B":18, "C":24, "D":18, "E":18, "F":18, "G":18})
ws.merge_cells("A16:G16")
pl_note = "Inventory purchase cash transactions matching Settings > Inventory Purchase Category are excluded from operating expenses; COGS is recognized when stock is sold. Net Profit, Profit Margin and Expense Ratio display REVIEW INPUTS if Inventory validation warnings exist."
ws["A16"] = pl_note
ws["A16"].font=Font(italic=True,color=GREY)
ws["A16"].alignment=Alignment(wrap_text=True,vertical="center")
estimated_note_lines = max(2, (len(pl_note) + 109) // 110)
ws.row_dimensions[16].height = max(54, estimated_note_lines * 14 + 10)
ws=sheets["Cash Flow"]
title(ws,"A1:F1","CASH FLOW")
ws.append(["Month","Opening Cash","Cash In","Cash Out","Net Movement","Closing Cash"]);header(ws,2,6)
for m in range(1,13):
    r=m+2
    ws.append([f"=DATE(Settings!$B$3,{m},1)","=Settings!$B$6" if m==1 else f"=F{r-1}",f"='Profit & Loss'!B{r}",f'=SUMIFS(Transactions!$E$3:$E$1004,Transactions!$B$3:$B$1004,"Expense",Transactions!$A$3:$A$1004,">="&A{r},Transactions!$A$3:$A$1004,"<"&EDATE(A{r},1))+SUMIFS(Payroll!$H$3:$H$204,Payroll!$A$3:$A$204,">="&A{r},Payroll!$A$3:$A$204,"<"&EDATE(A{r},1))',f"=C{r}-D{r}",f"=B{r}+E{r}"])
    ws.cell(r,1).number_format="mmm yyyy"
    for c in range(2,7):ws.cell(r,c).number_format=CUR_FMT
table(ws,"CashFlowTable","A2:F14")
# Give the six-column report enough width to keep headings readable and use the landscape page.
widths(ws,{"A":18,"B":22,"C":18,"D":18,"E":22,"F":22})
ws.row_dimensions[2].height = 32

# RECONCILIATION: operational registers remain manual, but key balances are compared
# with the manually maintained double-entry Journal.
ws=sheets["Reconciliation"]
title(ws,"A1:F1","REGISTER & JOURNAL RECONCILIATION")
ws["A2"]="These checks compare the management registers and cash report with manual Journal postings. They never create or change Journal entries."
ws.merge_cells("A2:F2")
for j,value in enumerate(["Control","Register / Report Total","Journal / Ledger Total","Difference","Status","Review Guidance"],1):
    ws.cell(4,j,value)
header(ws,4,6)
controls=[
("Journal debit / credit totals","=Journal!E505","=Journal!F505","Total debits must equal total credits."),
("Cash / Bank closing balance","='Cash Flow'!F14",'=SUMIF(Journal!$D$5:$D$504,"Bank",Journal!$E$5:$E$504)-SUMIF(Journal!$D$5:$D$504,"Bank",Journal!$F$5:$F$504)+SUMIF(Journal!$D$5:$D$504,"Cash",Journal!$E$5:$E$504)-SUMIF(Journal!$D$5:$D$504,"Cash",Journal!$F$5:$F$504)',"Compare year-end Cash Flow closing cash with the combined Journal Cash and Bank balances."),
("Income","=SUMIFS(Transactions!$E$3:$E$1004,Transactions!$B$3:$B$1004,\"Income\")",'=SUMIF(Journal!$D$5:$D$504,"Sales Revenue",Journal!$F$5:$F$504)+SUMIF(Journal!$D$5:$D$504,"Service Revenue",Journal!$F$5:$F$504)',"Sample mapping covers Sales Revenue and Service Revenue; extend it if new revenue accounts are added."),
("Receivables","=SUM(Receivables!$H$3:$H$204)",'=SUMIF(Journal!$D$5:$D$504,"Accounts Receivable",Journal!$E$5:$E$504)-SUMIF(Journal!$D$5:$D$504,"Accounts Receivable",Journal!$F$5:$F$504)',"Outstanding invoice register should agree with the Journal receivable balance."),
("Payables","=SUM(Payables!$H$3:$H$204)",'=SUMIF(Journal!$D$5:$D$504,"Accounts Payable",Journal!$F$5:$F$504)-SUMIF(Journal!$D$5:$D$504,"Accounts Payable",Journal!$E$5:$E$504)',"Outstanding bill register should agree with the Journal payable balance."),
("Payroll employer cost","=SUM(Payroll!$I$3:$I$204)",'=SUMIF(Journal!$D$5:$D$504,"Payroll Expense",Journal!$E$5:$E$504)-SUMIF(Journal!$D$5:$D$504,"Payroll Expense",Journal!$F$5:$F$504)',"Post gross employer cost to Payroll Expense in the Journal."),
("Inventory value",'=SUMPRODUCT((Inventory!$D$5:$D$207="Purchase")*Inventory!$L$5:$L$207)-SUM(Inventory!$H$5:$H$207)','=SUMIF(Journal!$D$5:$D$504,"Inventory",Journal!$E$5:$E$504)-SUMIF(Journal!$D$5:$D$504,"Inventory",Journal!$F$5:$F$504)',"Post inventory purchases and cost of goods sold to the Journal."),
("Inventory COGS","=SUM(Inventory!$H$5:$H$207)",'=SUMIF(Journal!$D$5:$D$504,"Cost of Goods Sold",Journal!$E$5:$E$504)-SUMIF(Journal!$D$5:$D$504,"Cost of Goods Sold",Journal!$F$5:$F$504)',"Post the inventory COGS total to Cost of Goods Sold in the Journal."),
("Operating expenses","=SUMIFS(Transactions!$E$3:$E$1004,Transactions!$B$3:$B$1004,\"Expense\",Transactions!$C$3:$C$1004,\"<>\"&Settings!$H$3)+SUM(Payroll!$I$3:$I$204)",'=SUMIF(Journal!$D$5:$D$504,"Rent Expense",Journal!$E$5:$E$504)-SUMIF(Journal!$D$5:$D$504,"Rent Expense",Journal!$F$5:$F$504)+SUMIF(Journal!$D$5:$D$504,"Payroll Expense",Journal!$E$5:$E$504)-SUMIF(Journal!$D$5:$D$504,"Payroll Expense",Journal!$F$5:$F$504)',"Sample check covers Rent and Payroll Expense accounts; extend the mapping when new expense accounts are added."),
("Payroll withholding","=SUM(Payroll!$G$3:$G$204)",'=SUMIF(Journal!$D$5:$D$504,"Tax Payable",Journal!$F$5:$F$504)-SUMIF(Journal!$D$5:$D$504,"Tax Payable",Journal!$E$5:$E$504)',"Tax Payable represents payroll withholding in this sample; use separate liability accounts for other tax types.")
]
for row_number,(label,register_formula,journal_formula,guidance) in enumerate(controls,5):
    ws.cell(row_number,1,label)
    ws.cell(row_number,2,register_formula)
    ws.cell(row_number,3,journal_formula)
    ws.cell(row_number,4,f'=IF(ABS(B{row_number}-C{row_number})<0.01,0,ROUND(B{row_number}-C{row_number},2))')
    ws.cell(row_number,5,f'=IF(ABS(D{row_number})<0.01,"OK","CHECK")')
    ws.cell(row_number,6,guidance)
    for col in (2,3,4):
        ws.cell(row_number,col).number_format=CUR_FMT
    ws.cell(row_number,6).alignment=Alignment(wrap_text=True,vertical="top")
    ws.row_dimensions[row_number].height=34
# Inventory value is not reliable while any movement validation warning exists.
ws["E11"]='=IF(OR(SUMPRODUCT((Inventory!$K$5:$K$207<>"")*(Inventory!$K$5:$K$207<>"OK"))>0,ABS(D11)>=0.01),"CHECK","OK")'
ws["A16"]="Failed Checks"
ws["B16"]='=COUNTIF(E5:E14,"CHECK")'
ws["C16"]="checks"
ws["D16"]='=IF(B16=0,"ALL CHECKS PASS","REVIEW DIFFERENCES")'
ws.merge_cells("D16:F16")
for cell in ws[16]:
    cell.fill=PatternFill("solid",fgColor=NAVY)
    cell.font=Font(bold=True,color=WHITE)
    cell.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
ws.row_dimensions[16].height=28
widths(ws,{"A":25,"B":23,"C":24,"D":18,"E":16,"F":68})

# DASHBOARD filters and KPIs
ws=dash
title(ws,"A1:L1","BUSINESS FINANCE MANAGER | V2")
ws["A1"] = '=Settings!$B$7&" | BUSINESS FINANCE MANAGER | V2"'
ws["A2"]="Interactive management overview | Change filters and Settings to customize the reporting period."
ws.merge_cells("A2:L2")
for cell,val in [("A4","Start Date"),("B4",date(YEAR,1,1)),("C4","End Date"),("D4",date(YEAR,12,31)),("E4","Category"),("F4","All")]:
    ws[cell]=val
for c in ("A4","C4","E4"):
    ws[c].font=Font(bold=True,color=WHITE,size=9)
    ws[c].fill=PatternFill("solid",fgColor=TEAL)
    ws[c].alignment=Alignment(horizontal="center",vertical="center",wrap_text=True,indent=1)
for c in ("B4","D4","F4"):
    ws[c].fill=PatternFill("solid",fgColor=LIGHT)
    ws[c].number_format=DATE_FMT if c in ("B4","D4") else "General"
    ws[c].alignment=Alignment(horizontal="center",vertical="center",indent=1)
    ws[c].font=Font(bold=True,size=9)
ws.row_dimensions[4].height=32
dv=DataValidation(type="list",formula1="=FinanceDashboardCategories",allow_blank=False);ws.add_data_validation(dv);dv.add("F4")
# Dates use Settings year bounds rather than hardcoded year.
ws["B4"]=date(YEAR,1,1);ws["D4"]=date(YEAR,12,31)
cards=[("A6","TOTAL INCOME",'=SUMIFS(Transactions!$E$3:$E$1004,Transactions!$B$3:$B$1004,"Income",Transactions!$C$3:$C$1004,IF($F$4="All","*",$F$4),Transactions!$A$3:$A$1004,">="&$B$4,Transactions!$A$3:$A$1004,"<"&($D$4+1))'),("D6","OPERATING EXPENSES",'=SUMIFS(Transactions!$E$3:$E$1004,Transactions!$B$3:$B$1004,"Expense",Transactions!$C$3:$C$1004,IF($F$4="All","*",$F$4),Transactions!$C$3:$C$1004,"<>"&Settings!$H$3,Transactions!$A$3:$A$1004,">="&$B$4,Transactions!$A$3:$A$1004,"<"&($D$4+1))+IF(OR($F$4="All",$F$4="Salaries"),SUMIFS(Payroll!$I$3:$I$204,Payroll!$A$3:$A$204,">="&$B$4,Payroll!$A$3:$A$204,"<"&($D$4+1)),0)'),("G6","FILTERED NET RESULT",'=IF(SUMPRODUCT((Inventory!$K$5:$K$207<>"")*(Inventory!$K$5:$K$207<>"OK"))>0,"REVIEW INPUTS",A7-D7-A13)'),("J6","AR OUTSTANDING",'=SUM(Receivables!$H$3:$H$204)'),("A9","AP OUTSTANDING",'=SUM(Payables!$H$3:$H$204)'),("D9","PAYROLL NET",'=SUMIFS(Payroll!$H$3:$H$204,Payroll!$A$3:$A$204,">="&$B$4,Payroll!$A$3:$A$204,"<"&($D$4+1))'),("G9","EST. TAX BALANCE",'=SUMIFS(Tax!$H$5:$H$16,Tax!$A$5:$A$16,">="&$B$4,Tax!$A$5:$A$16,"<"&($D$4+1))'),("J9","INVENTORY VALUE",'=SUMPRODUCT((Inventory!$D$5:$D$207="Purchase")*Inventory!$L$5:$L$207)-SUM(Inventory!$H$5:$H$207)'),("A12","INVENTORY COGS",'=IF(OR($F$4="All",$F$4=Settings!$G$3),SUMIFS(Inventory!$H$5:$H$207,Inventory!$A$5:$A$207,">="&$B$4,Inventory!$A$5:$A$207,"<"&($D$4+1)),0)')]
for labelcell,label,formula in cards:
    r=ws[labelcell].row;c=ws[labelcell].column
    end_col = 12 if labelcell == "A12" else c + 1
    ws.merge_cells(start_row=r,start_column=c,end_row=r,end_column=end_col)
    label_cell = ws.cell(r,c,label)
    label_cell.font=Font(bold=True,color=WHITE)
    label_cell.fill=PatternFill("solid",fgColor=NAVY)
    ws.merge_cells(start_row=r+1,start_column=c,end_row=r+1,end_column=end_col)
    value_cell = ws.cell(r+1,c,formula)
    value_cell.font=Font(size=15,bold=True,color=NAVY)
    value_cell.fill=PatternFill("solid",fgColor=PALE)
    value_cell.number_format=CUR_FMT
    if labelcell == "A12":
        label_cell.alignment = Alignment(horizontal="center", vertical="center")
        value_cell.alignment = Alignment(horizontal="center", vertical="center")
# Keep chart source data visible: Excel and WPS may omit hidden source columns from charts.
ws["A35"]="Month";ws["B35"]="Income";ws["C35"]="Operating Expenses";ws["D35"]="Inventory COGS"
for c in range(1,5):
    ws.cell(35,c).font=Font(bold=True,color=WHITE)
    ws.cell(35,c).fill=PatternFill("solid",fgColor=BLUE)
    ws.cell(35,c).alignment=Alignment(horizontal="center")
for m in range(1,13):
    r=m+35
    ws.cell(r,1,f"=DATE(YEAR($B$4),{m},1)")
    ws.cell(r,2,f'=SUMIFS(Transactions!$E$3:$E$1004,Transactions!$B$3:$B$1004,"Income",Transactions!$C$3:$C$1004,IF($F$4="All","*",$F$4),Transactions!$A$3:$A$1004,">="&MAX($B$4,A{r}),Transactions!$A$3:$A$1004,"<"&MIN($D$4+1,EOMONTH(A{r},0)+1))')
    ws.cell(r,3,f'=SUMIFS(Transactions!$E$3:$E$1004,Transactions!$B$3:$B$1004,"Expense",Transactions!$C$3:$C$1004,IF($F$4="All","*",$F$4),Transactions!$C$3:$C$1004,"<>"&Settings!$H$3,Transactions!$A$3:$A$1004,">="&MAX($B$4,A{r}),Transactions!$A$3:$A$1004,"<"&MIN($D$4+1,EOMONTH(A{r},0)+1))+IF(OR($F$4="All",$F$4="Salaries"),SUMIFS(Payroll!$I$3:$I$204,Payroll!$A$3:$A$204,">="&MAX($B$4,A{r}),Payroll!$A$3:$A$204,"<"&MIN($D$4+1,EOMONTH(A{r},0)+1)),0)')
    ws.cell(r,4,f'=IF(OR($F$4="All",$F$4=Settings!$G$3),SUMIFS(Inventory!$H$5:$H$207,Inventory!$A$5:$A$207,">="&MAX($B$4,A{r}),Inventory!$A$5:$A$207,"<"&MIN($D$4+1,EOMONTH(A{r},0)+1)),0)')
    ws.cell(r,1).number_format="mmm"
    for col in (2,3,4): ws.cell(r,col).number_format=CUR_FMT
for col,width in (("A",18),("B",18),("C",18)):
    ws.column_dimensions[col].width=width
ws["A34"]="MONTHLY CHART DATA | Auto-calculated from dashboard filters"
ws["A34"].font=Font(bold=True,color=TEAL,size=11)
chart=BarChart();chart.title="Filtered Monthly Income vs Expenses";chart.y_axis.title="Amount";chart.x_axis.title="Month"
chart.title="Filtered Income, Operating Expenses & Inventory COGS"
chart.add_data(Reference(ws,min_col=2,max_col=4,min_row=35,max_row=47),titles_from_data=True)
chart.set_categories(Reference(ws,min_col=1,min_row=36,max_row=47))
style_chart(chart, title="Filtered Income, Operating Expenses & Inventory COGS", width=40, height=7.5, legend_position="b")
ws.add_chart(chart,"A15")
ws["A31"]="Date filters apply to income, operating expenses, payroll net pay, estimated tax balance and inventory COGS. AR/AP outstanding and inventory value show current balances. COGS is included for All or the explicitly selected COGS Sales Category in Settings; category-specific results for other categories are shown before COGS. Inventory purchase transactions matching the Inventory Purchase Category in Settings are excluded from operating expenses to avoid double-counting; their cost is recognized when sold. Native Excel slicers are not included."
ws.merge_cells("A31:L32");ws["A31"].alignment=Alignment(wrap_text=True,vertical="top");ws["A31"].font=Font(italic=True,color=GREY)
widths(ws,{"A":18,"B":16,"C":18,"D":16,"E":18,"F":16,"G":18,"H":16,"I":18,"J":16,"K":18,"L":16})

# INSTRUCTIONS
ws=sheets["Instructions"]
title(ws,"A1:F1","USER GUIDE, DEFINITIONS & CONTROL NOTES")
guide=[
("Getting started","Enter the client business name, reporting year, currency code, default tax rate and opening cash on Settings. Replace the sample records with the client's own data before operational use."),
("Client setup and data replacement","Use the editable transaction-category list on Settings to configure the client's categories. Paste/import data into the existing input tables, preserve column headings and dates, and stay within the documented row capacities. Save a clean copy for each client."),
("Accounting ledger","Journal is the manually maintained double-entry ledger. Enter both sides of each event here; other registers never auto-post into the Journal. Each reference must balance. Sample AR, AP, inventory-payment and payroll events have corresponding balanced Journal entries. Use the reconciliation checks and do not post the same event twice."),
("Receivables / payables","Enter invoices or bills, original amounts, payments and due dates. Balance and status calculate automatically. The sample customer invoice and receipt reconcile to Journal references J003/J004; the sample supplier invoice and payment reconcile to J007/J008. For new records, post the matching debit/credit entries manually in Journal and compare balances regularly."),
("Bank reconciliation","Enter bank statement lines and add the matching Journal Ref. Matched/unmatched status is a manual reference-based matching aid, not an automatic bank-feed integration."),
("Payroll","Enter employee pay periods, gross pay and the applicable deduction rate. Deductions and net pay calculate automatically. Employer Cost feeds monthly Profit & Loss, Dashboard operating expenses and the Salaries budget actual. Net Pay feeds Cash Flow as cash paid. The sample payroll is also manually posted in Journal as Payroll Expense, Bank and Tax Payable; do not enter the same payroll payment again in Transactions. Employer Cost is a simple estimate, not a statutory payroll engine."),
("Tax","Taxable Sales/Income defaults to monthly income from Transactions. Review and adjust the base for exemptions, non-taxable income and local tax rules; eligible input tax and payments remain manual inputs. Default rate is linked to Settings. This is a configurable estimate only, not a tax filing calculation."),
("Inventory","Enter purchases and sales chronologically. Weighted-average unit cost and cost of goods sold are calculated by row and independently per SKU. Sale COGS flows into monthly Profit & Loss and Dashboard. Record the actual inventory cash payment in Transactions using the Inventory Purchase Category; it is excluded from operating expenses and included in Cash Flow. Manually post inventory purchases and period COGS to the Journal; the sample supplier bill/payment and COGS have entries J007/J008/J011. Avoid negative stock; returns and write-offs need additional controls."),
("Dashboard and reports","Dashboard includes editable date filters, a category dropdown linked to Settings, and summary KPIs. Date filters apply to income, operating expenses, payroll net pay, estimated tax balance and inventory COGS; AR/AP outstanding and inventory value show current balances. The P&L is a management summary calculated from Transactions, Payroll and Inventory; it is not generated automatically from Journal. Keep the manually maintained Journal updated and reconcile it to the registers. Payroll employer cost is included in operating expenses for All and Salaries views; payroll net pay is included in Cash Flow. Inventory purchase cash payments are excluded from operating expenses and inventory COGS is recognized when stock is sold. Taxable base defaults to transaction income but must be reviewed for local tax treatment. Run export_report.py after editing the workbook to rebuild the PDF from current input rows."),
("Important","This is a management template, not certified accounting, tax, payroll, audit or banking software. Verify accounting treatment, tax rules, payroll law, inventory assumptions and formulas with qualified professionals before business use. Review the Reconciliation sheet after changing records; it compares key registers and reports with the manual Journal and flags differences without posting entries. Extend its sample expense/revenue account mappings when you add accounts. Bank Statement matching remains a separate manual reference check."),
]
r=3
for h,b in guide:
    ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=6);ws.cell(r,1,h).font=Font(bold=True,color=WHITE);ws.cell(r,1).fill=PatternFill("solid",fgColor=TEAL);r+=1
    ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=6)
    ws.cell(r,1,b).alignment=Alignment(wrap_text=True,vertical="top")
    # Estimate wrapped lines from the merged print width so long guidance is not clipped.
    estimated_lines = max(1, (len(b) + 94) // 95)
    ws.row_dimensions[r].height = max(42, estimated_lines * 14 + 10)
    r+=2
widths(ws,{"A":24,"B":16,"C":16,"D":16,"E":16,"F":16})

# Consistent styles, number formats and workbook calculation
for sh in wb.worksheets:
    for row in sh.iter_rows():
        for c in row:
            if c.value is not None and c.alignment == Alignment():
                c.alignment=Alignment(vertical="center")
    sh.sheet_view.zoomScale=85
# Apply the shared portfolio visual foundation without changing workbook logic.
# Sheet-specific freeze panes and print settings replace the old one-size-fits-all setup.
def last_input_row(sheet_name, first_row, key_columns, default_last_row, scan_to=None):
    """Find the last populated input row without counting prefilled formula cells."""
    sh = wb[sheet_name]
    last = first_row - 1
    for row_number in range(first_row, min(sh.max_row, scan_to or sh.max_row) + 1):
        if any(
            sh.cell(row_number, column).value not in (None, "")
            and not (
                isinstance(sh.cell(row_number, column).value, str)
                and sh.cell(row_number, column).value.startswith("=")
            )
            for column in key_columns
        ):
            last = row_number
    return max(last, default_last_row)


# Keep print previews focused on entered records while retaining the full
# editable input capacity in the workbook. The Journal totals remain available
# in the workbook; the second print area prints the totals row separately.
journal_last = last_input_row("Journal", 5, range(1, 7), 16, scan_to=504)
receivables_last = last_input_row("Receivables", 3, range(1, 8), 4)
payables_last = last_input_row("Payables", 3, range(1, 8), 4)
bank_last = last_input_row("Bank Statement", 3, range(1, 7), 2)
payroll_last = last_input_row("Payroll", 3, range(1, 7), 4, scan_to=204)
inventory_last = last_input_row("Inventory", 5, range(1, 7), 9)
transactions_last = last_input_row("Transactions", 3, range(1, 8), 5)

print_settings = {
    "Dashboard": {"orientation": "landscape", "repeat_rows": "1:4", "print_area": "A1:L32", "fit_to_height": 1},
    "Settings": {"orientation": "landscape", "repeat_rows": "2:2", "print_area": "A1:H12"},
    "Reconciliation": {"orientation": "landscape", "repeat_rows": "4:4", "print_area": "A1:F16", "fit_to_height": 1},
    "Chart of Accounts": {"orientation": "portrait", "repeat_rows": "2:2", "print_area": "A1:D14"},
    "Journal": {"orientation": "landscape", "repeat_rows": "4:4", "print_area": f"A1:H{journal_last}"},
    "Receivables": {"orientation": "landscape", "repeat_rows": "2:2", "print_area": f"A1:J{receivables_last}"},
    "Payables": {"orientation": "landscape", "repeat_rows": "2:2", "print_area": f"A1:J{payables_last}"},
    "Bank Statement": {"orientation": "landscape", "repeat_rows": "2:2", "print_area": f"A1:G{bank_last}"},
    "Payroll": {"orientation": "landscape", "repeat_rows": "2:2", "print_area": [f"A1:J{payroll_last}", "A205:J214"]},
    "Tax": {"orientation": "landscape", "repeat_rows": "4:4", "print_area": "A1:H16"},
    "Inventory": {"orientation": "landscape", "repeat_rows": "4:4", "print_area": f"A1:M{inventory_last}"},
    "Transactions": {"orientation": "landscape", "repeat_rows": "2:2", "print_area": f"A1:G{transactions_last}"},
    "Monthly Budget": {"orientation": "landscape", "repeat_rows": "2:2", "print_area": "A1:G86", "fit_to_height": 2},
    "Profit & Loss": {"orientation": "landscape", "repeat_rows": "2:2", "print_area": "A1:G16"},
    "Cash Flow": {"orientation": "landscape", "repeat_rows": "2:2", "print_area": "A1:F14"},
    "Instructions": {"orientation": "portrait", "repeat_rows": "1:1", "print_area": "A1:F31", "fit_to_height": 1},
}
apply_workbook_theme(
    wb,
    dashboard_sheets=("Dashboard",),
    data_sheets=("Settings", "Chart of Accounts", "Journal", "Receivables",
                 "Payables", "Bank Statement", "Payroll", "Tax", "Inventory",
                 "Transactions", "Monthly Budget"),
    report_sheets=("Profit & Loss", "Cash Flow", "Reconciliation"),
    guide_sheets=("Instructions",),
    print_settings=print_settings,
)

# Preserve existing display fonts and formatting while standardizing default text to Aptos.
for sh in wb.worksheets:
    for row in sh.iter_rows():
        for cell in row:
            if cell.value is not None and cell.font.name is None:
                font = copy(cell.font)
                font.name = FONT_NAME
                cell.font = font

# Use freeze positions appropriate to each sheet's actual heading rows.
freeze_positions = {
    "Dashboard": "A5", "Settings": "A3", "Chart of Accounts": "A3",
    "Journal": "A5", "Receivables": "A3", "Payables": "A3",
    "Bank Statement": "A3", "Payroll": "A3", "Tax": "A5",
    "Inventory": "A5", "Transactions": "A3", "Monthly Budget": "A3",
    "Profit & Loss": "A3", "Cash Flow": "A3", "Instructions": "A3", "Reconciliation": "A5",
}
for sheet_name, freeze_cell in freeze_positions.items():
    wb[sheet_name].freeze_panes = freeze_cell

# Standardize table header typography and fill using the shared design tokens.
header_rows = {
    "Settings": (2,), "Chart of Accounts": (2,), "Journal": (4,),
    "Receivables": (2,), "Payables": (2,), "Bank Statement": (2,),
    "Payroll": (2,), "Tax": (4,), "Inventory": (4,),
    "Transactions": (2,), "Monthly Budget": (2,),
    "Profit & Loss": (2,), "Cash Flow": (2,), "Dashboard": (35,), "Reconciliation": (4,),
}
for sheet_name, rows in header_rows.items():
    sh = wb[sheet_name]
    for row_number in rows:
        for cell in sh[row_number]:
            if cell.value is not None:
                style_header(cell)

# Consistent print footer; no new business data is introduced.
for sh in wb.worksheets:
    sh.oddFooter.center.text = "Page &[Page] of &[Pages]"
    sh.oddFooter.center.size = 8
    sh.oddFooter.center.font = "Aptos,Regular"
    sh.oddFooter.right.text = "Business Finance Manager"
    sh.oddFooter.right.size = 8

# Apply Group 3 spacing only after all input records and formulas have been populated.
# Setting alignment on untouched cells creates worksheet rows, so this must remain
# after the Inventory, Transactions and Monthly Budget sample data is written.
# Print-safe spacing for adjacent date/type, amount/method, and date/SKU values.
# Apply only alignment and padding; calculations, input ranges and column structure stay unchanged.
for sheet_name, row_start, row_end, pairs in (
    ("Inventory", 5, 207, {"A": "right", "B": "left"}),
    ("Transactions", 3, 1004, {"A": "right", "B": "left", "E": "right", "F": "left"}),
    ("Monthly Budget", 3, 86, {"A": "right", "B": "left", "E": "right", "F": "left"}),
):
    sh = wb[sheet_name]
    for row_number in range(row_start, row_end + 1):
        for column, horizontal in pairs.items():
            cell = sh[f"{column}{row_number}"]
            alignment = copy(cell.alignment)
            alignment.horizontal = horizontal
            alignment.indent = 1
            cell.alignment = alignment


# Add small print-safe indents where adjacent values were touching in PDF output.
# This changes presentation only; formulas, input ranges and sheet structure stay intact.
for sheet_name in ("Receivables", "Payables"):
    sh = wb[sheet_name]
    for row_number in range(3, 205):
        for column, horizontal in {
            "D": "right", "E": "left", "F": "right", "H": "right", "I": "left"
        }.items():
            cell = sh[f"{column}{row_number}"]
            alignment = copy(cell.alignment)
            alignment.horizontal = horizontal
            alignment.indent = 1
            cell.alignment = alignment

payroll = wb["Payroll"]
for row_number in range(3, 205):
    for column, horizontal in {
        "A": "right", "B": "left", "I": "right", "J": "left"
    }.items():
        cell = payroll[f"{column}{row_number}"]
        alignment = copy(cell.alignment)
        alignment.horizontal = horizontal
        alignment.indent = 1
        cell.alignment = alignment

wb.calculation=CalcProperties(calcMode="auto",fullCalcOnLoad=True,forceFullCalc=True)
wb.save(XLSX)

# Build initial PDF using actual input values in the workbook. Re-run export_report.py after edits.
def build_pdf(path):
    book=load_workbook(path,data_only=False)
    settings=book["Settings"]
    yr=int(settings["B3"].value)
    curr=str(settings["B4"].value)
    transactions=book["Transactions"]
    inc=exp=0.0
    bymonth=defaultdict(lambda:[0.0,0.0,0.0])
    for row in transactions.iter_rows(min_row=3,max_row=1004,values_only=True):
        dt,typ,cat,desc,amount,*rest=row
        if isinstance(dt,(date,datetime)) and isinstance(amount,(int,float)) and dt.year == yr:
            if typ=="Income":
                inc+=amount;bymonth[dt.month][0]+=amount
            elif typ=="Expense" and cat!=str(settings["H3"].value or "Inventory"):
                exp+=amount;bymonth[dt.month][1]+=amount
    payroll_net=0.0
    for payroll_row in book["Payroll"].iter_rows(min_row=3,max_row=204,values_only=True):
        pay_date, gross_pay, deduction_rate = payroll_row[0], payroll_row[4], payroll_row[5]
        if isinstance(pay_date, (date, datetime)) and pay_date.year == yr and isinstance(gross_pay, (int, float)):
            rate = float(deduction_rate) if isinstance(deduction_rate, (int, float)) else 0.0
            payroll_net += float(gross_pay) * (1 - rate)
            exp += float(gross_pay)
            bymonth[pay_date.month][1] += float(gross_pay)
    tax_estimate=inc*float(settings["B5"].value or 0)
    inventory_rows=[row[:6] for row in book["Inventory"].iter_rows(min_row=5,max_row=207,values_only=True)]
    cogs_total,cogs_monthly=summarize_inventory_cogs(inventory_rows,yr,sales_category=str(settings["G3"].value or "Sales"))
    for month,amount in cogs_monthly.items(): bymonth[month][2]=amount
    ar=sum(max(0,(r[5] or 0)-(r[6] or 0)) for r in book["Receivables"].iter_rows(min_row=3,max_row=204,values_only=True) if isinstance(r[5],(int,float)))
    ap=sum(max(0,(r[5] or 0)-(r[6] or 0)) for r in book["Payables"].iter_rows(min_row=3,max_row=204,values_only=True) if isinstance(r[5],(int,float)))
    money=lambda n:f"{curr} {n:,.2f}"
    styles=getSampleStyleSheet()
    styles.add(ParagraphStyle(name="T",parent=styles["Title"],textColor=colors.HexColor("#17365D"),fontSize=19,alignment=0))
    doc=SimpleDocTemplate(str(PDF),pagesize=landscape(A4),rightMargin=14*mm,leftMargin=14*mm,topMargin=14*mm,bottomMargin=14*mm)
    business_name = escape(str(settings["B7"].value or "Business"))
    story=[Paragraph(f"{business_name} | Finance Report",styles["T"]),Paragraph(f"Reporting year: {yr} | Currency: {curr} | Generated from workbook input rows",styles["Normal"]),Spacer(1,7*mm)]
    k=PDFTable([["Income","Operating Expenses","Inventory COGS","Net Profit","AR Outstanding","AP Outstanding","Payroll Net","Tax Estimate"],[money(inc),money(exp),money(cogs_total),money(inc-exp-cogs_total),money(ar),money(ap),money(payroll_net),money(tax_estimate)]],colWidths=[33*mm]*8)
    k.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#17365D")),("TEXTCOLOR",(0,0),(-1,0),colors.white),("BACKGROUND",(0,1),(-1,1),colors.HexColor("#EAF2F8")),("FONTNAME",(0,0),(-1,-1),"Helvetica-Bold"),("ALIGN",(0,0),(-1,-1),"CENTER"),("GRID",(0,0),(-1,-1),0.4,colors.grey),("PADDING",(0,0),(-1,-1),8)]))
    story += [k,Spacer(1,4*mm),Paragraph(f"Payroll employer cost is included in operating expenses; payroll net pay is shown separately. The tax estimate applies the configurable Settings rate to transaction income and must be reviewed for local rules. Inventory purchases categorized as {escape(str(settings['H3'].value or 'Inventory'))} are excluded from operating expenses; their cost is recognized as COGS when units are sold. Inventory movements must be entered in date order. The Journal is a separate manually maintained ledger.",styles["Normal"]),Spacer(1,5*mm),Paragraph("Monthly Income, Operating Expenses & COGS",styles["Heading2"])]
    rows=[["Month","Income","Operating Expenses","Inventory COGS","Net Profit"]]
    for m in range(1,13):
        a,b,cogs=bymonth[m];rows.append([date(yr,m,1).strftime("%b"),money(a),money(b),money(cogs),money(a-b-cogs)])
    t=PDFTable(rows,repeatRows=1,colWidths=[30*mm,45*mm,45*mm,45*mm,45*mm])
    t.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#4472C4")),("TEXTCOLOR",(0,0),(-1,0),colors.white),("GRID",(0,0),(-1,-1),0.4,colors.grey),("ALIGN",(1,1),(-1,-1),"RIGHT"),("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white,colors.HexColor("#F2F4F7")]),("PADDING",(0,0),(-1,-1),5)]))
    story += [t,Spacer(1,5*mm),Paragraph("This report is regenerated from the workbook's current input rows when export_report.py is run. Formula cells are not recalculated by Python; open and recalculate the workbook in Excel before exporting if you need formula-dependent outputs. This is a management report, not a statutory filing.",styles["Italic"])]
    doc.build(story)

build_pdf(XLSX)
print(f"Created: {XLSX}")
print(f"Created: {PDF}")

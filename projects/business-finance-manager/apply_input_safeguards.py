from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import TableColumn
from openpyxl.worksheet.filters import AutoFilter
from openpyxl.formatting.rule import FormulaRule, CellIsRule

BASE = Path(__file__).resolve().parent
BOOK = BASE / "output" / "business_finance_manager.xlsx"
if not BOOK.exists():
    raise FileNotFoundError("Run generate.py before applying workbook safeguards.")

wb = load_workbook(BOOK)
ws = wb["Inventory"]
ws["K4"] = "Validation Status"
ws["L4"] = "Value Added to Stock"
ws["M4"] = "Current Remaining Stock Value"

for r in range(5, 208):
    if r == 5:
        prior_qty = "0"
        prior_avg = "0"
        order_check = "FALSE"
    else:
        prior_qty = (
            '(SUMIFS($E$5:INDEX($E:$E,ROW()-1),$B$5:INDEX($B:$B,ROW()-1),B{r},'
            '$D$5:INDEX($D:$D,ROW()-1),"Purchase",$A$5:INDEX($A:$A,ROW()-1),">0",'
            '$E$5:INDEX($E:$E,ROW()-1),">0",$F$5:INDEX($F:$F,ROW()-1),"<>",'
            '$F$5:INDEX($F:$F,ROW()-1),">=0")-'
            'SUMIFS($E$5:INDEX($E:$E,ROW()-1),$B$5:INDEX($B:$B,ROW()-1),B{r},'
            '$D$5:INDEX($D:$D,ROW()-1),"Sale",$A$5:INDEX($A:$A,ROW()-1),">0",'
            '$E$5:INDEX($E:$E,ROW()-1),">0"))'
        ).format(r=r)
        prior_avg = (
            'IFERROR(LOOKUP(2,1/(($B$5:INDEX($B:$B,ROW()-1)=B{r})*'
            '($J$5:INDEX($J:$J,ROW()-1)<>"")),$J$5:INDEX($J:$J,ROW()-1)),0)'
        ).format(r=r)
        order_check = (
            'COUNTIFS($B$5:B{prev},B{r},$A$5:A{prev},">"&A{r})>0'
        ).format(r=r, prev=r-1)

    valid_move = (
        'AND(ISNUMBER(A{r}),ISNUMBER(E{r}),E{r}>0,'
        'OR(D{r}="Sale",AND(D{r}="Purchase",ISNUMBER(F{r}),F{r}>=0)))'
    ).format(r=r)

    status_formula = (
        '=IF(COUNTA(A{r}:F{r})=0,"",'
        'IF(TRIM(B{r})="","MISSING SKU",'
        'IF(NOT(ISNUMBER(A{r})),"INVALID DATE",'
        'IF(NOT(OR(D{r}="Purchase",D{r}="Sale")),"INVALID MOVEMENT",'
        'IF(OR(NOT(ISNUMBER(E{r})),E{r}<=0),"INVALID QTY",'
        'IF(AND(D{r}="Purchase",OR(NOT(ISNUMBER(F{r})),F{r}<0)),"INVALID COST",'
        'IF({order_check},"OUT OF ORDER",'
        'IF(AND(D{r}="Sale",E{r}>MAX(0,{prior_qty})),"OVERSOLD","OK"))))))))'
    ).format(r=r, order_check=order_check, prior_qty=prior_qty)

    purchase_value = (
        '=IF(AND(TRIM(B{r})<>"",ISNUMBER(A{r}),ISNUMBER(E{r}),E{r}>0,'
        'D{r}="Purchase",ISNUMBER(F{r}),F{r}>=0),E{r}*F{r},0)'
    ).format(r=r)
    sale_cogs = (
        '=IF(AND(TRIM(B{r})<>"",ISNUMBER(A{r}),ISNUMBER(E{r}),E{r}>0,'
        'D{r}="Sale"),MIN(E{r},MAX(0,{prior_qty}))*{prior_avg},0)'
    ).format(r=r, prior_qty=prior_qty, prior_avg=prior_avg)
    running_qty = (
        '=IF(COUNTA(A{r}:F{r})=0,"",IF(TRIM(B{r})="","",'
        'IF({valid_move},{prior_qty}+IF(D{r}="Purchase",E{r},-E{r}),"")))'
    ).format(r=r, valid_move=valid_move, prior_qty=prior_qty)
    average_cost = (
        '=IF(COUNTA(A{r}:F{r})=0,"",IF(TRIM(B{r})="","",'
        'IF({valid_move},IF(I{r}<=0,0,IF(D{r}="Purchase",'
        'IF({prior_qty}<0,F{r},({prior_qty}*{prior_avg}+G{r})/I{r}),'
        '{prior_avg})),"")))'
    ).format(r=r, valid_move=valid_move, prior_qty=prior_qty, prior_avg=prior_avg)

    ws.cell(r, 7, purchase_value)
    ws.cell(r, 8, sale_cogs)
    ws.cell(r, 9, running_qty)
    ws.cell(r, 10, average_cost)
    ws.cell(r, 11, status_formula)
    stock_value_added = (
        '=IF(AND(TRIM(B{r})<>"",ISNUMBER(A{r}),ISNUMBER(E{r}),E{r}>0,'
        'D{r}="Purchase",ISNUMBER(F{r}),F{r}>=0),'
        'MAX(0,E{r}+MIN(0,{prior_qty}))*F{r},0)'
    ).format(r=r, prior_qty=prior_qty)
    ws.cell(r, 12, stock_value_added)
    ws.cell(r, 12).number_format = ws.cell(r, 7).number_format
    remaining_value = (
        '=IF(OR(TRIM(B{r})="",K{r}<>"OK",NOT(ISNUMBER(I{r})),NOT(ISNUMBER(J{r}))),"",'
        'IF(COUNTIF(B{next}:$B$207,B{r})=0,MAX(0,I{r}*J{r}),""))'
    ).format(r=r, next=r+1) if r < 207 else (
        '=IF(OR(TRIM(B207)="",K207<>"OK",NOT(ISNUMBER(I207)),NOT(ISNUMBER(J207))),"",MAX(0,I207*J207))'
    )
    ws.cell(r, 13, remaining_value)
    ws.cell(r, 13).number_format = ws.cell(r, 7).number_format
    ws.cell(r, 11).alignment = Alignment(horizontal="center")

ws["K4"].font = Font(bold=True, color="FFFFFF")
ws["K4"].fill = PatternFill("solid", fgColor="4472C4")
ws["L4"].font = Font(bold=True, color="FFFFFF")
ws["L4"].fill = PatternFill("solid", fgColor="4472C4")
ws["L4"].alignment = Alignment(horizontal="center", wrap_text=True)
ws["M4"].font = Font(bold=True, color="FFFFFF")
ws["M4"].fill = PatternFill("solid", fgColor="4472C4")
ws["M4"].alignment = Alignment(horizontal="center", wrap_text=True)
ws.column_dimensions["K"].width = 22
ws.column_dimensions["L"].width = 22
ws.column_dimensions["M"].width = 25

# Compact live totals strip above the inventory table.
for summary_range in ("A3:C3", "D3:F3", "G3:I3", "J3:M3"):
    if summary_range not in {str(item) for item in ws.merged_cells.ranges}:
        ws.merge_cells(summary_range)
issue_count = 'SUMPRODUCT(($K$5:$K$207<>"")*($K$5:$K$207<>"OK"))'
ws["A3"] = f'=IF({issue_count}>0,"TOTAL REMAINING QTY: REVIEW INPUTS","TOTAL REMAINING QTY: "&TEXT(SUMIFS($E$5:$E$207,$D$5:$D$207,"Purchase")-SUMIFS($E$5:$E$207,$D$5:$D$207,"Sale"),"#,##0.##")&" units")'
ws["D3"] = f'=IF({issue_count}>0,"TOTAL STOCK VALUE: REVIEW INPUTS","TOTAL STOCK VALUE: "&Settings!$B$4&" "&TEXT(SUM($M$5:$M$207),"#,##0.00"))'
ws["G3"] = f'=IF({issue_count}>0,"TOTAL COGS: REVIEW INPUTS","TOTAL COGS: "&Settings!$B$4&" "&TEXT(SUM($H$5:$H$207),"#,##0.00"))'
ws["J3"] = f'=IF({issue_count}>0,"VALIDATION: REVIEW INPUTS","VALIDATION: ALL CLEAR")'
for cell in ("A3", "D3", "G3", "J3"):
    ws[cell].font = Font(bold=True, color="FFFFFF", size=10)
    ws[cell].fill = PatternFill("solid", fgColor="17365D")
    ws[cell].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ws.row_dimensions[3].height = 30
ws.conditional_formatting.add(
    "K5:K207",
    FormulaRule(
        formula=['AND($K5<>"",$K5<>"OK")'],
        fill=PatternFill("solid", fgColor="FCE4D6"),
    ),
)
ws.conditional_formatting.add(
    "I5:I207",
    CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", fgColor="F4CCCC")),
)
inventory_table = ws.tables["InventoryTable"]
inventory_table.ref = "A4:M207"
inventory_table.tableColumns = [
    TableColumn(id=column, name=str(ws.cell(4, column).value))
    for column in range(1, 14)
]
if inventory_table.autoFilter is None:
    inventory_table.autoFilter = AutoFilter(ref=inventory_table.ref)
else:
    inventory_table.autoFilter.ref = inventory_table.ref

inventory_date = DataValidation(
    type="date", operator="between", formula1="DATE(2000,1,1)",
    formula2="DATE(2100,12,31)", allow_blank=True,
)
inventory_date.showErrorMessage = True
inventory_date.errorTitle = "Invalid movement date"
inventory_date.error = "Enter a valid date between 1-Jan-2000 and 31-Dec-2100."
ws.add_data_validation(inventory_date)
inventory_date.add("A5:A207")

for name in ("Receivables", "Payables"):
    sh = wb[name]
    original = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=True)
    original.showErrorMessage = True
    original.errorTitle = "Invalid original amount"
    original.error = "Enter an amount greater than zero."
    sh.add_data_validation(original)
    original.add("F3:F204")

    paid = DataValidation(
        type="custom",
        formula1='=OR(G3="",AND(ISNUMBER(G3),G3>=0,G3<=F3))',
        allow_blank=True,
    )
    paid.showErrorMessage = True
    paid.errorTitle = "Invalid payment amount"
    paid.error = "Amount paid must be zero or greater and cannot exceed the original amount."
    sh.add_data_validation(paid)
    paid.add("G3:G204")

    issue_date = DataValidation(
        type="date", operator="between", formula1="DATE(2000,1,1)",
        formula2="DATE(2100,12,31)", allow_blank=True,
    )
    issue_date.showErrorMessage = True
    issue_date.errorTitle = "Invalid issue date"
    issue_date.error = "Enter a valid issue date between 1-Jan-2000 and 31-Dec-2100."
    sh.add_data_validation(issue_date)
    issue_date.add("C3:C204")

    due_date = DataValidation(
        type="custom",
        formula1='=OR(D3="",AND(ISNUMBER(D3),D3>=DATE(2000,1,1),D3<=DATE(2100,12,31),OR(C3="",AND(ISNUMBER(C3),D3>=C3))))',
        allow_blank=True,
    )
    due_date.showErrorMessage = True
    due_date.errorTitle = "Invalid due date"
    due_date.error = "Enter a valid due date on or after the issue date."
    sh.add_data_validation(due_date)
    due_date.add("D3:D204")

    last_payment_date = DataValidation(
        type="custom",
        formula1='=OR(AND(OR(G3="",G3=0),J3=""),AND(ISNUMBER(G3),G3>0,ISNUMBER(J3),J3>=DATE(2000,1,1),J3<=DATE(2100,12,31),OR(C3="",AND(ISNUMBER(C3),J3>=C3))))',
        allow_blank=True,
    )
    last_payment_date.showErrorMessage = True
    last_payment_date.errorTitle = "Invalid last payment date"
    last_payment_date.error = "A payment date is required when an amount is paid and must not precede the issue date."
    sh.add_data_validation(last_payment_date)
    last_payment_date.add("J3:J204")

    sh.conditional_formatting.add(
        "G3:G204",
        FormulaRule(
            formula=['AND($A3<>"",$G3>$F3)'],
            fill=PatternFill("solid", fgColor="FCE4D6"),
        ),
    )

journal = wb["Journal"]
for column, other_column in (("E", "F"), ("F", "E")):
    rule = DataValidation(
        type="custom",
        formula1=f'=OR({column}5="",AND(ISNUMBER({column}5),{column}5>=0,NOT(AND({column}5>0,{other_column}5>0))))',
        allow_blank=True,
    )
    rule.showErrorMessage = True
    rule.errorTitle = "Invalid journal amount"
    rule.error = "Enter a zero-or-greater amount in either Debit or Credit, not both."
    journal.add_data_validation(rule)
    rule.add(f"{column}5:{column}504")

bank = wb["Bank Statement"]
for column, other_column in (("D", "E"), ("E", "D")):
    rule = DataValidation(
        type="custom",
        formula1=f'=OR({column}3="",AND(ISNUMBER({column}3),{column}3>=0,NOT(AND({column}3>0,{other_column}3>0))))',
        allow_blank=True,
    )
    rule.showErrorMessage = True
    rule.errorTitle = "Invalid bank statement amount"
    rule.error = "Enter a zero-or-greater amount in either Money In or Money Out, not both."
    bank.add_data_validation(rule)
    rule.add(f"{column}3:{column}202")

payroll = wb["Payroll"]
gross_pay = DataValidation(
    type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
)
gross_pay.showErrorMessage = True
gross_pay.errorTitle = "Invalid gross pay"
gross_pay.error = "Gross pay must be zero or greater."
payroll.add_data_validation(gross_pay)
gross_pay.add("E3:E204")

tax = wb["Tax"]
tax_rate = DataValidation(
    type="decimal", operator="between", formula1="0", formula2="1",
    allow_blank=False,
)
tax_rate.showErrorMessage = True
tax_rate.errorTitle = "Invalid tax rate"
tax_rate.error = "Enter a tax rate between 0% and 100%."
tax.add_data_validation(tax_rate)
tax_rate.add("C5:C16")

for column, label in (("B", "taxable base"), ("E", "eligible input tax"), ("G", "tax payment")):
    amount_rule = DataValidation(
        type="decimal", operator="greaterThanOrEqual", formula1="0",
        allow_blank=False,
    )
    amount_rule.showErrorMessage = True
    amount_rule.errorTitle = "Invalid tax amount"
    amount_rule.error = f"Enter a zero-or-greater {label} amount."
    tax.add_data_validation(amount_rule)
    amount_rule.add(f"{column}5:{column}16")

for sheet_name, date_range, title_text, error_text in (
    ("Journal", "A5:A504", "Invalid journal date", "Enter a valid journal date."),
    ("Bank Statement", "A3:A202", "Invalid statement date", "Enter a valid bank statement date."),
    ("Payroll", "A3:A204", "Invalid pay date", "Enter a valid payroll date."),
):
    sh = wb[sheet_name]
    date_rule = DataValidation(
        type="date", operator="between", formula1="DATE(2000,1,1)",
        formula2="DATE(2100,12,31)", allow_blank=True,
    )
    date_rule.showErrorMessage = True
    date_rule.errorTitle = title_text
    date_rule.error = error_text + " Allowed range: 1-Jan-2000 to 31-Dec-2100."
    sh.add_data_validation(date_rule)
    date_rule.add(date_range)

tx = wb["Transactions"]
tx_date = DataValidation(
    type="date", operator="between", formula1="DATE(2000,1,1)",
    formula2="DATE(2100,12,31)", allow_blank=True,
)
tx_date.showErrorMessage = True
tx_date.errorTitle = "Invalid transaction date"
tx_date.error = "Enter a valid date between 1-Jan-2000 and 31-Dec-2100."
tx_amount = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=True)
tx_amount.showErrorMessage = True
tx_amount.errorTitle = "Invalid transaction amount"
tx_amount.error = "Enter a positive amount greater than zero."
tx.add_data_validation(tx_date)
tx_date.add("A3:A1004")
tx.add_data_validation(tx_amount)
tx_amount.add("E3:E1004")

dash = wb["Dashboard"]
dash["J10"] = '=IF(SUMPRODUCT((Inventory!$K$5:$K$207<>"")*(Inventory!$K$5:$K$207<>"OK"))>0,"REVIEW INPUTS",SUM(Inventory!$L$5:$L$207)-SUM(Inventory!$H$5:$H$207))'

instructions = wb["Instructions"]
for row in instructions.iter_rows():
    for cell in row:
        if isinstance(cell.value, str) and "Enter purchases and sales chronologically." in cell.value:
            cell.value = (
                "Enter purchases and sales in date order. Review the Inventory Validation Status column. "
                "Invalid movements are excluded from stock calculations; overselling is flagged and can "
                "create negative stock. A later purchase first clears the deficit, and only remaining "
                "units add value to stock. Column M shows current remaining stock value on the latest movement row for each SKU, and the summary strip shows total quantity, stock value and COGS. The Dashboard and PDF show REVIEW INPUTS while any inventory warning remains. Correct out-of-order rows before relying on costing."
            )

dash = wb["Dashboard"]
start_date = DataValidation(
    type="custom", formula1="=AND(ISNUMBER(B4),B4<=D4)", allow_blank=False,
)
start_date.showErrorMessage = True
start_date.errorTitle = "Invalid reporting period"
start_date.error = "Start Date must be a valid date on or before End Date."
end_date = DataValidation(
    type="custom", formula1="=AND(ISNUMBER(D4),D4>=B4)", allow_blank=False,
)
end_date.showErrorMessage = True
end_date.errorTitle = "Invalid reporting period"
end_date.error = "End Date must be a valid date on or after Start Date."
dash.add_data_validation(start_date)
start_date.add("B4")
dash.add_data_validation(end_date)
end_date.add("D4")

wb.calculation.fullCalcOnLoad = True
wb.calculation.forceFullCalc = True
wb.calculation.calcMode = "auto"
wb.save(BOOK)
print(
    "Applied inventory input/status safeguards, AR/AP payment controls, "
    "transaction validation and dashboard date-range validation."
)


# Protect calculated cells while keeping all intended data-entry areas editable.
# No password is set: users can unprotect a sheet for deliberate advanced work.
from copy import copy
from openpyxl.utils.cell import range_boundaries

editable_ranges = {
    "Dashboard": ["B4", "D4", "F4"],
    "Settings": ["B3:B7", "E3:E12", "G3:H3"],
    "Chart of Accounts": ["A3:D14"],
    "Journal": ["A5:F504"],
    "Receivables": ["A3:G204", "J3:J204"],
    "Payables": ["A3:G204", "J3:J204"],
    "Bank Statement": ["A3:F202"],
    "Payroll": ["A3:F204", "J3:J204"],
    "Tax": ["E5:E16", "G5:G16"],
    "Inventory": ["A5:F207"],
    "Transactions": ["A3:G1004"],
    "Monthly Budget": ["B3:C86"],
    "Profit & Loss": [],
    "Cash Flow": [],
    "Instructions": [],
    "Reconciliation": [],
}

for sheet_name, ranges in editable_ranges.items():
    sh = wb[sheet_name]
    # Explicitly lock every used cell first, including formula and report cells.
    for row in sh.iter_rows():
        for cell in row:
            protection = copy(cell.protection)
            protection.locked = True
            protection.hidden = False
            cell.protection = protection

    # Unlock only approved input cells, including the prepared blank entry rows.
    for cell_range in ranges:
        min_col, min_row, max_col, max_row = range_boundaries(cell_range)
        for row in sh.iter_rows(
            min_row=min_row, max_row=max_row,
            min_col=min_col, max_col=max_col,
        ):
            for cell in row:
                protection = copy(cell.protection)
                protection.locked = False
                protection.hidden = False
                cell.protection = protection

    sh.protection.sheet = True
    # OOXML sheetProtection flags protect the selection action when True.
    # False permits selecting unlocked inputs; True prevents selecting locked
    # formula/report cells while the sheet remains protected.
    sh.protection.selectUnlockedCells = False
    sh.protection.selectLockedCells = True
    # Keep the saved active selection inside the scrollable pane. Openpyxl's
    # freeze_panes setter leaves the default A1 selection behind, above frozen
    # header rows, which can prevent Excel for the web from selecting inputs.
    if sh.sheet_view.selection:
        active_cell = sh.freeze_panes or "A1"
        for selection in sh.sheet_view.selection:
            selection.activeCell = active_cell
            selection.sqref = active_cell
    # Existing table filters remain usable; sorting is blocked to avoid breaking
    # chronological inventory costing and other row-dependent workflows.
    sh.protection.autoFilter = False
    sh.protection.sort = True

wb.save(BOOK)
print("Protected calculated cells on all 16 sheets; approved input ranges remain editable.")

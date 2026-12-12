from pathlib import Path
from zipfile import ZipFile
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries
from datetime import date
base=Path(__file__).resolve().parent
book=base/"output"/"business_finance_manager.xlsx"; pdf=base/"output"/"business_finance_report.pdf"
assert book.exists() and book.stat().st_size>5000,"Workbook missing or too small"
assert pdf.exists() and pdf.stat().st_size>1000,"PDF missing or too small"
with ZipFile(book) as z: assert z.testzip() is None,"Corrupt workbook archive"
wb=load_workbook(book,data_only=False)
required={"Dashboard","Settings","Chart of Accounts","Journal","Receivables","Payables","Bank Statement","Payroll","Tax","Inventory","Transactions","Monthly Budget","Profit & Loss","Cash Flow","Instructions","Reconciliation"}
assert required.issubset(wb.sheetnames),f"Missing sheets: {required-set(wb.sheetnames)}"
assert "INDIRECT" in wb["Journal"].data_validations.dataValidation[0].formula1,"Journal account dropdown reference missing"
start_value=wb["Dashboard"]["B4"].value;end_value=wb["Dashboard"]["D4"].value
start_date=start_value.date() if hasattr(start_value,"date") else start_value
end_date=end_value.date() if hasattr(end_value,"date") else end_value
reporting_year=int(wb["Settings"]["B3"].value)
assert start_date==date(reporting_year,1,1) and end_date==date(reporting_year,12,31),"Dashboard date cells should follow the configured reporting year"
assert str(wb["Settings"]["B7"].value).strip(),"Business name setup field is blank"
assert wb["Settings"]["B5"].number_format=="0.0%","Default tax rate should display as a percentage"
settings_validations = wb["Settings"].data_validations.dataValidation
assert any("B3" in str(dv.sqref) and dv.type=="whole" for dv in settings_validations),"Reporting year input validation is missing"
assert any("B4" in str(dv.sqref) and dv.type=="custom" and "CODE(" in dv.formula1 for dv in settings_validations),"Three-letter currency-code validation is missing"
assert any("B5" in str(dv.sqref) for dv in settings_validations),"Default tax rate input validation is missing"
assert any("B6" in str(dv.sqref) and dv.type=="decimal" for dv in settings_validations),"Opening cash balance validation is missing"
assert wb["Settings"]["F3"].value=="All","Dashboard category filter must include All"
category_values = [str(wb["Settings"].cell(r,5).value or "").strip() for r in range(3,13)]
assert len(category_values)==10 and all(category_values) and len(set(category_values))==10,"Editable transaction categories must be populated and unique"
sales_category = str(wb["Settings"]["G3"].value or "").strip()
inventory_category = str(wb["Settings"]["H3"].value or "").strip()
assert sales_category in category_values, "COGS Sales Category must match an editable transaction category"
assert inventory_category in category_values, "Inventory Purchase Category must match an editable transaction category"
for cell in ("G3","H3"):
    assert any(cell in str(dv.sqref) and dv.type=="list" and "FinanceCategories" in str(dv.formula1) for dv in settings_validations), f"{cell} must use the editable transaction category dropdown"
assert any("E5:E207" in str(dv.sqref) for dv in wb["Inventory"].data_validations.dataValidation),"Inventory quantity validation is missing"
assert any("F5:F207" in str(dv.sqref) for dv in wb["Inventory"].data_validations.dataValidation),"Inventory unit-cost validation is missing"
assert any("A5:A207" in str(dv.sqref) for dv in wb["Inventory"].data_validations.dataValidation),"Inventory date validation is missing"
assert wb["Inventory"]["K4"].value=="Validation Status","Inventory warning column missing"
assert "OVERSOLD" in wb["Inventory"]["K6"].value,"Inventory overselling warning formula missing"
assert wb["Inventory"].tables["InventoryTable"].ref=="A4:M207","Inventory table should include warning, stock-value and current-value columns"
inventory_columns = wb["Inventory"].tables["InventoryTable"].tableColumns
assert len(inventory_columns)==13,"Inventory table metadata must define all 13 columns"
assert [column.name for column in inventory_columns]==[wb["Inventory"].cell(4,col).value for col in range(1,14)],"Inventory table column names must match worksheet headers"
assert wb["Inventory"].tables["InventoryTable"].autoFilter.ref=="A4:M207","Inventory table filters must cover all 13 columns"
assert wb["Inventory"]["L4"].value=="Value Added to Stock","Inventory stock-value helper column missing"
assert wb["Inventory"]["M4"].value=="Current Remaining Stock Value","Current remaining stock value column missing"
assert "A1:M1" in {str(rng) for rng in wb["Inventory"].merged_cells.ranges} and "A2:M2" in {str(rng) for rng in wb["Inventory"].merged_cells.ranges},"Inventory title and instruction areas must span the extended table"
assert all(rng in {str(x) for x in wb["Inventory"].merged_cells.ranges} for rng in ("A3:C3","D3:F3","G3:I3","J3:M3")),"Inventory live totals strip must be visible above the table"
assert "COUNTIF(B7:$B$207,B6)" in wb["Inventory"]["M6"].value and "I6*J6" in wb["Inventory"]["M6"].value,"Current stock value must display only on the latest movement row for each SKU"
assert "SUM($M$5:$M$207)" in wb["Inventory"]["D3"].value and "SUM($H$5:$H$207)" in wb["Inventory"]["G3"].value,"Inventory live summary must total current stock value and COGS"
assert "REVIEW INPUTS" in wb["Inventory"]["A3"].value and "REVIEW INPUTS" in wb["Inventory"]["J3"].value,"Inventory summary must flag invalid movement rows"
assert "MAX(0,E6+MIN(0," in wb["Inventory"]["L6"].value and "F6" in wb["Inventory"]["L6"].value,"Stock value added must clear prior negative stock before valuing remaining units"
assert "Inventory!$L$5:$L$207" in wb["Dashboard"]["J10"].value and "Inventory!$H$5:$H$207" in wb["Dashboard"]["J10"].value,"Dashboard inventory value must use net stock value added minus sale COGS"
assert "SUMPRODUCT" in wb["Dashboard"]["J10"].value and "REVIEW INPUTS" in wb["Dashboard"]["J10"].value,"Dashboard must flag inventory totals when validation issues exist"
assert any("A3:A1004" in str(dv.sqref) for dv in wb["Transactions"].data_validations.dataValidation),"Transaction date validation missing"
assert any("E3:E1004" in str(dv.sqref) for dv in wb["Transactions"].data_validations.dataValidation),"Transaction amount validation missing"
for sheet_name in ("Receivables","Payables"):
    sheet = wb[sheet_name]
    paid_rules=[dv for dv in sheet.data_validations.dataValidation if "G3:G204" in str(dv.sqref)]
    assert len(paid_rules)==1 and paid_rules[0].type=="custom",f"{sheet_name} should have one combined paid-amount validation rule"
    for column, cell_range in (("C","C3:C204"),("D","D3:D204"),("J","J3:J204")):
        date_rules=[dv for dv in sheet.data_validations.dataValidation if cell_range in str(dv.sqref)]
        assert len(date_rules)==1, f"{sheet_name} {column} date validation is missing"
    assert "MISSING DUE DATE" in sheet["I3"].value and "OVERPAID" in sheet["I3"].value, f"{sheet_name} status formula must flag missing due dates and overpayments"
    assert "MISSING PAYMENT DATE" in sheet["I3"].value, f"{sheet_name} status formula must require a date for recorded payments"
assert wb["Dashboard"]["J7"].value=="=SUM(Receivables!$H$3:$H$204)", "Receivables KPI must total only validated balance cells"
assert wb["Dashboard"]["A10"].value=="=SUM(Payables!$H$3:$H$204)", "Payables KPI must total only validated balance cells"
for sheet_name, cell_range in (("Journal","A5:A504"),("Bank Statement","A3:A202"),("Payroll","A3:A204")):
    assert any(cell_range in str(dv.sqref) for dv in wb[sheet_name].data_validations.dataValidation), f"{sheet_name} date validation is missing"
for cell_range in ("E5:E504", "F5:F504"):
    assert any(cell_range in str(dv.sqref) for dv in wb["Journal"].data_validations.dataValidation), f"Journal amount validation missing for {cell_range}"
assert "COUNTA(A5:F5)" in wb["Journal"]["H5"].value and "IFERROR" in wb["Journal"]["H5"].value, "Journal row-level debit/credit checks are missing"
assert wb["Journal"]["E505"].value=="=SUM(E5:E504)","Journal debit total formula is missing"
assert wb["Journal"]["F505"].value=="=SUM(F5:F504)","Journal credit total formula is missing"
assert wb["Journal"]["G505"].value=="=E505-F505","Journal debit/credit difference formula is missing"
assert "BALANCED" in wb["Journal"]["H505"].value and "CHECK TOTALS" in wb["Journal"]["H505"].value,"Journal overall balance status formula is missing"
assert wb["Journal"]["E3"].value=="=E505" and wb["Journal"]["F3"].value=="=F505" and wb["Journal"]["G3"].value=="=G505" and wb["Journal"]["H3"].value=="=H505","Printable Journal summary must mirror all-entry totals and balance status"
assert "A3:D3" in {str(rng) for rng in wb["Journal"].merged_cells.ranges},"Printable Journal summary label must remain visible beside the totals"
for row_number in (5, 16, 504):
    assert wb["Journal"].cell(row_number, 1).alignment.horizontal == "center", "Journal dates should be centered for readability"
    assert wb["Journal"].cell(row_number, 2).alignment.horizontal == "center", "Journal references should be centered for readability"
for cell_range in ("D3:D202", "E3:E202"):
    assert any(cell_range in str(dv.sqref) for dv in wb["Bank Statement"].data_validations.dataValidation), f"Bank statement amount validation missing for {cell_range}"
assert "CHECK AMOUNT" in wb["Bank Statement"]["G3"].value and "MISSING BANK REF" in wb["Bank Statement"]["G3"].value, "Bank statement amount/reference checks are missing"
assert "COUNTIF(Journal!$B$5:$B$504,F3)" in wb["Bank Statement"]["G3"].value and "JOURNAL REF NOT FOUND" in wb["Bank Statement"]["G3"].value, "Bank statement must verify that a manually entered Journal Ref exists"
assert any("E3:E204" in str(dv.sqref) for dv in wb["Payroll"].data_validations.dataValidation), "Payroll gross pay validation is missing"
payroll = wb["Payroll"]
assert payroll.tables["PayrollTable"].ref == "A2:J204", "Payroll input table must retain all 202 entry rows"
assert payroll["A205"].value == "PAYROLL TOTALS", "Visible Payroll totals label is missing"
assert "A3:D205" in {str(rng) for rng in payroll.merged_cells.ranges} or "A205:D205" in {str(rng) for rng in payroll.merged_cells.ranges}, "Payroll totals label must span the first four columns"
for cell, expected in {
    "E205": "=SUM(E3:E204)",
    "G205": "=SUM(G3:G204)",
    "H205": "=SUM(H3:H204)",
    "I205": "=SUM(I3:I204)",
}.items():
    assert payroll[cell].value == expected, f"Payroll totals formula missing or changed in {cell}"
assert payroll["J205"].value == "Totals for all entered payroll records", "Payroll totals explanation is missing"
actual_payroll_print_area = str(payroll.print_area or "").replace("$", "").replace("[", "").replace("]", "").replace("'", "")
normalized_payroll_print_area = actual_payroll_print_area.replace("$", "")
assert normalized_payroll_print_area.endswith("Payroll!A1:J4,Payroll!A205:J214"), f"Payroll print area should print entered records and the compact summary separately without blank prepared rows; got {payroll.print_area!r}"
assert payroll["A207"].value == "PAYROLL SUMMARY", "Payroll summary heading is missing"
assert payroll["D210"].value == '=COUNTIF(A3:A204,"<>")', "Payroll record count summary formula is missing"
assert payroll["H210"].value == "=E205", "Payroll gross pay summary link is missing"
assert payroll["D212"].value == "=G205", "Payroll deductions summary link is missing"
assert payroll["H212"].value == "=H205", "Payroll net pay summary link is missing"
assert payroll["D214"].value == "=I205", "Payroll employer cost summary link is missing"
assert payroll["H214"].value == '=IFERROR(H205/COUNTIF(A3:A204,"<>"),0)', "Payroll average net pay summary formula is missing"
assert payroll.row_dimensions[205].height >= 28, "Payroll totals row needs readable height"
assert payroll["E205"].fill.fgColor.rgb[-6:] == "17365D", "Payroll totals row should use the navy summary style"
assert any("C5:C16" in str(dv.sqref) for dv in wb["Tax"].data_validations.dataValidation), "Tax rate validation is missing"
for cell_range in ("B5:B16", "E5:E16", "G5:G16"):
    assert any(cell_range in str(dv.sqref) for dv in wb["Tax"].data_validations.dataValidation), f"Tax amount validation is missing for {cell_range}"
assert any("B4" in str(dv.sqref) for dv in wb["Dashboard"].data_validations.dataValidation) and any("D4" in str(dv.sqref) for dv in wb["Dashboard"].data_validations.dataValidation),"Dashboard date-range validation missing"
assert "FinanceCategories" in wb.defined_names and "FinanceDashboardCategories" in wb.defined_names,"Reusable category named ranges are missing"
assert len([wb["Settings"].cell(r,5).value for r in range(3,13) if wb["Settings"].cell(r,5).value])==10,"Editable category list is incomplete"
assert all(wb["Settings"].cell(r+1,6).value==f"=E{r}" for r in range(3,13)),"Dashboard filter options should follow editable transaction categories"
assert "Settings!$B$7" in wb["Dashboard"]["A1"].value,"Dashboard title should use the editable business name"
assert any("FinanceDashboardCategories" in str(dv.formula1) for dv in wb["Dashboard"].data_validations.dataValidation),"Dashboard category filter should use editable Settings categories"
assert any("FinanceCategories" in str(dv.formula1) for dv in wb["Transactions"].data_validations.dataValidation),"Transaction category dropdown should use editable Settings categories"
assert "SUMIFS" in wb["Dashboard"]["A7"].value and "$B$4" in wb["Dashboard"]["A7"].value,"Dashboard KPI filters missing"
assert "SUMIFS" in wb["Dashboard"]["D10"].value and "Payroll!$A$3:$A$204" in wb["Dashboard"]["D10"].value and "$B$4" in wb["Dashboard"]["D10"].value and "($D$4+1)" in wb["Dashboard"]["D10"].value, "Payroll Net KPI must follow the selected date range"
assert "SUMIFS" in wb["Dashboard"]["G10"].value and "Tax!$A$5:$A$16" in wb["Dashboard"]["G10"].value and "$B$4" in wb["Dashboard"]["G10"].value and "($D$4+1)" in wb["Dashboard"]["G10"].value, "Estimated Tax Balance KPI must follow the selected date range"
assert '($D$4+1)' in wb["Dashboard"]["A7"].value and '($D$4+1)' in wb["Dashboard"]["D7"].value and '($D$4+1)' in wb["Dashboard"]["A13"].value,"Dashboard end-date filters must include timestamps throughout the selected final day"
assert "A7-D7-A13" in wb["Dashboard"]["G7"].value and "REVIEW INPUTS" in wb["Dashboard"]["G7"].value,"Dashboard filtered net result must subtract COGS and warn on invalid Inventory inputs"
assert "SUMIFS" in wb["Dashboard"]["A13"].value and "Inventory!$H$5:$H$207" in wb["Dashboard"]["A13"].value,"Dashboard Inventory COGS KPI formula missing"
assert "Settings!$H$3" in wb["Dashboard"]["D7"].value,"Dashboard operating expenses must exclude the configured Inventory Purchase Category"
assert 'OR($F$4="All",$F$4=Settings!$G$3)' in wb["Dashboard"]["A13"].value,"Dashboard COGS should follow the explicit COGS Sales Category setting"
assert len(wb["Dashboard"]._charts) >= 1 and len(wb["Dashboard"]._charts[0].ser)==3,"Dashboard chart must show income, operating expenses and Inventory COGS"
assert wb["Dashboard"]._charts[0].anchor._from.row >= 13, "Dashboard chart must start below the KPI cards"
assert "A12:L12" in {str(rng) for rng in wb["Dashboard"].merged_cells.ranges} and "A13:L13" in {str(rng) for rng in wb["Dashboard"].merged_cells.ranges}, "Inventory COGS KPI must be centered across the dashboard width"
assert "SUMIFS" in wb["Dashboard"]["B36"].value and "$F$4" in wb["Dashboard"]["B36"].value,"Filtered dashboard chart helper missing"
assert "MIN($D$4+1,EOMONTH(A36,0)+1)" in wb["Dashboard"]["B36"].value and "MIN($D$4+1,EOMONTH(A36,0)+1)" in wb["Dashboard"]["C36"].value and "MIN($D$4+1,EOMONTH(A36,0)+1)" in wb["Dashboard"]["D36"].value,"Monthly chart filters must include timestamps on the final selected day"
assert "Inventory!$H$5:$H$207" in wb["Dashboard"]["D36"].value and "Settings!$G$3" in wb["Dashboard"]["D36"].value,"Dashboard monthly chart must include date-filtered COGS for the explicit sales category"
pl=wb["Profit & Loss"]
assert [pl.cell(2,col).value for col in range(1,8)]==["Month","Income","Operating Expenses","Inventory COGS","Net Profit","Profit Margin","Expense Ratio"],"P&L columns must separate operating expenses and Inventory COGS"
assert pl.tables["PLTable"].ref=="A2:G14","P&L table must include all seven columns"
assert pl["A16"].value and pl.row_dimensions[16].height >= 54, "P&L explanatory note needs enough height to print fully"
assert "Inventory!$H$5:$H$207" in pl["D3"].value,"Monthly P&L must calculate Inventory COGS by sale date"
assert "Settings!$H$3" in pl["C3"].value,"Monthly P&L must exclude the configured Inventory Purchase Category from operating expenses"
assert "B3-C3-D3" in pl["E3"].value and "REVIEW INPUTS" in pl["E3"].value,"Monthly net profit must deduct COGS and flag unresolved Inventory warnings"
assert "REVIEW INPUTS" in pl["F3"].value and "REVIEW INPUTS" in pl["G3"].value,"Profit Margin and Expense Ratio must also be flagged when Inventory needs review"
assert "C3+D3" in pl["G3"].value,"Expense ratio must include operating expenses plus Inventory COGS"
assert "SUMIFS(Transactions!$E$3:$E$1004" in wb["Cash Flow"]["D3"].value and '"Expense"' in wb["Cash Flow"]["D3"].value,"Cash Flow must retain all cash expense transactions, including inventory purchases"
assert wb["Cash Flow"].column_dimensions["E"].width >= 20 and wb["Cash Flow"].row_dimensions[2].height >= 30, "Cash Flow headings need sufficient width and height for readable printing"
assert not any(wb["Dashboard"].column_dimensions[c].hidden for c in ("A","B","C")),"Dashboard chart source data must remain visible for Excel/WPS compatibility"
assert "LOOKUP" in wb["Inventory"]["H6"].value and "INDEX" in wb["Inventory"]["H6"].value,"SKU-specific moving average formula missing"
assert "E7*F7" in wb["Inventory"]["G7"].value and "<0" in wb["Inventory"]["J7"].value and "F7" in wb["Inventory"]["J7"].value,"Inventory purchase value must remain gross while average cost clears prior stock deficits correctly"
assert "MISSING SKU" in wb["Inventory"]["K5"].value and "TRIM(B5)" in wb["Inventory"]["K5"].value,"Inventory status must flag missing or whitespace-only SKUs"
assert "ISNUMBER(A6)" in wb["Inventory"]["G6"].value and "ISNUMBER(F6)" in wb["Inventory"]["G6"].value,"Invalid-date or invalid-cost purchases must not be valued"
assert "ISNUMBER(A6)" in wb["Inventory"]["H6"].value and "ISNUMBER(E6)" in wb["Inventory"]["H6"].value and "MIN(E6" in wb["Inventory"]["H6"].value,"Sale COGS must ignore invalid rows and cost only available stock"
assert "ISNUMBER(A6)" in wb["Inventory"]["I6"].value and "E6>0" in wb["Inventory"]["I6"].value,"Running stock must ignore invalid movement rows"
assert "ISNUMBER(F6)" in wb["Inventory"]["J6"].value,"Average cost must ignore purchases with invalid unit costs"
assert "$B$5:INDEX($B:$B,ROW()-1)" in wb["Inventory"]["I6"].value and "SUMIFS" in wb["Inventory"]["I6"].value,"SKU-specific running quantity formula missing"
assert len(wb["Journal"].tables)>0 and len(wb["Transactions"].tables)>0,"Expected tables missing"
totals={}
for row in wb["Journal"].iter_rows(min_row=5,max_row=16,values_only=True):
 ref,debit,credit=row[1],row[4],row[5]
 if ref:
  pair=totals.setdefault(ref,[0.0,0.0]);pair[0]+=debit or 0;pair[1]+=credit or 0
for ref,(debit,credit) in totals.items(): assert abs(debit-credit)<0.001,f"Unbalanced sample journal {ref}"
# Visual-foundation regression checks: design changes must preserve all workbook behavior.
expected_freeze = {
    "Dashboard": "A5", "Settings": "A3", "Chart of Accounts": "A3",
    "Journal": "A5", "Receivables": "A3", "Payables": "A3",
    "Bank Statement": "A3", "Payroll": "A3", "Tax": "A5",
    "Inventory": "A5", "Transactions": "A3", "Monthly Budget": "A3",
    "Profit & Loss": "A3", "Cash Flow": "A3", "Instructions": "A3", "Reconciliation": "A5",
}
for sheet_name, freeze_cell in expected_freeze.items():
    assert wb[sheet_name].freeze_panes == freeze_cell, (
        f"{sheet_name} freeze panes should be {freeze_cell}, "
        f"got {wb[sheet_name].freeze_panes!r}"
    )

for sheet_name in ("Dashboard",):
    assert wb[sheet_name].sheet_properties.tabColor.rgb[-6:] == "0F766E", (
        f"{sheet_name} dashboard tab color is inconsistent"
    )
for sheet_name in (
    "Settings", "Chart of Accounts", "Journal", "Receivables", "Payables",
    "Bank Statement", "Payroll", "Tax", "Inventory", "Transactions", "Monthly Budget",
):
    assert wb[sheet_name].sheet_properties.tabColor.rgb[-6:] == "4472C4", (
        f"{sheet_name} data tab color is inconsistent"
    )
for sheet_name in ("Profit & Loss", "Cash Flow", "Reconciliation"):
    assert wb[sheet_name].sheet_properties.tabColor.rgb[-6:] == "17365D", (
        f"{sheet_name} report tab color is inconsistent"
    )
assert wb["Instructions"].sheet_properties.tabColor.rgb[-6:] == "64748B", (
    "Instructions tab color is inconsistent"
)
assert wb["Instructions"]["A25"].value and wb["Instructions"].row_dimensions[25].height > 42, "Long Inventory instructions need expanded row height"
assert wb["Instructions"]["A28"].value and wb["Instructions"].row_dimensions[28].height > 42, "Long Dashboard instructions need expanded row height"

expected_orientation = {
    "Dashboard": "landscape", "Settings": "landscape",
    "Chart of Accounts": "portrait", "Journal": "landscape",
    "Receivables": "landscape", "Payables": "landscape",
    "Bank Statement": "landscape", "Payroll": "landscape",
    "Tax": "landscape", "Inventory": "landscape",
    "Transactions": "landscape", "Monthly Budget": "landscape",
    "Profit & Loss": "landscape", "Cash Flow": "landscape", "Reconciliation": "landscape",
    "Instructions": "portrait",
}
for sheet_name, orientation in expected_orientation.items():
    assert wb[sheet_name].page_setup.orientation == orientation, (
        f"{sheet_name} print orientation should be {orientation}"
    )
expected_repeat_rows = {
    "Dashboard": "1:4", "Settings": "2:2", "Chart of Accounts": "2:2",
    "Journal": "4:4", "Receivables": "2:2", "Payables": "2:2",
    "Bank Statement": "2:2", "Payroll": "2:2", "Tax": "4:4",
    "Inventory": "4:4", "Transactions": "2:2", "Monthly Budget": "2:2",
    "Profit & Loss": "2:2", "Cash Flow": "2:2", "Instructions": "1:1", "Reconciliation": "4:4",
}
for sheet_name, repeat_rows in expected_repeat_rows.items():
    actual_repeat_rows = str(wb[sheet_name].print_title_rows or "").replace("$", "")
    assert actual_repeat_rows == repeat_rows, (
        f"{sheet_name} repeated print headings should be {repeat_rows}, "
        f"got {wb[sheet_name].print_title_rows!r}"
    )
actual_dashboard_print_area = str(wb["Dashboard"].print_area or "").replace("$", "").replace("[", "").replace("]", "").replace("'", "")
assert actual_dashboard_print_area.endswith("A1:L32"), (
    "Dashboard print area should exclude helper data below the report; "
    f"got {wb['Dashboard'].print_area!r}"
)

assert "A1:H1" in {str(rng) for rng in wb["Settings"].merged_cells.ranges}, "Settings title must span all eight printed columns"
assert wb["Settings"].column_dimensions["C"].width >= 38, "Settings description column needs enough width for readable print layout"
for row_number in range(3, 8):
    assert wb["Settings"].cell(row_number, 2).alignment.indent >= 1, f"Settings value B{row_number} needs padding"
    assert wb["Settings"].cell(row_number, 3).alignment.indent >= 2, f"Settings description C{row_number} needs separation"
assert wb["Settings"]["B3"].alignment.horizontal == "right" and wb["Settings"]["B3"].alignment.indent >= 3, "Reporting Year value needs extra right-side print separation"
assert wb["Dashboard"]["A4"].alignment.wrap_text and wb["Dashboard"]["A4"].alignment.indent >= 1, "Dashboard filter labels need print-safe spacing"
for cell in ("B4", "D4", "F4"):
    assert wb["Dashboard"][cell].alignment.horizontal == "center" and wb["Dashboard"][cell].alignment.indent >= 1, f"Dashboard filter value {cell} needs print-safe spacing"
assert wb["Dashboard"].row_dimensions[4].height >= 32, "Dashboard filter strip needs enough height"
assert wb["Journal"].column_dimensions["F"].width >= 18 and wb["Journal"].column_dimensions["G"].width >= 18, "Journal Credit and Period columns need additional separation"
assert wb["Journal"]["F5"].alignment.horizontal == "right" and wb["Journal"]["F5"].alignment.indent >= 1, "Journal Credit values should be right-aligned with padding"
assert wb["Journal"]["G5"].alignment.horizontal == "left" and wb["Journal"]["G5"].alignment.indent >= 1, "Journal Period values should be left-aligned with padding"

assert wb["Dashboard"]._charts and len(wb["Dashboard"]._charts[0].ser) == 3, (
    "Existing three-series Dashboard chart must remain intact"
)
assert wb["Journal"]["E505"].value == "=SUM(E5:E504)", "Journal total formula changed during styling"
assert wb["Profit & Loss"]["E3"].value.startswith("=IF("), "P&L net-profit formula changed during styling"
assert wb["Cash Flow"]["F3"].value == "=B3+E3", "Cash Flow closing balance formula changed during styling"
recon=wb["Reconciliation"]
assert recon["D5"].value == "=IF(ABS(B5-C5)<0.01,0,ROUND(B5-C5,2))", "Reconciliation differences must normalize near-zero values and round to cents"
assert recon["E5"].value and "ABS(D5)" in recon["E5"].value, "Journal reconciliation status formula missing"
assert "Cash Flow" in recon["B6"].value and "Journal!$D$5:$D$504" in recon["C6"].value, "Cash balance reconciliation missing"
assert "Receivables" in recon["B8"].value and "Accounts Receivable" in recon["C8"].value, "Receivables reconciliation missing"
assert "Payables" in recon["B9"].value and "Accounts Payable" in recon["C9"].value, "Payables reconciliation missing"
assert "Payroll" in recon["B10"].value and "Payroll Expense" in recon["C10"].value, "Payroll expense reconciliation missing"
assert "Inventory" in recon["B11"].value and "Inventory" in recon["C11"].value, "Inventory value reconciliation missing"
assert "Cost of Goods Sold" in recon["C12"].value, "Inventory COGS reconciliation missing"
assert "Tax Payable" in recon["C14"].value, "Payroll withholding reconciliation missing"
assert recon["A16"].value == "Failed Checks", "Reconciliation count must be clearly labeled as failed checks"
assert "COUNTIF(E5:E14" in recon["B16"].value and "ALL CHECKS PASS" in recon["D16"].value, "Overall reconciliation status missing"



# Formula protection regression checks: verify every intended input cell across all 16 sheets.
# Also ensure no formula is editable and no unintended cell is unlocked.
expected_editable_ranges = {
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
assert set(expected_editable_ranges) == required, "Protection map must cover all 16 workbook sheets"
for sheet_name, sh in ((name, wb[name]) for name in required):
    assert sh.protection.sheet, f"{sheet_name} must protect calculated cells"
    assert sh.protection.selectUnlockedCells is False, f"{sheet_name} must allow selecting unlocked input cells"
    expected_active = sh.freeze_panes or "A1"
    assert sh.sheet_view.selection, f"{sheet_name} must have a saved active selection"
    assert all(sel.activeCell == expected_active and str(sel.sqref) == expected_active for sel in sh.sheet_view.selection), f"{sheet_name} active selection must be inside the frozen-pane scroll area ({expected_active})"
    assert sh.protection.selectLockedCells is True, f"{sheet_name} must prevent selecting locked cells"
    assert sh.protection.autoFilter is False, f"{sheet_name} must allow existing table filters"
    assert sh.protection.password is None, f"{sheet_name} must not introduce an unknown protection password"

    allowed_unlocked = set()
    for cell_range in expected_editable_ranges[sheet_name]:
        min_col, min_row, max_col, max_row = range_boundaries(cell_range)
        for row in sh.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
            for cell in row:
                allowed_unlocked.add(cell.coordinate)
                assert cell.protection.locked is False, (
                    f"{sheet_name}!{cell.coordinate} in approved input range {cell_range} must be editable"
                )
                assert cell.data_type != "f" and not (
                    isinstance(cell.value, str) and cell.value.startswith("=")
                ), f"{sheet_name}!{cell.coordinate} must not place a formula in an editable input range"

    for row in sh.iter_rows():
        for cell in row:
            if cell.data_type == "f" or (
                isinstance(cell.value, str) and cell.value.startswith("=")
            ):
                assert cell.protection.locked is True, (
                    f"{sheet_name}!{cell.coordinate} formula cell must remain protected"
                )
            if cell.protection.locked is False:
                assert cell.coordinate in allowed_unlocked, (
                    f"{sheet_name}!{cell.coordinate} is unlocked outside an approved input range"
                )

protected_formula_cells = {
    "Dashboard": ["A7", "D7", "G7", "J7", "D10", "G10"],
    "Settings": ["F4", "F13"],
    "Journal": ["G5", "H5", "E505", "H505"],
    "Receivables": ["H3", "I3"],
    "Payables": ["H3", "I3"],
    "Bank Statement": ["G3"],
    "Payroll": ["G3", "H3", "I3"],
    "Tax": ["A5", "B5", "C5", "D5", "F5", "H5"],
    "Inventory": ["G5", "H5", "I5", "J5", "K5", "L5", "M5"],
    "Monthly Budget": ["A3", "D3", "E3", "F3", "G3"],
    "Profit & Loss": ["A3", "B3", "C3", "D3", "E3", "F3", "G3"],
    "Cash Flow": ["A3", "B3", "C3", "D3", "E3", "F3"],
    "Reconciliation": ["B5", "C5", "D5", "E5", "B16", "D16"],
}
for sheet_name, cells in protected_formula_cells.items():
    for address in cells:
        assert wb[sheet_name][address].protection.locked, f"{sheet_name}!{address} must be locked"

# Print-spacing regression checks for the four audited sheets.
for sheet_name in ("Receivables", "Payables"):
    sh = wb[sheet_name]
    for address, horizontal in {
        "D3": "right", "E3": "left", "F3": "right", "H3": "right", "I3": "left"
    }.items():
        assert sh[address].alignment.horizontal == horizontal and sh[address].alignment.indent >= 1, f"{sheet_name}!{address} needs print-safe separation"
payroll = wb["Payroll"]
for address, horizontal in {
    "A3": "right", "B3": "left", "I3": "right", "J3": "left"
}.items():
    assert payroll[address].alignment.horizontal == horizontal and payroll[address].alignment.indent >= 1, f"Payroll!{address} needs print-safe separation"

# Group 3 print-spacing regression checks.
for sheet_name, row_number, expected in (
    ("Inventory", 5, {"A": "right", "B": "left"}),
    ("Transactions", 3, {"A": "right", "B": "left", "E": "right", "F": "left"}),
    ("Monthly Budget", 3, {"A": "right", "B": "left", "E": "right", "F": "left"}),
):
    sh = wb[sheet_name]
    for column, horizontal in expected.items():
        cell = sh[f"{column}{row_number}"]
        assert cell.alignment.horizontal == horizontal and cell.alignment.indent >= 1, (
            f"{sheet_name}!{column}{row_number} needs print-safe separation"
        )

print("Validation passed: workbook integrity, 16 sheets, finance formulas, inputs, chart, shared tab styling, individual freeze panes, print orientations and repeated headings.")

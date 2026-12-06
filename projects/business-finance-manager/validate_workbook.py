from pathlib import Path
from openpyxl import load_workbook
from zipfile import ZipFile

base=Path(__file__).resolve().parent
book=base/"output"/"business_finance_manager.xlsx"
pdf=base/"output"/"business_finance_report.pdf"
assert book.exists() and book.stat().st_size>5000, "Workbook missing or unexpectedly small"
assert pdf.exists() and pdf.stat().st_size>1000, "PDF missing or unexpectedly small"
with ZipFile(book) as z:
    bad=z.testzip()
    assert bad is None, f"Corrupt workbook archive member: {bad}"
wb=load_workbook(book,data_only=False)
required={"Dashboard","Settings","Chart of Accounts","Journal","Receivables","Payables","Bank Statement","Payroll","Tax","Inventory","Transactions","Monthly Budget","Profit & Loss","Cash Flow","Instructions"}
assert required.issubset(set(wb.sheetnames)), f"Missing sheets: {required-set(wb.sheetnames)}"
assert wb["Journal"]["H5"].value and "SUMIF" in wb["Journal"]["H5"].value, "Journal balancing formula missing"
assert wb["Tax"]["C5"].value=="=Settings!$B$5", "Tax rate must link to Settings default rate"
assert len(wb["Journal"].tables)>=1 and len(wb["Transactions"].tables)>=1, "Expected Excel tables missing"
assert wb["Dashboard"]["A7"].value and wb["Dashboard"]["G7"].value, "Dashboard KPIs missing"
# Verify the sample journal is balanced by reference.
totals={}
for row in wb["Journal"].iter_rows(min_row=5,max_row=16,values_only=True):
    ref,debit,credit=row[1],row[4],row[5]
    if ref:
        pair=totals.setdefault(ref,[0.0,0.0])
        pair[0]+=debit or 0
        pair[1]+=credit or 0
for ref,(debit,credit) in totals.items():
    assert abs(debit-credit)<0.001, f"Unbalanced sample journal: {ref}"
print("Validation passed: workbook archive, required sheets, tables, formulas, sample journal balance and PDF output.")

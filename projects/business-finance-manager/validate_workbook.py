from pathlib import Path
from zipfile import ZipFile
from openpyxl import load_workbook
from datetime import date
base=Path(__file__).resolve().parent
book=base/"output"/"business_finance_manager.xlsx"; pdf=base/"output"/"business_finance_report.pdf"
assert book.exists() and book.stat().st_size>5000,"Workbook missing or too small"
assert pdf.exists() and pdf.stat().st_size>1000,"PDF missing or too small"
with ZipFile(book) as z: assert z.testzip() is None,"Corrupt workbook archive"
wb=load_workbook(book,data_only=False)
required={"Dashboard","Settings","Chart of Accounts","Journal","Receivables","Payables","Bank Statement","Payroll","Tax","Inventory","Transactions","Monthly Budget","Profit & Loss","Cash Flow","Instructions"}
assert required.issubset(wb.sheetnames),f"Missing sheets: {required-set(wb.sheetnames)}"
assert "INDIRECT" in wb["Journal"].data_validations.dataValidation[0].formula1,"Journal account dropdown reference missing"
start_value=wb["Dashboard"]["B4"].value;end_value=wb["Dashboard"]["D4"].value
start_date=start_value.date() if hasattr(start_value,"date") else start_value
end_date=end_value.date() if hasattr(end_value,"date") else end_value
assert start_date==date(2026,1,1) and end_date==date(2026,12,31),"Dashboard date cells should be editable dates"
assert "SUMIFS" in wb["Dashboard"]["A7"].value and "$B$4" in wb["Dashboard"]["A7"].value,"Dashboard KPI filters missing"
assert "SUMIFS" in wb["Dashboard"]["O2"].value and "$F$4" in wb["Dashboard"]["O2"].value,"Filtered dashboard chart helper missing"
assert "LOOKUP" in wb["Inventory"]["H6"].value and "$B$5:$B$5" in wb["Inventory"]["H6"].value,"SKU-specific moving average formula missing"
assert "$B$5:$B$5" in wb["Inventory"]["I6"].value,"SKU-specific running quantity formula missing"
assert len(wb["Journal"].tables)>0 and len(wb["Transactions"].tables)>0,"Expected tables missing"
totals={}
for row in wb["Journal"].iter_rows(min_row=5,max_row=16,values_only=True):
 ref,debit,credit=row[1],row[4],row[5]
 if ref:
  pair=totals.setdefault(ref,[0.0,0.0]);pair[0]+=debit or 0;pair[1]+=credit or 0
for ref,(debit,credit) in totals.items(): assert abs(debit-credit)<0.001,f"Unbalanced sample journal {ref}"
print("Validation passed: archive, sheets, dropdown, editable dashboard dates, filtered KPI/chart formulas, per-SKU inventory formulas, tables and balanced journal.")

"""Structural and formula checks for the integrated CRM deliverable."""
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

ROOT=Path(__file__).resolve().parents[1]
FILE=ROOT/"output"/"Professional_Small_Business_CRM.xlsx"
EXPECTED=["Dashboard","Leads","Customers","Contacts","Deals & Pipeline","Activities","Follow-ups & Tasks","Reports","Sales Targets","Import & Validation","Settings","Instructions"]
CAP={"Leads":300,"Customers":300,"Contacts":500,"Deals & Pipeline":500,"Activities":1000,"Follow-ups & Tasks":500,"Sales Targets":100}
def main():
 assert FILE.exists() and FILE.stat().st_size>25000, "CRM workbook missing or unexpectedly small"
 wb=load_workbook(FILE,data_only=False)
 assert wb.sheetnames==EXPECTED, wb.sheetnames
 for name,cap in CAP.items():
  ws=wb[name]
  assert len(ws.tables)==1, f"{name}: missing table"
  t=next(iter(ws.tables.values()))
  assert t.ref.endswith(str(5+cap)), f"{name}: wrong table capacity {t.ref}"
  ids=[ws.cell(r,1).value for r in range(6,6+cap)]
  assert len(ids)==cap and len(set(ids))==cap and all(ids), f"{name}: ID sequence invalid"
  assert ids[0] and ids[-1], f"{name}: ID boundary missing"
 assert len(wb["Dashboard"]._charts)==2, "Dashboard must contain two charts"
 assert len(wb["Leads"].data_validations.dataValidation)>=3, "Lead dropdown/date validations missing"
 assert len(wb["Follow-ups & Tasks"].data_validations.dataValidation)>=4, "Task validations missing"
 assert len(wb["Contacts"].data_validations.dataValidation)>=1, "Contact validations missing"
 assert wb["Deals & Pipeline"]["I6"].value.startswith("="), "Stage probability formula missing"
 assert wb["Deals & Pipeline"]["K6"].value.startswith("="), "Weighted forecast formula missing"
 assert wb["Leads"]["P6"].value.startswith("="), "Last contact formula missing"
 assert wb["Customers"]["P6"].value.startswith("="), "Next follow-up formula missing"
 assert "SUMPRODUCT(MIN(IF(" in wb["Leads"]["Q6"].value, "Lead next follow-up formula must avoid unsupported MINIFS"
 assert "SUMPRODUCT(MIN(IF(" in wb["Customers"]["P6"].value, "Customer next follow-up formula must avoid unsupported MINIFS"
 assert wb["Sales Targets"]["J6"].value.startswith("="), "Sales target calculation missing"
 assert wb["Import & Validation"]["I6"].value.startswith("="), "Import validation formula missing"
 assert "lstCustomerIDs" in wb.defined_names, "Customer ID named range missing"
 assert "lstLeadIDs" in wb.defined_names, "Lead ID named range missing"
 assert len(wb["Activities"].data_validations.dataValidation)>=5, "Activity relationship dropdowns missing"
 assert wb["Dashboard"]["A5"].value.startswith("=COUNTIFS(Leads!$C$6"), "Dashboard lead count must count entered records, not reserved IDs"
 assert "Closed Won" in wb["Deals & Pipeline"]["K6"].value, "Weighted forecast must exclude won/lost deals"
 assert wb["Reports"]["B15"].value=="=IFERROR(B13/(B13+B14),0)", "Win-rate formula is incorrect"
 assert wb["Sales Targets"]["B6"].value=="Q4 2026 Revenue Target", "Sample target period is inconsistent"
 assert len([x for x in wb["Leads"].iter_rows(min_row=6,max_row=9,min_col=1,max_col=1) if x[0].value])==4
 assert wb["Follow-ups & Tasks"]["A9"].value=="TASK-0004", "Fourth sample task missing"
 for ws in wb.worksheets:
  assert ws.sheet_view.showGridLines is False, f"{ws.title}: gridlines visible"
  for row in ws.iter_rows():
   for cell in row:
    if isinstance(cell.value,str) and cell.value.startswith("="):
     assert not cell.value.startswith("= ="), f"{ws.title}!{cell.coordinate}: malformed formula"
 wb.close()
 print("PASS: 12 worksheets, 7 registers, 2 dashboard charts, fixed IDs, validations, formulas and sample records.")
if __name__=="__main__": main()

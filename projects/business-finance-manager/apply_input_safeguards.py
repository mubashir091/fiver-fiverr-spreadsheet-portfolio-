from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, CellIsRule
BASE=Path(__file__).resolve().parent
BOOK=BASE/"output"/"business_finance_manager.xlsx"
if not BOOK.exists(): raise FileNotFoundError("Run generate.py before applying workbook safeguards.")
wb=load_workbook(BOOK)
ws=wb["Inventory"]
ws["K4"]="Validation Status"
for r in range(5,208):
    if r==5:
        prior_qty="0"; prior_avg="0"
    else:
        prior_qty='(SUMIFS($E$5:INDEX($E:$E,ROW()-1),$B$5:INDEX($B:$B,ROW()-1),B'+str(r)+',$D$5:INDEX($D:$D,ROW()-1),"Purchase")-SUMIFS($E$5:INDEX($E:$E,ROW()-1),$B$5:INDEX($B:$B,ROW()-1),B'+str(r)+',$D$5:INDEX($D:$D,ROW()-1),"Sale"))'
        prior_avg='IFERROR(LOOKUP(2,1/($B$5:INDEX($B:$B,ROW()-1)=B'+str(r)+'),$J$5:INDEX($J:$J,ROW()-1)),0)'
    order_check='COUNTIFS($B$5:B'+str(r-1)+',B'+str(r)+',$A$5:A'+str(r-1)+',">"&A'+str(r)+')>0' if r>5 else 'FALSE'
    ws.cell(r,11,'=IF(B'+str(r)+'="","",IF(NOT(ISNUMBER(A'+str(r)+')),"INVALID DATE",IF(OR(NOT(ISNUMBER(E'+str(r)+')),E'+str(r)+'<=0),"INVALID QTY",IF(AND(D'+str(r)+'="Purchase",OR(NOT(ISNUMBER(F'+str(r)+')),F'+str(r)+'<0)),"INVALID COST",IF(NOT(OR(D'+str(r)+'="Purchase",D'+str(r)+'="Sale")),"INVALID MOVEMENT",IF('+order_check+',"OUT OF ORDER",IF(AND(D'+str(r)+'="Sale",E'+str(r)+'>'+prior_qty+'),"OVERSOLD","OK")))))))')
    # A purchase first clears any negative-stock deficit; only the excess is valued.
    ws.cell(r,7,'=IF(AND(B'+str(r)+'<>"",D'+str(r)+'="Purchase"),E'+str(r)+'*F'+str(r)+',0)')
    ws.cell(r,8,'=IF(AND(B'+str(r)+'<>"",D'+str(r)+'="Sale",E'+str(r)+'<='+prior_qty+'),E'+str(r)+'*'+prior_avg+',0)')
    ws.cell(r,10,'=IF(B'+str(r)+'="","",IF(I'+str(r)+'<=0,0,IF(D'+str(r)+'="Purchase",IF('+prior_qty+'<0,F'+str(r)+',(('+prior_qty+')*('+prior_avg+')+G'+str(r)+')/I'+str(r)+'),'+prior_avg+')))')
    ws.cell(r,11).alignment=Alignment(horizontal="center")
ws["K4"].font=Font(bold=True,color="FFFFFF"); ws["K4"].fill=PatternFill("solid",fgColor="4472C4")
ws.column_dimensions["K"].width=22
ws.conditional_formatting.add("K5:K207",FormulaRule(formula=['AND($K5<>"",$K5<>"OK")'],fill=PatternFill("solid",fgColor="FCE4D6")))
ws.conditional_formatting.add("I5:I207",CellIsRule(operator="lessThan",formula=["0"],fill=PatternFill("solid",fgColor="F4CCCC")))
ws.tables["InventoryTable"].ref="A4:K207"
inventory_date=DataValidation(type="date",operator="between",formula1="DATE(2000,1,1)",formula2="DATE(2100,12,31)",allow_blank=True)
ws.add_data_validation(inventory_date); inventory_date.add("A5:A207")
for name in ("Receivables","Payables"):
    sh=wb[name]
    original=DataValidation(type="decimal",operator="greaterThan",formula1="0",allow_blank=True)
    sh.add_data_validation(original); original.add("F3:F204")
    # Use ONE combined rule for paid amount to avoid overlapping validations.
    paid=DataValidation(type="custom",formula1='=OR(G3="",AND(ISNUMBER(G3),G3>=0,G3<=F3))',allow_blank=True)
    sh.add_data_validation(paid); paid.add("G3:G204")
    sh.conditional_formatting.add("G3:G204",FormulaRule(formula=['AND($A3<>"",$G3>$F3)'],fill=PatternFill("solid",fgColor="FCE4D6")))
tx=wb["Transactions"]
dv=DataValidation(type="date",operator="between",formula1="DATE(2000,1,1)",formula2="DATE(2100,12,31)",allow_blank=True)
amt=DataValidation(type="decimal",operator="greaterThan",formula1="0",allow_blank=True)
tx.add_data_validation(dv); dv.add("A3:A1004")
tx.add_data_validation(amt); amt.add("E3:E1004")
dash=wb["Dashboard"]
sd=DataValidation(type="custom",formula1="=AND(ISNUMBER(B4),B4<=D4)",allow_blank=False)
ed=DataValidation(type="custom",formula1="=AND(ISNUMBER(D4),D4>=B4)",allow_blank=False)
dash.add_data_validation(sd); sd.add("B4")
dash.add_data_validation(ed); ed.add("D4")
wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode="auto"
wb.save(BOOK)
print("Applied inventory warnings, AR/AP overpayment controls, transaction date/amount validation and dashboard date-range validation.")

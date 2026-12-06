from pathlib import Path
from datetime import date, datetime
from collections import defaultdict
from openpyxl import load_workbook
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle

BASE=Path(__file__).resolve().parent
BOOK=BASE/"output"/"business_finance_manager.xlsx"
PDF=BASE/"output"/"business_finance_report.pdf"
if not BOOK.exists():
    raise FileNotFoundError(f"Workbook not found: {BOOK}. Run generate.py first.")

wb=load_workbook(BOOK,data_only=False)
settings=wb["Settings"]
year=int(settings["B3"].value or date.today().year)
currency=str(settings["B4"].value or "USD")
money=lambda n:f"{currency} {n:,.2f}"

income=expenses=0.0
monthly=defaultdict(lambda:[0.0,0.0])
for row in wb["Transactions"].iter_rows(min_row=3,max_row=1004,values_only=True):
    dt,kind,category,description,amount,*rest=row
    if isinstance(dt,(date,datetime)) and isinstance(amount,(int,float)):
        if kind=="Income":
            income+=amount
            monthly[dt.month][0]+=amount
        elif kind=="Expense":
            expenses+=amount
            monthly[dt.month][1]+=amount

def outstanding(sheet):
    total=0.0
    for row in wb[sheet].iter_rows(min_row=3,max_row=204,values_only=True):
        original,paid=row[5],row[6]
        if isinstance(original,(int,float)):
            total+=max(0,original-(paid if isinstance(paid,(int,float)) else 0))
    return total

ar=outstanding("Receivables")
ap=outstanding("Payables")
gross=deductions=0.0
for row in wb["Payroll"].iter_rows(min_row=3,max_row=204,values_only=True):
    g,rate=row[4],row[5]
    if isinstance(g,(int,float)):
        gross+=g
        deductions+=g*(rate if isinstance(rate,(int,float)) else 0)
net_pay=gross-deductions

tax_balance=0.0
for row in wb["Tax"].iter_rows(min_row=5,max_row=16,values_only=True):
    base,rate,input_tax,paid=row[1],row[2],row[4],row[6]
    if isinstance(base,(int,float)):
        output=base*(rate if isinstance(rate,(int,float)) else 0)
        tax_balance+=output-(input_tax if isinstance(input_tax,(int,float)) else 0)-(paid if isinstance(paid,(int,float)) else 0)

# Recompute weighted-average inventory value from dated movement rows.
inventory=defaultdict(lambda:{"qty":0.0,"value":0.0})
for row in wb["Inventory"].iter_rows(min_row=5,max_row=207,values_only=True):
    dt,sku,item,movement,qty,unit_cost,*rest=row
    if not sku or not isinstance(qty,(int,float)):
        continue
    state=inventory[str(sku)]
    if movement=="Purchase":
        cost=unit_cost if isinstance(unit_cost,(int,float)) else 0
        state["value"]+=qty*cost
        state["qty"]+=qty
    elif movement=="Sale":
        avg=state["value"]/state["qty"] if state["qty"] else 0
        state["value"]-=min(qty,state["qty"])*avg
        state["qty"]-=min(qty,state["qty"])
inventory_value=sum(max(0,x["value"]) for x in inventory.values())

styles=getSampleStyleSheet()
styles.add(ParagraphStyle(name="MainTitle",parent=styles["Title"],textColor=colors.HexColor("#17365D"),fontSize=19,alignment=0))
doc=SimpleDocTemplate(str(PDF),pagesize=landscape(A4),rightMargin=13*mm,leftMargin=13*mm,topMargin=13*mm,bottomMargin=13*mm)
story=[Paragraph("Business Finance Manager | Workbook Report",styles["MainTitle"]),
       Paragraph(f"Reporting year: {year} | Currency: {currency} | Rebuilt from current workbook input rows",styles["Normal"]),Spacer(1,6*mm)]
kpi=Table([["Income","Expenses","Net Result","Receivables","Payables","Payroll Net","Tax Estimate","Inventory Value"],
           [money(income),money(expenses),money(income-expenses),money(ar),money(ap),money(net_pay),money(tax_balance),money(inventory_value)]],
          colWidths=[32*mm]*8)
kpi.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#17365D")),("TEXTCOLOR",(0,0),(-1,0),colors.white),
                         ("BACKGROUND",(0,1),(-1,1),colors.HexColor("#EAF2F8")),("FONTNAME",(0,0),(-1,-1),"Helvetica-Bold"),
                         ("FONTSIZE",(0,0),(-1,-1),8),("ALIGN",(0,0),(-1,-1),"CENTER"),("GRID",(0,0),(-1,-1),0.4,colors.grey),("PADDING",(0,0),(-1,-1),7)]))
story += [kpi,Spacer(1,6*mm),Paragraph("Monthly Income & Expenses",styles["Heading2"])]
rows=[["Month","Income","Expenses","Net Result"]]
for m in range(1,13):
    inc,exp=monthly[m]
    rows.append([date(year,m,1).strftime("%b"),money(inc),money(exp),money(inc-exp)])
t=Table(rows,repeatRows=1,colWidths=[35*mm,55*mm,55*mm,55*mm])
t.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#4472C4")),("TEXTCOLOR",(0,0),(-1,0),colors.white),
                       ("GRID",(0,0),(-1,-1),0.4,colors.grey),("ALIGN",(1,1),(-1,-1),"RIGHT"),
                       ("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white,colors.HexColor("#F2F4F7")]),("PADDING",(0,0),(-1,-1),5)]))
story += [t,Spacer(1,5*mm),Paragraph("Report note",styles["Heading2"]),
          Paragraph("This report reads the latest editable input rows in the workbook and recalculates summary totals in Python. It does not read cached Excel formula results. Tax and payroll figures are illustrative estimates, not statutory calculations. Review source data and local requirements before relying on the report.",styles["Normal"])]
doc.build(story)
print(f"Updated report: {PDF}")
print(f"Income={income:.2f}; Expenses={expenses:.2f}; AR={ar:.2f}; AP={ap:.2f}")

from pathlib import Path
from datetime import date
from xml.sax.saxutils import escape
from openpyxl import load_workbook
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from finance_logic import normalize_report_date, summarize_transactions, summarize_inventory_cogs, value_inventory, validate_currency_code, validate_inventory, validate_transaction_rows, validate_payment_rows, calculate_tax_balance
BASE=Path(__file__).resolve().parent
BOOK=BASE/"output"/"business_finance_manager.xlsx"; PDF=BASE/"output"/"business_finance_report.pdf"
if not BOOK.exists(): raise FileNotFoundError(f"Workbook not found: {BOOK}. Run generate.py first.")
wb=load_workbook(BOOK,data_only=False); year=int(wb["Settings"]["B3"].value or date.today().year); currency=validate_currency_code(wb["Settings"]["B4"].value or "USD")
business_name=str(wb["Settings"]["B7"].value or "Business")
start_date=normalize_report_date(wb["Dashboard"]["B4"].value or date(year,1,1)); end_date=normalize_report_date(wb["Dashboard"]["D4"].value or date(year,12,31))
category=str(wb["Dashboard"]["F4"].value or "All")
sales_category=str(wb["Settings"]["G3"].value or "Sales")
inventory_category=str(wb["Settings"]["H3"].value or "Inventory")
totals,monthly=summarize_transactions(wb["Transactions"].iter_rows(min_row=3,max_row=1004,values_only=True),year,start_date,end_date,category,inventory_category)
inventory_rows=list(wb["Inventory"].iter_rows(min_row=5,max_row=207,values_only=True))
cogs_total,cogs_monthly=summarize_inventory_cogs(inventory_rows,year,start_date,end_date,category,sales_category)
business_name=escape(business_name); display_category=escape(category)
income,expenses=totals["income"],totals["expenses"]
# Payroll employer cost belongs in P&L; net pay belongs in cash flow.
payroll_net_by_month={m:0.0 for m in range(1,13)}
payroll_cost_by_month={m:0.0 for m in range(1,13)}
for row in wb["Payroll"].iter_rows(min_row=3,max_row=204,values_only=True):
 pay_date,gross_pay,deduction_rate=row[0],row[4],row[5]
 pay_day=normalize_report_date(pay_date)
 if pay_day is None or pay_day.year!=year: continue
 if start_date and pay_day<start_date or end_date and pay_day>end_date: continue
 if category not in ("All","Salaries"): continue
 if isinstance(gross_pay,(int,float)) and not isinstance(gross_pay,bool):
  rate=float(deduction_rate) if isinstance(deduction_rate,(int,float)) and not isinstance(deduction_rate,bool) else 0.0
  payroll_net_by_month[pay_day.month]+=float(gross_pay)*(1-rate)
  payroll_cost_by_month[pay_day.month]+=float(gross_pay)
for m in range(1,13):
 monthly[m][1]+=payroll_cost_by_month[m]
expenses+=sum(payroll_cost_by_month.values())
net_result=income-expenses-cogs_total
def outstanding(sheet):
 total=0.0
 for row in wb[sheet].iter_rows(min_row=3,max_row=204,values_only=True):
  ref,original,paid=row[0],row[5],row[6]
  if ref is None or not str(ref).strip(): continue
  if not isinstance(original,(int,float)) or isinstance(original,bool) or original<=0: continue
  if paid in (None,""): paid=0
  if isinstance(paid,bool) or not isinstance(paid,(int,float)) or paid<0 or paid>original: continue
  total+=float(original)-float(paid)
 return total
ar,ap=outstanding("Receivables"),outstanding("Payables")
gross=deductions=0.0
for row in wb["Payroll"].iter_rows(min_row=3,max_row=204,values_only=True):
 g,rate=row[4],row[5]
 if isinstance(g,(int,float)): gross+=g; deductions+=g*(rate if isinstance(rate,(int,float)) else 0)
net_pay=gross-deductions
# The generated Tax base is linked to monthly transaction income. Resolve that
# formula here because this PDF exporter reads formula cells, not cached results.
tax_balance=0.0
tax_rows=list(wb["Tax"].iter_rows(min_row=5,max_row=16,values_only=True))
for month_index,tax_row in enumerate(tax_rows, start=1):
 base=monthly_income=0.0
 tx_month=0.0
 for tx_row in wb["Transactions"].iter_rows(min_row=3,max_row=1004,values_only=True):
  dt,kind,cat,desc,amount,*rest=(list(tx_row)+[None]*7)[:7]
  if isinstance(dt,date) and dt.year==year and dt.month==month_index and kind=="Income" and isinstance(amount,(int,float)):
   tx_month+=float(amount)
 raw_base=tax_row[1] if len(tax_row)>1 else None
 base=float(raw_base) if isinstance(raw_base,(int,float)) and not isinstance(raw_base,bool) else tx_month
 raw_rate=tax_row[2] if len(tax_row)>2 else None
 rate=float(raw_rate) if isinstance(raw_rate,(int,float)) and not isinstance(raw_rate,bool) else float(wb["Settings"]["B5"].value or 0)
 input_tax=tax_row[4] if len(tax_row)>4 and isinstance(tax_row[4],(int,float)) else 0
 paid=tax_row[6] if len(tax_row)>6 and isinstance(tax_row[6],(int,float)) else 0
 if 0<=rate<=1 and input_tax>=0 and paid>=0:
  tax_balance+=base*rate-input_tax-paid
inventory_issues=validate_inventory(inventory_rows)
inventory=value_inventory(inventory_rows); inventory_value=sum(x["value"] for x in inventory.values())
inventory_value_display = f"{currency} {inventory_value:,.2f}" if not inventory_issues else "REVIEW INPUTS"
net_result_display = f"{currency} {net_result:,.2f}" if not inventory_issues else "REVIEW INPUTS"
transaction_issues=validate_transaction_rows(wb["Transactions"].iter_rows(min_row=3,max_row=1004,values_only=True))
payment_issues=validate_payment_rows(wb["Receivables"].iter_rows(min_row=3,max_row=204,values_only=True),"invoice")+validate_payment_rows(wb["Payables"].iter_rows(min_row=3,max_row=204,values_only=True),"bill")
validation_issues=[("Inventory",x) for x in inventory_issues]+[("Transactions",x) for x in transaction_issues]+[("Receivables/Payables",x) for x in payment_issues]
styles=getSampleStyleSheet(); styles.add(ParagraphStyle(name="MainTitle",parent=styles["Title"],textColor=colors.HexColor("#17365D"),fontSize=19,alignment=0))
doc=SimpleDocTemplate(str(PDF),pagesize=landscape(A4),rightMargin=13*mm,leftMargin=13*mm,topMargin=13*mm,bottomMargin=13*mm); money=lambda n:f"{currency} {n:,.2f}"
story=[Paragraph(f"{business_name} | Finance Report",styles["MainTitle"]),Paragraph(f"Reporting year: {year} | Currency: {escape(currency)} | Period: {start_date:%d %b %Y} to {end_date:%d %b %Y} | Category: {display_category}",styles["Normal"]),Spacer(1,6*mm)]
k=Table([["Income","Operating Expenses","Inventory COGS","Net Profit","Receivables","Payables","Payroll Net","Tax Estimate","Inventory Value"],[money(income),money(expenses),money(cogs_total),net_result_display,money(ar),money(ap),money(net_pay),money(tax_balance),inventory_value_display]],colWidths=[28*mm]*9)
k.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#17365D")),("TEXTCOLOR",(0,0),(-1,0),colors.white),("BACKGROUND",(0,1),(-1,1),colors.HexColor("#EAF2F8")),("FONTNAME",(0,0),(-1,-1),"Helvetica-Bold"),("FONTSIZE",(0,0),(-1,-1),8),("ALIGN",(0,0),(-1,-1),"CENTER"),("GRID",(0,0),(-1,-1),0.4,colors.grey),("PADDING",(0,0),(-1,-1),7)]))
story += [k,Spacer(1,4*mm),Paragraph(f"Income and operating expenses use the selected Dashboard date range and category. The P&L is a management summary calculated from Transactions, Payroll and Inventory; it is not generated from the Journal. Keep the manually maintained Journal updated and reconcile it to the operational registers. Inventory COGS uses the same date range and is included for All or the configured COGS Sales Category ({escape(sales_category)}); other category-only results are shown before COGS because inventory rows do not contain transaction categories. Inventory purchase transactions categorized as {escape(inventory_category)} are excluded from operating expenses to prevent double-counting. Receivables, payables, payroll, tax and inventory value KPIs are workbook-wide totals.",styles["Normal"]),Spacer(1,4*mm),Paragraph("Monthly Income, Operating Expenses & COGS",styles["Heading2"])]
rows=[["Month","Income","Operating Expenses","Inventory COGS","Net Profit"]]
for m in range(1,13):
 inc,exp=monthly[m]; cogs=cogs_monthly[m]
 rows.append([date(year,m,1).strftime("%b"),money(inc),money(exp),money(cogs),"REVIEW INPUTS" if inventory_issues else money(inc-exp-cogs)])
t=Table(rows,repeatRows=1,colWidths=[30*mm,48*mm,48*mm,48*mm,48*mm]); t.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#4472C4")),("TEXTCOLOR",(0,0),(-1,0),colors.white),("GRID",(0,0),(-1,-1),0.4,colors.grey),("ALIGN",(1,1),(-1,-1),"RIGHT"),("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white,colors.HexColor("#F2F4F7")]),("PADDING",(0,0),(-1,-1),5)]))
story += [t,Spacer(1,5*mm),Paragraph(f"The monthly table includes payroll employer cost in operating expenses and shows Inventory COGS separately. Payroll net pay is treated as cash outflow in the workbook Cash Flow sheet. Inventory purchase cash transactions should use the configured Inventory Purchase Category ({escape(inventory_category)}); the cost is recognized in profit when units are sold. The Tax base defaults to transaction income and must be reviewed for local treatment. Payroll and tax values are illustrative estimates. This is a management report, not a statutory filing.",styles["Normal"])]
if validation_issues:
    story += [Spacer(1,5*mm),Paragraph("DATA VALIDATION WARNINGS — REVIEW BEFORE USING THIS REPORT",styles["Heading2"])]
    warning_rows=[["Area","Row","Issue"]]
    for area,issue in validation_issues[:35]:
        warning_rows.append([area,str(issue.get("row","")),escape(str(issue.get("issue","")))])
    warning_table=Table(warning_rows,repeatRows=1,colWidths=[45*mm,18*mm,180*mm])
    warning_table.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#C00000")),("TEXTCOLOR",(0,0),(-1,0),colors.white),("GRID",(0,0),(-1,-1),0.4,colors.grey),("FONTSIZE",(0,0),(-1,-1),8),("VALIGN",(0,0),(-1,-1),"TOP"),("PADDING",(0,0),(-1,-1),5)]))
    story += [warning_table,Spacer(1,3*mm),Paragraph(f"{len(validation_issues)} issue(s) detected. Only the first 35 are listed here. Correct the source workbook and regenerate this report.",styles["Normal"])]
else:
    story += [Spacer(1,5*mm),Paragraph("Data checks: no issues detected in the inspected transaction, invoice, bill and inventory input rows.",styles["Normal"])]
doc.build(story); print(f"Updated report: {PDF}"); print(f"Reporting year={year}; Income={income:.2f}; Expenses={expenses:.2f}; Inventory={inventory_value:.2f}; Validation issues={len(validation_issues)}")

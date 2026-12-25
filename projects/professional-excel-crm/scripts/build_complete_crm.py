"""Generate the integrated, macro-free small-business CRM workbook."""
from pathlib import Path
from datetime import date
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, DoughnutChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment

ROOT=Path(__file__).resolve().parents[1]
OUT=ROOT/"output"
TARGET=OUT/"Professional_Small_Business_CRM.xlsx"
NAVY="17365D"; BLUE="2F75B5"; TEAL="168C8C"; PALE="EAF2F8"
INPUT="FFF2CC"; CALC="DDEBF7"; GREY="E7E6E6"; WHITE="FFFFFF"
GREEN="E2F0D9"; RED="FCE4D6"; DARK="243447"
SHEETS=["Dashboard","Leads","Customers","Contacts","Deals & Pipeline","Activities","Follow-ups & Tasks","Reports","Sales Targets","Import & Validation","Settings","Instructions"]
CAP={"Leads":300,"Customers":300,"Contacts":500,"Deals & Pipeline":500,"Activities":1000,"Follow-ups & Tasks":500,"Sales Targets":100}
PREFIX={"Leads":"LEAD","Customers":"CUST","Contacts":"CONT","Deals & Pipeline":"DEAL","Activities":"ACT","Follow-ups & Tasks":"TASK","Sales Targets":"TGT"}
HEADERS={
"Leads":["Lead ID","Date Added","First Name","Last Name","Job Title","Company","Email","Phone","Website","Lead Source","Lead Owner","Status","Priority","Estimated Value","Qualification Notes","Last Contact Date","Next Follow-up Date","Customer ID","Conversion Date","Lost Reason","Last Updated Date"],
"Customers":["Customer ID","Date Added","Origin Lead ID","First Name","Last Name","Job Title","Company","Customer Type","Email","Phone","Website","Customer Since","Customer Status","Customer Owner","Last Contact Date","Next Follow-up Date","Customer Notes","Last Updated Date"],
"Contacts":["Contact ID","Customer ID","First Name","Last Name","Job Title","Email","Phone","Website"],
"Deals & Pipeline":["Deal ID","Deal Name","Deal Description","Lead ID","Customer ID","Date Created","Deal Owner","Deal Stage","Stage Probability","Deal Value","Weighted Forecast Value","Expected Close Date","Actual Close Date","Lost Reason","Next Step","Last Updated Date"],
"Activities":["Activity ID","Activity Date","Activity Time","Activity Type","Subject","Activity Details","Activity Status","Direction","Outcome","Lead ID","Customer ID","Deal ID","Task ID","Contact ID","Activity Owner","Duration (Minutes)","Created Date","Last Updated Date"],
"Follow-ups & Tasks":["Task ID","Task Title","Task Details","Task Type","Task Status","Priority","Created Date","Due Date","Due Time","Assigned To","Lead ID","Customer ID","Deal ID","Completion Activity ID","Last Completed Date","Completion Notes","Reminder Date","Last Updated Date"],
"Sales Targets":["Target ID","Target Name","Target Owner","Target Scope","Period Type","Period Start Date","Period End Date","Sales Target","Won Deals Target","Actual Won Sales","Actual Won Deals","Sales Achievement %","Remaining Sales Target","Remaining Deals Target","Target Status","Last Updated Date"]}
OPTIONS={
"Lead Source":["Website","Referral","LinkedIn","Social Media","Cold Outreach","Event","Other"],
"Lead Owner":["Unassigned","Alex Morgan","Mina Shah","Omar Khan"],
"Status":["New","Contacted","Qualified","Proposal","Converted","Lost"],
"Priority":["High","Medium","Low"],
"Customer Type":["Business","Individual"],"Customer Status":["Active","Inactive","On Hold"],
"Customer Owner":["Unassigned","Alex Morgan","Mina Shah","Omar Khan"],
"Deal Owner":["Unassigned","Alex Morgan","Mina Shah","Omar Khan"],
"Deal Stage":["Discovery","Qualified","Proposal","Negotiation","Closed Won","Closed Lost"],
"Activity Type":["Call","Email","Meeting","Demo","Proposal Sent","Customer Visit","Message","Note","Other"],
"Activity Status":["Completed","Planned","Cancelled"],"Direction":["Inbound","Outbound","Internal","Not Applicable"],
"Outcome":["Connected","No Answer","Meeting Booked","Follow-up Required","Other"],
"Task Type":["Follow-up","Call","Email","Meeting Preparation","Send Proposal","Internal Action","Other"],
"Task Status":["To Do","In Progress","Waiting","Completed","Cancelled"],
"Assigned To":["Unassigned","Alex Morgan","Mina Shah","Omar Khan"],
"Target Scope":["Individual","Team"],"Period Type":["Monthly","Quarterly","Annual","Custom"]}
STAGES={"Discovery":.1,"Qualified":.25,"Proposal":.5,"Negotiation":.75,"Closed Won":1,"Closed Lost":0}
DATE_FIELDS={"Date Added","Last Contact Date","Next Follow-up Date","Conversion Date","Last Updated Date","Customer Since","Date Created","Expected Close Date","Actual Close Date","Activity Date","Created Date","Due Date","Last Completed Date","Reminder Date","Period Start Date","Period End Date"}
def solid(c): return PatternFill("solid",fgColor=c)
def title(ws,name,sub,n):
 ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=n); c=ws.cell(1,1,name); c.font=Font(name="Aptos Display",size=18,bold=True,color=WHITE); c.fill=solid(NAVY); ws.row_dimensions[1].height=34
 ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=n); c=ws.cell(2,1,sub); c.font=Font(size=9,italic=True,color=DARK); c.alignment=Alignment(wrap_text=True,vertical="center"); ws.row_dimensions[2].height=29
 ws.sheet_view.showGridLines=False; ws.sheet_view.zoomScale=80; ws.sheet_properties.pageSetUpPr.fitToPage=True; ws.page_setup.orientation="landscape"; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0
def table(ws,name,headers,rows,capacity):
 for j,h in enumerate(headers,1):
  c=ws.cell(5,j,h); c.font=Font(bold=True,color=WHITE,size=9); c.fill=solid(BLUE); c.alignment=Alignment(wrap_text=True,vertical="center")
 ws.row_dimensions[5].height=34; first=6
 for i in range(capacity):
  vals=rows[i] if i<len(rows) else []
  for j,h in enumerate(headers,1):
   v=vals[j-1] if j<=len(vals) else None
   c=ws.cell(first+i,j,v); c.font=Font(name="Aptos",size=9,color=DARK); c.fill=solid(CALC if h in ("Stage Probability","Weighted Forecast Value","Last Contact Date","Next Follow-up Date","Actual Won Sales","Actual Won Deals","Sales Achievement %","Remaining Sales Target","Remaining Deals Target","Target Status") else GREY if h.endswith("ID") or h in ("Created Date","Last Updated Date","Last Completed Date") else INPUT)
   c.alignment=Alignment(vertical="top",wrap_text=h in ("Qualification Notes","Customer Notes","Deal Description","Activity Details","Task Details","Completion Notes","Next Step"))
   if h in DATE_FIELDS: c.number_format="dd-mmm-yyyy"
   if h in ("Estimated Value","Deal Value","Weighted Forecast Value","Sales Target","Actual Won Sales","Remaining Sales Target"): c.number_format='#,##0.00;[Red](#,##0.00);-'
   if h in ("Stage Probability","Sales Achievement %"): c.number_format="0%"
   if h in ("Activity Time","Due Time"): c.number_format="hh:mm"
   if h.endswith("ID"): c.number_format="@"
  ws.row_dimensions[first+i].height=24
 last=first+capacity-1; end=get_column_letter(len(headers))
 t=Table(displayName=name,ref=f"A5:{end}{last}"); t.tableStyleInfo=TableStyleInfo(name="TableStyleMedium2",showRowStripes=True,showColumnStripes=False); ws.add_table(t); ws.freeze_panes="A6"
 for j,h in enumerate(headers,1):
  w= min(32,max(13,len(h)+3))
  if h in ("Qualification Notes","Customer Notes","Deal Description","Activity Details","Task Details","Completion Notes","Next Step"): w=30
  if h in ("Email","Website"): w=25
  ws.column_dimensions[get_column_letter(j)].width=w
 return first,last
def validation(ws,header,opts,first,last):
 j=HEADERS[ws.title].index(header)+1; col=get_column_letter(j)
 dv=DataValidation(type="list",formula1="=lst"+header.replace(" ",""),allow_blank=True); dv.showErrorMessage=True; dv.errorTitle="Invalid choice"; dv.error="Choose a value from Settings."; ws.add_data_validation(dv); dv.add(f"{col}{first}:{col}{last}")
def build_settings(wb):
 ws=wb["Settings"]; title(ws,"CRM SETTINGS","Edit option lists before using new values. Keep existing labels consistent with records already entered.",8)
 ws["A4"]="BUSINESS SETTINGS"; ws["A4"].font=Font(bold=True,color=TEAL,size=12)
 for r,(k,v) in enumerate([("Business Name","Your Business"),("Reporting Currency Code","USD"),("Currency Symbol","$"),("Date Format","dd-mmm-yyyy"),("Default Report Period","Current Quarter")],5):
  ws.cell(r,1,k).font=Font(bold=True); ws.cell(r,2,v).fill=solid(INPUT)
 ws["D4"]="WORKFLOW OPTIONS"; ws["D4"].font=Font(bold=True,color=TEAL,size=12)
 ws["D5"]="Option Group"; ws["E5"]="Allowed Values"
 for c in ("D5","E5"): ws[c].font=Font(bold=True,color=WHITE); ws[c].fill=solid(BLUE)
 row=6
 for k,v in OPTIONS.items():
  ws.cell(row,4,k); ws.cell(row,5,", ".join(v)).fill=solid(INPUT); row+=1
 from openpyxl.workbook.defined_name import DefinedName
 for idx,(k,values) in enumerate(OPTIONS.items()):
  col=7+idx; letter=get_column_letter(col); ws.cell(5,col,k).font=Font(bold=True,color=WHITE); ws.cell(5,col).fill=solid(TEAL)
  for offset in range(20): ws.cell(6+offset,col,values[offset] if offset<len(values) else None)
  wb.defined_names.add(DefinedName("lst"+k.replace(" ",""),attr_text="'Settings'!$"+letter+"$6:$"+letter+"$25"))
 ws["A39"]="Deal Stage"; ws["B39"]="Probability"
 for c in ("A39","B39"): ws[c].font=Font(bold=True,color=WHITE); ws[c].fill=solid(BLUE)
 for r,(s,p) in enumerate(STAGES.items(),40): ws.cell(r,1,s); ws.cell(r,2,p).number_format="0%"
 for c,w in {"A":27,"B":28,"D":22,"E":72}.items(): ws.column_dimensions[c].width=w
 ws.freeze_panes="A5"
def build_dashboard(wb):
 ws=wb["Dashboard"]; title(ws,"SALES & CUSTOMER OVERVIEW","Live summaries update from the registers. Add or update records to refresh the dashboard.",12)
 cards=[("TOTAL LEADS",'=COUNTIFS(Leads!$C$6:$C$305,"<>")+COUNTIFS(Leads!$C$6:$C$305,"",Leads!$D$6:$D$305,"<>")+COUNTIFS(Leads!$C$6:$C$305,"",Leads!$D$6:$D$305,"",Leads!$F$6:$F$305,"<>")'),("QUALIFIED LEADS",'=COUNTIF(Leads!$L$6:$L$305,"Qualified")'),("ACTIVE CUSTOMERS",'=COUNTIF(Customers!$M$6:$M$305,"Active")'),("OPEN DEALS",'=COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"<>Closed Won",\'Deals & Pipeline\'!$H$6:$H$505,"<>Closed Lost",\'Deals & Pipeline\'!$B$6:$B$505,"<>")'),("OPEN PIPELINE",'=SUMIFS(\'Deals & Pipeline\'!$J$6:$J$505,\'Deals & Pipeline\'!$H$6:$H$505,"<>Closed Won",\'Deals & Pipeline\'!$H$6:$H$505,"<>Closed Lost")'),("WEIGHTED FORECAST",'=SUM(\'Deals & Pipeline\'!$K$6:$K$505)'),("WON REVENUE",'=SUMIFS(\'Deals & Pipeline\'!$J$6:$J$505,\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won")'),("OVERDUE TASKS",'=COUNTIFS(\'Follow-ups & Tasks\'!$B$6:$B$505,"<>",\'Follow-ups & Tasks\'!$H$6:$H$505,"<>",\'Follow-ups & Tasks\'!$H$6:$H$505,"<"&TODAY(),\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Completed",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Cancelled")')]
 positions=[("A4","A5"),("D4","D5"),("G4","G5"),("J4","J5"),("A8","A9"),("D8","D9"),("G8","G9"),("J8","J9")]
 for (label,formula),(a,b) in zip(cards,positions):
  ws[a]=label; ws[a].font=Font(bold=True,color=WHITE,size=9); ws[a].fill=solid(TEAL); ws.merge_cells(start_row=ws[a].row,start_column=ws[a].column,end_row=ws[a].row,end_column=ws[a].column+1)
  ws[b]=formula; ws[b].font=Font(bold=True,color=NAVY,size=17); ws[b].fill=solid(PALE); ws[b].number_format='#,##0.00;[Red](#,##0.00);-' if label in ('OPEN PIPELINE','WEIGHTED FORECAST','WON REVENUE') else '#,##0;[Red](#,##0);-'; ws.merge_cells(start_row=ws[b].row,start_column=ws[b].column,end_row=ws[b].row,end_column=ws[b].column+1)
 ws["A13"]="PIPELINE BY STAGE"; ws["A13"].font=Font(bold=True,color=TEAL,size=12)
 for c,v in zip(("A14","B14","C14"),("Stage","Deal Count","Deal Value")): ws[c]=v; ws[c].font=Font(bold=True,color=WHITE); ws[c].fill=solid(BLUE)
 for r,s in enumerate(STAGES,15):
  ws.cell(r,1,s); ws.cell(r,2,f'=COUNTIF(\'Deals & Pipeline\'!$H$6:$H$505,A{r})'); ws.cell(r,3,f'=SUMIF(\'Deals & Pipeline\'!$H$6:$H$505,A{r},\'Deals & Pipeline\'!$J$6:$J$505)')
 chart=BarChart(); chart.type="bar"; chart.style=10; chart.title="Deal value by stage"; chart.add_data(Reference(ws,min_col=3,min_row=14,max_row=20),titles_from_data=True); chart.set_categories(Reference(ws,min_col=1,min_row=15,max_row=20)); chart.height=7; chart.width=14; ws.add_chart(chart,"E13")
 ws["A23"]="LEAD STATUS"; ws["A23"].font=Font(bold=True,color=TEAL,size=12)
 for c,v in zip(("A24","B24"),("Status","Count")): ws[c]=v; ws[c].font=Font(bold=True,color=WHITE); ws[c].fill=solid(BLUE)
 for r,s in enumerate(OPTIONS["Status"],25): ws.cell(r,1,s); ws.cell(r,2,f'=COUNTIF(Leads!$L$6:$L$305,A{r})')
 d=DoughnutChart(); d.title="Lead status mix"; d.style=10; d.add_data(Reference(ws,min_col=2,min_row=24,max_row=30),titles_from_data=True); d.set_categories(Reference(ws,min_col=1,min_row=25,max_row=30)); d.height=7; d.width=11; d.dataLabels=DataLabelList(); d.dataLabels.showPercent=True; ws.add_chart(d,"J13")
 for c in range(1,13): ws.column_dimensions[get_column_letter(c)].width=15
def build_reports(wb):
 ws=wb["Reports"]; title(ws,"MANAGEMENT REPORTS","Formula-driven lead, sales, activity and task summaries.",6)
 blocks=[("LEAD SUMMARY",[("Total Leads",'=COUNTIFS(Leads!$C$6:$C$305,"<>")+COUNTIFS(Leads!$C$6:$C$305,"",Leads!$D$6:$D$305,"<>")+COUNTIFS(Leads!$C$6:$C$305,"",Leads!$D$6:$D$305,"",Leads!$F$6:$F$305,"<>")'),("Qualified Leads",'=COUNTIF(Leads!$L$6:$L$305,"Qualified")'),("Converted Leads",'=COUNTIF(Leads!$L$6:$L$305,"Converted")'),("Lost Leads",'=COUNTIF(Leads!$L$6:$L$305,"Lost")')]),("DEAL SUMMARY",[("Total Deals",'=COUNTIF(\'Deals & Pipeline\'!$B$6:$B$505,"<>")'),("Won Deals",'=COUNTIF(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won")'),("Lost Deals",'=COUNTIF(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Lost")'),("Win Rate",'=IFERROR(B13/(B13+B14),0)')]),("ACTIVITY & TASK SUMMARY",[("Completed Activities",'=COUNTIF(Activities!$G$6:$G$1005,"Completed")'),("Open Tasks",'=COUNTIFS(\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Completed",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Cancelled",\'Follow-ups & Tasks\'!$B$6:$B$505,"<>")'),("Overdue Tasks",'=COUNTIFS(\'Follow-ups & Tasks\'!$B$6:$B$505,"<>",\'Follow-ups & Tasks\'!$H$6:$H$505,"<>",\'Follow-ups & Tasks\'!$H$6:$H$505,"<"&TODAY(),\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Completed",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Cancelled")'),("Task Completion",'=IFERROR(COUNTIF(\'Follow-ups & Tasks\'!$E$6:$E$505,"Completed")/COUNTIF(\'Follow-ups & Tasks\'!$B$6:$B$505,"<>"),0)')])]
 row=4
 for section,items in blocks:
  ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=4); ws.cell(row,1,section).font=Font(bold=True,color=WHITE); ws.cell(row,1).fill=solid(TEAL); row+=1
  for label,formula in items: ws.cell(row,1,label).font=Font(bold=True); ws.cell(row,2,formula).fill=solid(CALC); row+=1
  row+=2
 ws.column_dimensions["A"].width=28; ws.column_dimensions["B"].width=22
def build_import(wb):
 ws=wb["Import & Validation"]; title(ws,"IMPORT & VALIDATION STAGING","Paste external rows here first. Review checks, then manually copy accepted data into the appropriate register. No automatic import or record saving.",12)
 headers=["Import Batch","Entity Type","External ID","Record Name","Email","Phone","Company","Status","Required Fields Check","Duplicate Check","Review Result","Reviewer Notes"]
 first,last=table(ws,"tblImportStaging",headers,[],100)
 for r in range(first,last+1):
  ws.cell(r,9,f'=IF(COUNTA(A{r}:H{r})=0,"",IF(OR(B{r}="",D{r}=""),"MISSING REQUIRED","READY TO REVIEW"))')
  ws.cell(r,10,f'=IF(COUNTA(A{r}:H{r})=0,"",IF(C{r}="","NO EXTERNAL ID",IF(COUNTIF($C$6:$C$105,C{r})>1,"DUPLICATE IN BATCH","CHECK REGISTER")))')
  ws.cell(r,11,f'=IF(COUNTA(A{r}:H{r})=0,"",IF(AND(I{r}="READY TO REVIEW",J{r}="CHECK REGISTER"),"REVIEW - NOT IMPORTED","FIX BEFORE IMPORT"))')
  for c in range(9,12): ws.cell(r,c).fill=solid(CALC)
 dv=DataValidation(type="list",formula1='"Lead,Customer,Contact,Deal,Activity,Task"',allow_blank=True); dv.showErrorMessage=True; ws.add_data_validation(dv); dv.add(f"B{first}:B{last}")
 ws.column_dimensions["D"].width=24; ws.column_dimensions["L"].width=32
def build_instructions(wb):
 ws=wb["Instructions"]; title(ws,"HOW TO USE YOUR CRM","A practical Excel-first CRM for lead tracking, customer records, sales pipeline, activities and follow-ups.",6)
 sections=[
 ("START HERE",["Save a working copy before entering business data.","Yellow cells are editable inputs. Grey cells are preassigned IDs or manual system fields. Blue cells are calculated.","Each row has a preassigned fixed ID. Never edit, clear or reuse it, and do not delete physical register rows. To retire a record, clear its non-ID fields and leave the ID reserved; use a status field where one exists."]),
 ("DAILY WORKFLOW",["1. Add prospects in Leads. Complete name/company, source, status, priority and date added.","2. When a prospect converts, create a Customers record, enter its Customer ID on the lead, set status to Converted and enter Conversion Date.","3. Add people in Contacts and link each contact to a Customer ID.","4. Create Deals linked to a Lead ID or Customer ID. Stage Probability and Weighted Forecast Value calculate automatically.","5. Record calls, emails and meetings in Activities. Link each to at least one Lead, Customer or Deal.","6. Create future actions in Follow-ups & Tasks. Update status, owner and due date as work progresses.","7. Review Dashboard, Reports and Sales Targets."]),
 ("IMPORTANT ID LIMITATION",["IDs are fixed preassigned values for this workbook copy. They move with their records when the full table is sorted or filtered. Never edit, clear or reuse an ID. Do not delete physical rows; when retiring a record, clear only its non-ID fields and leave the ID reserved.","ID dropdowns contain the reserved ID sequence, so confirm that a linked record has actually been entered. Duplicate-ID validation blocks ordinary typed duplicates; paste operations may bypass it, so red highlighting is the repair warning."]),
 ("DATA ENTRY RULES",["Use dropdowns for standard options. Update Settings before introducing a new choice.","Use one row per record. Do not paste over calculated columns.","Activities need at least one primary Lead, Customer or Deal link. A Task ID alone is not enough.","Created Date, Last Updated Date and Last Completed Date are manually maintained. Enter Last Completed Date when a task is completed; preserve it if reopened.","Reminder Date is a planning field only; no pop-up, email or SMS reminders are sent."]),
 ("CAPACITY & COMPATIBILITY",["Fixed capacity: Leads 300; Customers 300; Contacts 500; Deals 500; Activities 1,000; Tasks 500; Sales Targets 100.","Macro-free .xlsx designed for Microsoft Excel desktop/web. WPS is secondary and requires separate testing.","No cloud sync, multi-user permissions, background notifications or mobile app are included."]),
 ("SAMPLE DATA & PRIVACY",["All starter records are fictional. Replace them after saving a clean copy.","Keep confidential customer information private and share only with authorized people."])]
 row=4
 for section,items in sections:
  ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=6); c=ws.cell(row,1,section); c.font=Font(bold=True,color=WHITE); c.fill=solid(TEAL); row+=1
  for item in items:
   ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=6); c=ws.cell(row,1,"• "+item); c.alignment=Alignment(wrap_text=True,vertical="top"); c.font=Font(size=10,color=DARK); ws.row_dimensions[row].height=max(27,min(50,18+len(item)//85*14)); row+=1
  row+=1
 ws.column_dimensions["A"].width=30
 for c in "BCDEF": ws.column_dimensions[c].width=18
def build():
 OUT.mkdir(parents=True,exist_ok=True); wb=Workbook(); wb.remove(wb.active)
 for s in SHEETS: wb.create_sheet(s)
 wb.properties.title="Professional Small Business CRM"; wb.properties.subject="Integrated Excel-first CRM"; wb.properties.creator="Portfolio CRM Project"
 leads=[
 ["LEAD-0001",date(2026,12,1),"Ayesha","Khan","Operations Manager","Northwind Foods","ayesha@example.com","+1-555-0101","https://example.com","Website","Alex Morgan","Qualified","High",18500,"Interested in stock reporting",None,None,None,None,None,date(2026,12,1)],
 ["LEAD-0002",date(2026,12,3),"Bilal","Ahmed","Owner","Brightline Studio","bilal@example.com","+1-555-0102","","Referral","Mina Shah","Contacted","Medium",9200,"Asked for discovery call",None,None,None,None,None,date(2026,12,3)],
 ["LEAD-0003",date(2026,11,20),"Sara","Ali","Director","Cedar Health","sara@example.net","+1-555-0103","https://example.net","LinkedIn","Omar Khan","Converted","High",15000,"Converted after proposal",None,None,"CUST-0001",date(2026,12,10),None,date(2026,12,10)],
 ["LEAD-0004",date(2026,12,5),"Omar","Raza","Buyer","Summit Retail","omar@example.com","+1-555-0104","","Cold Outreach","Alex Morgan","New","Low",6400,"Needs initial outreach",None,None,None,None,None,date(2026,12,5)]]
 customers=[
 ["CUST-0001",date(2026,12,10),"LEAD-0003","Sara","Ali","Director","Cedar Health","Business","sara@example.net","+1-555-0103","https://example.net",date(2026,12,10),"Active","Omar Khan",None,None,"Converted from lead",date(2026,12,10)],
 ["CUST-0002",date(2026,12,12),"","Noor","Malik","Owner","Maple Design","Business","noor@example.org","+1-555-0105","",date(2026,12,12),"Active","Mina Shah",None,None,"Referral customer",date(2026,12,12)]]
 contacts=[["CONT-0001","CUST-0001","Sara","Ali","Director","sara@example.net","+1-555-0103","https://example.net"],["CONT-0002","CUST-0002","Noor","Malik","Owner","noor@example.org","+1-555-0105",""],["CONT-0003","CUST-0001","Hina","Khan","Coordinator","hina@example.net","+1-555-0106",""]]
 deals=[
 ["DEAL-0001","Cedar Health Reporting","Monthly reporting setup","","CUST-0001",date(2026,12,10),"Omar Khan","Proposal",None,26400,None,date(2027,1,15),None,"","Send revised scope",date(2026,12,14)],
 ["DEAL-0002","Maple Design Workbook","Custom sales tracker","","CUST-0002",date(2026,12,12),"Mina Shah","Closed Won",None,9200,None,date(2026,12,20),date(2026,12,18),"","Prepare onboarding",date(2026,12,18)],
 ["DEAL-0003","Northwind Inventory Dashboard","Inventory dashboard","LEAD-0001","",date(2026,12,5),"Alex Morgan","Negotiation",None,18500,None,date(2027,1,20),None,"","Confirm data fields",date(2026,12,15)]]
 activities=[
 ["ACT-0001",date(2026,12,12),None,"Meeting","Cedar discovery","Discussed monthly reporting needs","Completed","Inbound","Meeting Booked","","CUST-0001","DEAL-0001","","CONT-0001","Omar Khan",45,date(2026,12,12),date(2026,12,12)],
 ["ACT-0002",date(2026,12,14),None,"Email","Proposal sent","Sent first proposal version","Completed","Outbound","Follow-up Required","","CUST-0001","DEAL-0001","","CONT-0001","Omar Khan",10,date(2026,12,14),date(2026,12,14)],
 ["ACT-0003",date(2026,12,15),None,"Call","Northwind follow-up","Discussed dashboard requirements","Completed","Outbound","Connected","LEAD-0001","","DEAL-0003","","","Alex Morgan",15,date(2026,12,15),date(2026,12,15)]]
 tasks=[
 ["TASK-0001","Prepare Cedar proposal","Revise scope and timeline","Send Proposal","In Progress","High",date(2026,12,14),date(2026,12,28),None,"Omar Khan","","CUST-0001","DEAL-0001","","","",None,date(2026,12,14)],
 ["TASK-0002","Northwind follow-up","Confirm dashboard data fields","Follow-up","To Do","High",date(2026,12,15),date(2026,12,20),None,"Alex Morgan","LEAD-0001","","DEAL-0003","","","",None,date(2026,12,15)],
 ["TASK-0003","Maple onboarding","Send onboarding checklist","Internal Action","Waiting","Medium",date(2026,12,18),date(2026,12,30),None,"Mina Shah","","CUST-0002","DEAL-0002","","","",None,date(2026,12,18)],
 ["TASK-0004","Send onboarding pack","Share welcome pack","Email","Completed","Low",date(2026,12,18),date(2026,12,18),None,"Mina Shah","","CUST-0002","DEAL-0002","",date(2026,12,18),"Completed and sent","",date(2026,12,18)]]
 targets=[["TGT-0001","Q4 2026 Revenue Target","Alex Morgan","Individual","Quarterly",date(2026,10,1),date(2026,12,31),60000,3,None,None,None,None,None,None,date(2026,12,20)]]
 data={"Leads":leads,"Customers":customers,"Contacts":contacts,"Deals & Pipeline":deals,"Activities":activities,"Follow-ups & Tasks":tasks,"Sales Targets":targets}
 for sheet,rows in data.items():
  ws=wb[sheet]; hs=HEADERS[sheet]; title(ws,sheet.upper(),"One record per row. Yellow = editable; grey = fixed ID/manual system field; blue = calculated.",len(hs))
  first,last=table(ws,"tbl"+sheet.replace(" ","").replace("&","").replace("-",""),hs,rows,CAP[sheet])
  # Fill IDs as immutable static sequence; users are instructed not to edit or delete them.
  for i in range(CAP[sheet]):
   c=ws.cell(first+i,1,f"{PREFIX[sheet]}-{i+1:04d}"); c.fill=solid(GREY); c.comment=Comment("Preassigned fixed ID for this row. Do not edit, clear, or reuse. Do not delete physical rows. To retire a record, clear its non-ID fields and leave its ID reserved.","CRM")
  id_formula = "=COUNTIF($A$" + str(first) + ":$A$" + str(last) + ",A" + str(first) + ")=1"
  id_dv = DataValidation(type="custom", formula1=id_formula, allow_blank=False)
  id_dv.showErrorMessage=True; id_dv.errorStyle="stop"; id_dv.errorTitle="ID must stay unique"; id_dv.error="Keep the preassigned ID in this row. Duplicate IDs are not allowed."
  ws.add_data_validation(id_dv); id_dv.add(f"A{first}:A{last}")
  dup_formula = 'AND(A' + str(first) + '<>"",COUNTIF($A$' + str(first) + ':$A$' + str(last) + ',A' + str(first) + ')>1)'
  ws.conditional_formatting.add(f"A{first}:A{last}", FormulaRule(formula=[dup_formula], fill=solid(RED)))
  for h,opts in OPTIONS.items():
   if h in hs: validation(ws,h,opts,first,last)
  for h in hs:
   if h in DATE_FIELDS:
    col=get_column_letter(hs.index(h)+1); dv=DataValidation(type="date",operator="between",formula1="DATE(2000,1,1)",formula2="DATE(2100,12,31)",allow_blank=True); dv.showErrorMessage=True; dv.error="Enter a valid date between 2000 and 2100."; ws.add_data_validation(dv); dv.add(f"{col}{first}:{col}{last}")
  if sheet=="Deals & Pipeline":
   for r in range(first,last+1):
    ws.cell(r,9,f'=IF(H{r}="","",IFERROR(VLOOKUP(H{r},Settings!$A$40:$B$45,2,FALSE),0))')
    ws.cell(r,11,f'=IF(OR(J{r}="",I{r}="",H{r}="Closed Won",H{r}="Closed Lost"),"",J{r}*I{r})')
  if sheet=="Leads":
   for r in range(first,last+1):
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$J$6:$J$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,17,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$K$6:$K$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Customers":
   for r in range(first,last+1):
    ws.cell(r,15,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$K$6:$K$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$L$6:$L$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Sales Targets":
   for r in range(first,last+1):
    ws.cell(r,10,f'=IF(B{r}="","",SUMIFS(\'Deals & Pipeline\'!$J$6:$J$505,\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,11,f'=IF(B{r}="","",COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,12,f'=IF(OR(B{r}="",H{r}=""),"",IFERROR(J{r}/H{r},0))'); ws.cell(r,13,f'=IF(OR(B{r}="",H{r}=""),"",MAX(0,H{r}-J{r}))'); ws.cell(r,14,f'=IF(OR(B{r}="",I{r}=""),"",MAX(0,I{r}-K{r}))'); ws.cell(r,15,f'=IF(B{r}="","",IF(OR(F{r}="",G{r}=""),"Set Period",IF(OR(H{r}="",H{r}<=0),"Set Target",IF(J{r}>=H{r},"Achieved",IF(G{r}<TODAY(),"Period Ended","In Progress")))))')
  if sheet=="Follow-ups & Tasks":
   ws.conditional_formatting.add(f"H{first}:H{last}",FormulaRule(formula=[f'AND(H{first}<TODAY(),H{first}<>"",E{first}<>"Completed",E{first}<>"Cancelled")'],fill=solid(RED)))
   ws.conditional_formatting.add(f"E{first}:E{last}",FormulaRule(formula=[f'E{first}="Completed"'],fill=solid(GREEN)))

 # Relationship dropdowns use the workbook's fixed ID ranges.
 from openpyxl.workbook.defined_name import DefinedName
 id_ranges={
  "lstLeadIDs":"'Leads'!$A$6:$A$305",
  "lstCustomerIDs":"'Customers'!$A$6:$A$305",
  "lstDealIDs":"'Deals & Pipeline'!$A$6:$A$505",
  "lstActivityIDs":"'Activities'!$A$6:$A$1005",
  "lstTaskIDs":"'Follow-ups & Tasks'!$A$6:$A$505",
  "lstContactIDs":"'Contacts'!$A$6:$A$505"}
 for nm,ref in id_ranges.items(): wb.defined_names.add(DefinedName(nm,attr_text=ref))
 relationships={
  "Leads":{"R":"lstCustomerIDs"},
  "Contacts":{"B":"lstCustomerIDs"},
  "Deals & Pipeline":{"D":"lstLeadIDs","E":"lstCustomerIDs"},
  "Activities":{"J":"lstLeadIDs","K":"lstCustomerIDs","L":"lstDealIDs","M":"lstTaskIDs","N":"lstContactIDs"},
  "Follow-ups & Tasks":{"K":"lstLeadIDs","L":"lstCustomerIDs","M":"lstDealIDs","N":"lstActivityIDs"}}
 for sheet,cols in relationships.items():
  ws=wb[sheet]
  end={"Leads":305,"Contacts":505,"Deals & Pipeline":505,"Activities":1005,"Follow-ups & Tasks":505}[sheet]
  for col,nm in cols.items():
   dv=DataValidation(type="list",formula1="="+nm,allow_blank=True); dv.showErrorMessage=True; dv.errorTitle="Invalid relationship"; dv.error="Choose an ID from the related register. Confirm the ID belongs to an entered record."; ws.add_data_validation(dv); dv.add(f"{col}6:{col}{end}")
 build_settings(wb); build_dashboard(wb); build_reports(wb); build_import(wb); build_instructions(wb)
 for ws in wb.worksheets:
  ws.oddFooter.center.text="Professional Small Business CRM | Fictional sample data"; ws.oddFooter.right.text="Page &P of &N"
 wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode="auto"; wb.active=0
 wb.save(TARGET)
 check=load_workbook(TARGET,data_only=False)
 assert check.sheetnames==SHEETS
 assert len(check["Dashboard"]._charts)==2
 assert all(check[s].tables for s in HEADERS)
 for s in HEADERS:
  ids=[check[s].cell(r,1).value for r in range(6,6+CAP[s])]
  assert len(ids)==len(set(ids)) and all(ids)
 check.close()
 print(f"Generated {TARGET} ({TARGET.stat().st_size} bytes)")
 return TARGET
if __name__=="__main__": build()
+str(first)+':$A
   if h in hs: validation(ws,h,opts,first,last)
  for h in hs:
   if h in DATE_FIELDS:
    col=get_column_letter(hs.index(h)+1); dv=DataValidation(type="date",operator="between",formula1="DATE(2000,1,1)",formula2="DATE(2100,12,31)",allow_blank=True); dv.showErrorMessage=True; dv.error="Enter a valid date between 2000 and 2100."; ws.add_data_validation(dv); dv.add(f"{col}{first}:{col}{last}")
  if sheet=="Deals & Pipeline":
   for r in range(first,last+1):
    ws.cell(r,9,f'=IF(H{r}="","",IFERROR(VLOOKUP(H{r},Settings!$A$40:$B$45,2,FALSE),0))')
    ws.cell(r,11,f'=IF(OR(J{r}="",I{r}="",H{r}="Closed Won",H{r}="Closed Lost"),"",J{r}*I{r})')
  if sheet=="Leads":
   for r in range(first,last+1):
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$J$6:$J$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,17,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$K$6:$K$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Customers":
   for r in range(first,last+1):
    ws.cell(r,15,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$K$6:$K$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$L$6:$L$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Sales Targets":
   for r in range(first,last+1):
    ws.cell(r,10,f'=IF(B{r}="","",SUMIFS(\'Deals & Pipeline\'!$J$6:$J$505,\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,11,f'=IF(B{r}="","",COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,12,f'=IF(OR(B{r}="",H{r}=""),"",IFERROR(J{r}/H{r},0))'); ws.cell(r,13,f'=IF(OR(B{r}="",H{r}=""),"",MAX(0,H{r}-J{r}))'); ws.cell(r,14,f'=IF(OR(B{r}="",I{r}=""),"",MAX(0,I{r}-K{r}))'); ws.cell(r,15,f'=IF(B{r}="","",IF(OR(F{r}="",G{r}=""),"Set Period",IF(OR(H{r}="",H{r}<=0),"Set Target",IF(J{r}>=H{r},"Achieved",IF(G{r}<TODAY(),"Period Ended","In Progress")))))')
  if sheet=="Follow-ups & Tasks":
   ws.conditional_formatting.add(f"H{first}:H{last}",FormulaRule(formula=[f'AND(H{first}<TODAY(),H{first}<>"",E{first}<>"Completed",E{first}<>"Cancelled")'],fill=solid(RED)))
   ws.conditional_formatting.add(f"E{first}:E{last}",FormulaRule(formula=[f'E{first}="Completed"'],fill=solid(GREEN)))

 # Relationship dropdowns use the workbook's fixed ID ranges.
 from openpyxl.workbook.defined_name import DefinedName
 id_ranges={
  "lstLeadIDs":"'Leads'!$A$6:$A$305",
  "lstCustomerIDs":"'Customers'!$A$6:$A$305",
  "lstDealIDs":"'Deals & Pipeline'!$A$6:$A$505",
  "lstActivityIDs":"'Activities'!$A$6:$A$1005",
  "lstTaskIDs":"'Follow-ups & Tasks'!$A$6:$A$505",
  "lstContactIDs":"'Contacts'!$A$6:$A$505"}
 for nm,ref in id_ranges.items(): wb.defined_names.add(DefinedName(nm,attr_text=ref))
 relationships={
  "Leads":{"R":"lstCustomerIDs"},
  "Contacts":{"B":"lstCustomerIDs"},
  "Deals & Pipeline":{"D":"lstLeadIDs","E":"lstCustomerIDs"},
  "Activities":{"J":"lstLeadIDs","K":"lstCustomerIDs","L":"lstDealIDs","M":"lstTaskIDs","N":"lstContactIDs"},
  "Follow-ups & Tasks":{"K":"lstLeadIDs","L":"lstCustomerIDs","M":"lstDealIDs","N":"lstActivityIDs"}}
 for sheet,cols in relationships.items():
  ws=wb[sheet]
  end={"Leads":305,"Contacts":505,"Deals & Pipeline":505,"Activities":1005,"Follow-ups & Tasks":505}[sheet]
  for col,nm in cols.items():
   dv=DataValidation(type="list",formula1="="+nm,allow_blank=True); dv.showErrorMessage=True; dv.errorTitle="Invalid relationship"; dv.error="Choose an ID from the related register. Confirm the ID belongs to an entered record."; ws.add_data_validation(dv); dv.add(f"{col}6:{col}{end}")
 build_settings(wb); build_dashboard(wb); build_reports(wb); build_import(wb); build_instructions(wb)
 for ws in wb.worksheets:
  ws.oddFooter.center.text="Professional Small Business CRM | Fictional sample data"; ws.oddFooter.right.text="Page &P of &N"
 wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode="auto"; wb.active=0
 wb.save(TARGET)
 check=load_workbook(TARGET,data_only=False)
 assert check.sheetnames==SHEETS
 assert len(check["Dashboard"]._charts)==2
 assert all(check[s].tables for s in HEADERS)
 for s in HEADERS:
  ids=[check[s].cell(r,1).value for r in range(6,6+CAP[s])]
  assert len(ids)==len(set(ids)) and all(ids)
 check.close()
 print(f"Generated {TARGET} ({TARGET.stat().st_size} bytes)")
 return TARGET
if __name__=="__main__": build()
+str(last)+',A'+str(first)+')=1)'; id_dv=DataValidation(type="custom",formula1=id_formula,allow_blank=False); id_dv.showErrorMessage=True; id_dv.errorStyle="stop"; id_dv.errorTitle="ID must stay unique"; id_dv.error="Keep the preassigned ID in this row. Duplicate IDs are not allowed."; ws.add_data_validation(id_dv); id_dv.add(f"A{first}:A{last}")
   dup_formula='AND(A'+str(first)+'<>"",COUNTIF($A
   if h in hs: validation(ws,h,opts,first,last)
  for h in hs:
   if h in DATE_FIELDS:
    col=get_column_letter(hs.index(h)+1); dv=DataValidation(type="date",operator="between",formula1="DATE(2000,1,1)",formula2="DATE(2100,12,31)",allow_blank=True); dv.showErrorMessage=True; dv.error="Enter a valid date between 2000 and 2100."; ws.add_data_validation(dv); dv.add(f"{col}{first}:{col}{last}")
  if sheet=="Deals & Pipeline":
   for r in range(first,last+1):
    ws.cell(r,9,f'=IF(H{r}="","",IFERROR(VLOOKUP(H{r},Settings!$A$40:$B$45,2,FALSE),0))')
    ws.cell(r,11,f'=IF(OR(J{r}="",I{r}="",H{r}="Closed Won",H{r}="Closed Lost"),"",J{r}*I{r})')
  if sheet=="Leads":
   for r in range(first,last+1):
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$J$6:$J$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,17,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$K$6:$K$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Customers":
   for r in range(first,last+1):
    ws.cell(r,15,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$K$6:$K$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$L$6:$L$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Sales Targets":
   for r in range(first,last+1):
    ws.cell(r,10,f'=IF(B{r}="","",SUMIFS(\'Deals & Pipeline\'!$J$6:$J$505,\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,11,f'=IF(B{r}="","",COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,12,f'=IF(OR(B{r}="",H{r}=""),"",IFERROR(J{r}/H{r},0))'); ws.cell(r,13,f'=IF(OR(B{r}="",H{r}=""),"",MAX(0,H{r}-J{r}))'); ws.cell(r,14,f'=IF(OR(B{r}="",I{r}=""),"",MAX(0,I{r}-K{r}))'); ws.cell(r,15,f'=IF(B{r}="","",IF(OR(F{r}="",G{r}=""),"Set Period",IF(OR(H{r}="",H{r}<=0),"Set Target",IF(J{r}>=H{r},"Achieved",IF(G{r}<TODAY(),"Period Ended","In Progress")))))')
  if sheet=="Follow-ups & Tasks":
   ws.conditional_formatting.add(f"H{first}:H{last}",FormulaRule(formula=[f'AND(H{first}<TODAY(),H{first}<>"",E{first}<>"Completed",E{first}<>"Cancelled")'],fill=solid(RED)))
   ws.conditional_formatting.add(f"E{first}:E{last}",FormulaRule(formula=[f'E{first}="Completed"'],fill=solid(GREEN)))

 # Relationship dropdowns use the workbook's fixed ID ranges.
 from openpyxl.workbook.defined_name import DefinedName
 id_ranges={
  "lstLeadIDs":"'Leads'!$A$6:$A$305",
  "lstCustomerIDs":"'Customers'!$A$6:$A$305",
  "lstDealIDs":"'Deals & Pipeline'!$A$6:$A$505",
  "lstActivityIDs":"'Activities'!$A$6:$A$1005",
  "lstTaskIDs":"'Follow-ups & Tasks'!$A$6:$A$505",
  "lstContactIDs":"'Contacts'!$A$6:$A$505"}
 for nm,ref in id_ranges.items(): wb.defined_names.add(DefinedName(nm,attr_text=ref))
 relationships={
  "Leads":{"R":"lstCustomerIDs"},
  "Contacts":{"B":"lstCustomerIDs"},
  "Deals & Pipeline":{"D":"lstLeadIDs","E":"lstCustomerIDs"},
  "Activities":{"J":"lstLeadIDs","K":"lstCustomerIDs","L":"lstDealIDs","M":"lstTaskIDs","N":"lstContactIDs"},
  "Follow-ups & Tasks":{"K":"lstLeadIDs","L":"lstCustomerIDs","M":"lstDealIDs","N":"lstActivityIDs"}}
 for sheet,cols in relationships.items():
  ws=wb[sheet]
  end={"Leads":305,"Contacts":505,"Deals & Pipeline":505,"Activities":1005,"Follow-ups & Tasks":505}[sheet]
  for col,nm in cols.items():
   dv=DataValidation(type="list",formula1="="+nm,allow_blank=True); dv.showErrorMessage=True; dv.errorTitle="Invalid relationship"; dv.error="Choose an ID from the related register. Confirm the ID belongs to an entered record."; ws.add_data_validation(dv); dv.add(f"{col}6:{col}{end}")
 build_settings(wb); build_dashboard(wb); build_reports(wb); build_import(wb); build_instructions(wb)
 for ws in wb.worksheets:
  ws.oddFooter.center.text="Professional Small Business CRM | Fictional sample data"; ws.oddFooter.right.text="Page &P of &N"
 wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode="auto"; wb.active=0
 wb.save(TARGET)
 check=load_workbook(TARGET,data_only=False)
 assert check.sheetnames==SHEETS
 assert len(check["Dashboard"]._charts)==2
 assert all(check[s].tables for s in HEADERS)
 for s in HEADERS:
  ids=[check[s].cell(r,1).value for r in range(6,6+CAP[s])]
  assert len(ids)==len(set(ids)) and all(ids)
 check.close()
 print(f"Generated {TARGET} ({TARGET.stat().st_size} bytes)")
 return TARGET
if __name__=="__main__": build()
+str(first)+':$A
   if h in hs: validation(ws,h,opts,first,last)
  for h in hs:
   if h in DATE_FIELDS:
    col=get_column_letter(hs.index(h)+1); dv=DataValidation(type="date",operator="between",formula1="DATE(2000,1,1)",formula2="DATE(2100,12,31)",allow_blank=True); dv.showErrorMessage=True; dv.error="Enter a valid date between 2000 and 2100."; ws.add_data_validation(dv); dv.add(f"{col}{first}:{col}{last}")
  if sheet=="Deals & Pipeline":
   for r in range(first,last+1):
    ws.cell(r,9,f'=IF(H{r}="","",IFERROR(VLOOKUP(H{r},Settings!$A$40:$B$45,2,FALSE),0))')
    ws.cell(r,11,f'=IF(OR(J{r}="",I{r}="",H{r}="Closed Won",H{r}="Closed Lost"),"",J{r}*I{r})')
  if sheet=="Leads":
   for r in range(first,last+1):
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$J$6:$J$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,17,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$K$6:$K$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Customers":
   for r in range(first,last+1):
    ws.cell(r,15,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$K$6:$K$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$L$6:$L$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Sales Targets":
   for r in range(first,last+1):
    ws.cell(r,10,f'=IF(B{r}="","",SUMIFS(\'Deals & Pipeline\'!$J$6:$J$505,\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,11,f'=IF(B{r}="","",COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,12,f'=IF(OR(B{r}="",H{r}=""),"",IFERROR(J{r}/H{r},0))'); ws.cell(r,13,f'=IF(OR(B{r}="",H{r}=""),"",MAX(0,H{r}-J{r}))'); ws.cell(r,14,f'=IF(OR(B{r}="",I{r}=""),"",MAX(0,I{r}-K{r}))'); ws.cell(r,15,f'=IF(B{r}="","",IF(OR(F{r}="",G{r}=""),"Set Period",IF(OR(H{r}="",H{r}<=0),"Set Target",IF(J{r}>=H{r},"Achieved",IF(G{r}<TODAY(),"Period Ended","In Progress")))))')
  if sheet=="Follow-ups & Tasks":
   ws.conditional_formatting.add(f"H{first}:H{last}",FormulaRule(formula=[f'AND(H{first}<TODAY(),H{first}<>"",E{first}<>"Completed",E{first}<>"Cancelled")'],fill=solid(RED)))
   ws.conditional_formatting.add(f"E{first}:E{last}",FormulaRule(formula=[f'E{first}="Completed"'],fill=solid(GREEN)))

 # Relationship dropdowns use the workbook's fixed ID ranges.
 from openpyxl.workbook.defined_name import DefinedName
 id_ranges={
  "lstLeadIDs":"'Leads'!$A$6:$A$305",
  "lstCustomerIDs":"'Customers'!$A$6:$A$305",
  "lstDealIDs":"'Deals & Pipeline'!$A$6:$A$505",
  "lstActivityIDs":"'Activities'!$A$6:$A$1005",
  "lstTaskIDs":"'Follow-ups & Tasks'!$A$6:$A$505",
  "lstContactIDs":"'Contacts'!$A$6:$A$505"}
 for nm,ref in id_ranges.items(): wb.defined_names.add(DefinedName(nm,attr_text=ref))
 relationships={
  "Leads":{"R":"lstCustomerIDs"},
  "Contacts":{"B":"lstCustomerIDs"},
  "Deals & Pipeline":{"D":"lstLeadIDs","E":"lstCustomerIDs"},
  "Activities":{"J":"lstLeadIDs","K":"lstCustomerIDs","L":"lstDealIDs","M":"lstTaskIDs","N":"lstContactIDs"},
  "Follow-ups & Tasks":{"K":"lstLeadIDs","L":"lstCustomerIDs","M":"lstDealIDs","N":"lstActivityIDs"}}
 for sheet,cols in relationships.items():
  ws=wb[sheet]
  end={"Leads":305,"Contacts":505,"Deals & Pipeline":505,"Activities":1005,"Follow-ups & Tasks":505}[sheet]
  for col,nm in cols.items():
   dv=DataValidation(type="list",formula1="="+nm,allow_blank=True); dv.showErrorMessage=True; dv.errorTitle="Invalid relationship"; dv.error="Choose an ID from the related register. Confirm the ID belongs to an entered record."; ws.add_data_validation(dv); dv.add(f"{col}6:{col}{end}")
 build_settings(wb); build_dashboard(wb); build_reports(wb); build_import(wb); build_instructions(wb)
 for ws in wb.worksheets:
  ws.oddFooter.center.text="Professional Small Business CRM | Fictional sample data"; ws.oddFooter.right.text="Page &P of &N"
 wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode="auto"; wb.active=0
 wb.save(TARGET)
 check=load_workbook(TARGET,data_only=False)
 assert check.sheetnames==SHEETS
 assert len(check["Dashboard"]._charts)==2
 assert all(check[s].tables for s in HEADERS)
 for s in HEADERS:
  ids=[check[s].cell(r,1).value for r in range(6,6+CAP[s])]
  assert len(ids)==len(set(ids)) and all(ids)
 check.close()
 print(f"Generated {TARGET} ({TARGET.stat().st_size} bytes)")
 return TARGET
if __name__=="__main__": build()
+str(last)+',A'+str(first)+')>1)'; ws.conditional_formatting.add(f"A{first}:A{last}",FormulaRule(formula=[dup_formula],fill=solid(RED)))
   for h,opts in OPTIONS.items():
   if h in hs: validation(ws,h,opts,first,last)
  for h in hs:
   if h in DATE_FIELDS:
    col=get_column_letter(hs.index(h)+1); dv=DataValidation(type="date",operator="between",formula1="DATE(2000,1,1)",formula2="DATE(2100,12,31)",allow_blank=True); dv.showErrorMessage=True; dv.error="Enter a valid date between 2000 and 2100."; ws.add_data_validation(dv); dv.add(f"{col}{first}:{col}{last}")
  if sheet=="Deals & Pipeline":
   for r in range(first,last+1):
    ws.cell(r,9,f'=IF(H{r}="","",IFERROR(VLOOKUP(H{r},Settings!$A$40:$B$45,2,FALSE),0))')
    ws.cell(r,11,f'=IF(OR(J{r}="",I{r}="",H{r}="Closed Won",H{r}="Closed Lost"),"",J{r}*I{r})')
  if sheet=="Leads":
   for r in range(first,last+1):
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$J$6:$J$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,17,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$K$6:$K$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Customers":
   for r in range(first,last+1):
    ws.cell(r,15,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$K$6:$K$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$L$6:$L$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Sales Targets":
   for r in range(first,last+1):
    ws.cell(r,10,f'=IF(B{r}="","",SUMIFS(\'Deals & Pipeline\'!$J$6:$J$505,\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,11,f'=IF(B{r}="","",COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,12,f'=IF(OR(B{r}="",H{r}=""),"",IFERROR(J{r}/H{r},0))'); ws.cell(r,13,f'=IF(OR(B{r}="",H{r}=""),"",MAX(0,H{r}-J{r}))'); ws.cell(r,14,f'=IF(OR(B{r}="",I{r}=""),"",MAX(0,I{r}-K{r}))'); ws.cell(r,15,f'=IF(B{r}="","",IF(OR(F{r}="",G{r}=""),"Set Period",IF(OR(H{r}="",H{r}<=0),"Set Target",IF(J{r}>=H{r},"Achieved",IF(G{r}<TODAY(),"Period Ended","In Progress")))))')
  if sheet=="Follow-ups & Tasks":
   ws.conditional_formatting.add(f"H{first}:H{last}",FormulaRule(formula=[f'AND(H{first}<TODAY(),H{first}<>"",E{first}<>"Completed",E{first}<>"Cancelled")'],fill=solid(RED)))
   ws.conditional_formatting.add(f"E{first}:E{last}",FormulaRule(formula=[f'E{first}="Completed"'],fill=solid(GREEN)))

 # Relationship dropdowns use the workbook's fixed ID ranges.
 from openpyxl.workbook.defined_name import DefinedName
 id_ranges={
  "lstLeadIDs":"'Leads'!$A$6:$A$305",
  "lstCustomerIDs":"'Customers'!$A$6:$A$305",
  "lstDealIDs":"'Deals & Pipeline'!$A$6:$A$505",
  "lstActivityIDs":"'Activities'!$A$6:$A$1005",
  "lstTaskIDs":"'Follow-ups & Tasks'!$A$6:$A$505",
  "lstContactIDs":"'Contacts'!$A$6:$A$505"}
 for nm,ref in id_ranges.items(): wb.defined_names.add(DefinedName(nm,attr_text=ref))
 relationships={
  "Leads":{"R":"lstCustomerIDs"},
  "Contacts":{"B":"lstCustomerIDs"},
  "Deals & Pipeline":{"D":"lstLeadIDs","E":"lstCustomerIDs"},
  "Activities":{"J":"lstLeadIDs","K":"lstCustomerIDs","L":"lstDealIDs","M":"lstTaskIDs","N":"lstContactIDs"},
  "Follow-ups & Tasks":{"K":"lstLeadIDs","L":"lstCustomerIDs","M":"lstDealIDs","N":"lstActivityIDs"}}
 for sheet,cols in relationships.items():
  ws=wb[sheet]
  end={"Leads":305,"Contacts":505,"Deals & Pipeline":505,"Activities":1005,"Follow-ups & Tasks":505}[sheet]
  for col,nm in cols.items():
   dv=DataValidation(type="list",formula1="="+nm,allow_blank=True); dv.showErrorMessage=True; dv.errorTitle="Invalid relationship"; dv.error="Choose an ID from the related register. Confirm the ID belongs to an entered record."; ws.add_data_validation(dv); dv.add(f"{col}6:{col}{end}")
 build_settings(wb); build_dashboard(wb); build_reports(wb); build_import(wb); build_instructions(wb)
 for ws in wb.worksheets:
  ws.oddFooter.center.text="Professional Small Business CRM | Fictional sample data"; ws.oddFooter.right.text="Page &P of &N"
 wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode="auto"; wb.active=0
 wb.save(TARGET)
 check=load_workbook(TARGET,data_only=False)
 assert check.sheetnames==SHEETS
 assert len(check["Dashboard"]._charts)==2
 assert all(check[s].tables for s in HEADERS)
 for s in HEADERS:
  ids=[check[s].cell(r,1).value for r in range(6,6+CAP[s])]
  assert len(ids)==len(set(ids)) and all(ids)
 check.close()
 print(f"Generated {TARGET} ({TARGET.stat().st_size} bytes)")
 return TARGET
if __name__=="__main__": build()
 + str(first) + ':$A
   if h in hs: validation(ws,h,opts,first,last)
  for h in hs:
   if h in DATE_FIELDS:
    col=get_column_letter(hs.index(h)+1); dv=DataValidation(type="date",operator="between",formula1="DATE(2000,1,1)",formula2="DATE(2100,12,31)",allow_blank=True); dv.showErrorMessage=True; dv.error="Enter a valid date between 2000 and 2100."; ws.add_data_validation(dv); dv.add(f"{col}{first}:{col}{last}")
  if sheet=="Deals & Pipeline":
   for r in range(first,last+1):
    ws.cell(r,9,f'=IF(H{r}="","",IFERROR(VLOOKUP(H{r},Settings!$A$40:$B$45,2,FALSE),0))')
    ws.cell(r,11,f'=IF(OR(J{r}="",I{r}="",H{r}="Closed Won",H{r}="Closed Lost"),"",J{r}*I{r})')
  if sheet=="Leads":
   for r in range(first,last+1):
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$J$6:$J$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,17,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$K$6:$K$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Customers":
   for r in range(first,last+1):
    ws.cell(r,15,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$K$6:$K$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$L$6:$L$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Sales Targets":
   for r in range(first,last+1):
    ws.cell(r,10,f'=IF(B{r}="","",SUMIFS(\'Deals & Pipeline\'!$J$6:$J$505,\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,11,f'=IF(B{r}="","",COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,12,f'=IF(OR(B{r}="",H{r}=""),"",IFERROR(J{r}/H{r},0))'); ws.cell(r,13,f'=IF(OR(B{r}="",H{r}=""),"",MAX(0,H{r}-J{r}))'); ws.cell(r,14,f'=IF(OR(B{r}="",I{r}=""),"",MAX(0,I{r}-K{r}))'); ws.cell(r,15,f'=IF(B{r}="","",IF(OR(F{r}="",G{r}=""),"Set Period",IF(OR(H{r}="",H{r}<=0),"Set Target",IF(J{r}>=H{r},"Achieved",IF(G{r}<TODAY(),"Period Ended","In Progress")))))')
  if sheet=="Follow-ups & Tasks":
   ws.conditional_formatting.add(f"H{first}:H{last}",FormulaRule(formula=[f'AND(H{first}<TODAY(),H{first}<>"",E{first}<>"Completed",E{first}<>"Cancelled")'],fill=solid(RED)))
   ws.conditional_formatting.add(f"E{first}:E{last}",FormulaRule(formula=[f'E{first}="Completed"'],fill=solid(GREEN)))

 # Relationship dropdowns use the workbook's fixed ID ranges.
 from openpyxl.workbook.defined_name import DefinedName
 id_ranges={
  "lstLeadIDs":"'Leads'!$A$6:$A$305",
  "lstCustomerIDs":"'Customers'!$A$6:$A$305",
  "lstDealIDs":"'Deals & Pipeline'!$A$6:$A$505",
  "lstActivityIDs":"'Activities'!$A$6:$A$1005",
  "lstTaskIDs":"'Follow-ups & Tasks'!$A$6:$A$505",
  "lstContactIDs":"'Contacts'!$A$6:$A$505"}
 for nm,ref in id_ranges.items(): wb.defined_names.add(DefinedName(nm,attr_text=ref))
 relationships={
  "Leads":{"R":"lstCustomerIDs"},
  "Contacts":{"B":"lstCustomerIDs"},
  "Deals & Pipeline":{"D":"lstLeadIDs","E":"lstCustomerIDs"},
  "Activities":{"J":"lstLeadIDs","K":"lstCustomerIDs","L":"lstDealIDs","M":"lstTaskIDs","N":"lstContactIDs"},
  "Follow-ups & Tasks":{"K":"lstLeadIDs","L":"lstCustomerIDs","M":"lstDealIDs","N":"lstActivityIDs"}}
 for sheet,cols in relationships.items():
  ws=wb[sheet]
  end={"Leads":305,"Contacts":505,"Deals & Pipeline":505,"Activities":1005,"Follow-ups & Tasks":505}[sheet]
  for col,nm in cols.items():
   dv=DataValidation(type="list",formula1="="+nm,allow_blank=True); dv.showErrorMessage=True; dv.errorTitle="Invalid relationship"; dv.error="Choose an ID from the related register. Confirm the ID belongs to an entered record."; ws.add_data_validation(dv); dv.add(f"{col}6:{col}{end}")
 build_settings(wb); build_dashboard(wb); build_reports(wb); build_import(wb); build_instructions(wb)
 for ws in wb.worksheets:
  ws.oddFooter.center.text="Professional Small Business CRM | Fictional sample data"; ws.oddFooter.right.text="Page &P of &N"
 wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode="auto"; wb.active=0
 wb.save(TARGET)
 check=load_workbook(TARGET,data_only=False)
 assert check.sheetnames==SHEETS
 assert len(check["Dashboard"]._charts)==2
 assert all(check[s].tables for s in HEADERS)
 for s in HEADERS:
  ids=[check[s].cell(r,1).value for r in range(6,6+CAP[s])]
  assert len(ids)==len(set(ids)) and all(ids)
 check.close()
 print(f"Generated {TARGET} ({TARGET.stat().st_size} bytes)")
 return TARGET
if __name__=="__main__": build()
+str(first)+':$A
   if h in hs: validation(ws,h,opts,first,last)
  for h in hs:
   if h in DATE_FIELDS:
    col=get_column_letter(hs.index(h)+1); dv=DataValidation(type="date",operator="between",formula1="DATE(2000,1,1)",formula2="DATE(2100,12,31)",allow_blank=True); dv.showErrorMessage=True; dv.error="Enter a valid date between 2000 and 2100."; ws.add_data_validation(dv); dv.add(f"{col}{first}:{col}{last}")
  if sheet=="Deals & Pipeline":
   for r in range(first,last+1):
    ws.cell(r,9,f'=IF(H{r}="","",IFERROR(VLOOKUP(H{r},Settings!$A$40:$B$45,2,FALSE),0))')
    ws.cell(r,11,f'=IF(OR(J{r}="",I{r}="",H{r}="Closed Won",H{r}="Closed Lost"),"",J{r}*I{r})')
  if sheet=="Leads":
   for r in range(first,last+1):
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$J$6:$J$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,17,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$K$6:$K$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Customers":
   for r in range(first,last+1):
    ws.cell(r,15,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$K$6:$K$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$L$6:$L$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Sales Targets":
   for r in range(first,last+1):
    ws.cell(r,10,f'=IF(B{r}="","",SUMIFS(\'Deals & Pipeline\'!$J$6:$J$505,\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,11,f'=IF(B{r}="","",COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,12,f'=IF(OR(B{r}="",H{r}=""),"",IFERROR(J{r}/H{r},0))'); ws.cell(r,13,f'=IF(OR(B{r}="",H{r}=""),"",MAX(0,H{r}-J{r}))'); ws.cell(r,14,f'=IF(OR(B{r}="",I{r}=""),"",MAX(0,I{r}-K{r}))'); ws.cell(r,15,f'=IF(B{r}="","",IF(OR(F{r}="",G{r}=""),"Set Period",IF(OR(H{r}="",H{r}<=0),"Set Target",IF(J{r}>=H{r},"Achieved",IF(G{r}<TODAY(),"Period Ended","In Progress")))))')
  if sheet=="Follow-ups & Tasks":
   ws.conditional_formatting.add(f"H{first}:H{last}",FormulaRule(formula=[f'AND(H{first}<TODAY(),H{first}<>"",E{first}<>"Completed",E{first}<>"Cancelled")'],fill=solid(RED)))
   ws.conditional_formatting.add(f"E{first}:E{last}",FormulaRule(formula=[f'E{first}="Completed"'],fill=solid(GREEN)))

 # Relationship dropdowns use the workbook's fixed ID ranges.
 from openpyxl.workbook.defined_name import DefinedName
 id_ranges={
  "lstLeadIDs":"'Leads'!$A$6:$A$305",
  "lstCustomerIDs":"'Customers'!$A$6:$A$305",
  "lstDealIDs":"'Deals & Pipeline'!$A$6:$A$505",
  "lstActivityIDs":"'Activities'!$A$6:$A$1005",
  "lstTaskIDs":"'Follow-ups & Tasks'!$A$6:$A$505",
  "lstContactIDs":"'Contacts'!$A$6:$A$505"}
 for nm,ref in id_ranges.items(): wb.defined_names.add(DefinedName(nm,attr_text=ref))
 relationships={
  "Leads":{"R":"lstCustomerIDs"},
  "Contacts":{"B":"lstCustomerIDs"},
  "Deals & Pipeline":{"D":"lstLeadIDs","E":"lstCustomerIDs"},
  "Activities":{"J":"lstLeadIDs","K":"lstCustomerIDs","L":"lstDealIDs","M":"lstTaskIDs","N":"lstContactIDs"},
  "Follow-ups & Tasks":{"K":"lstLeadIDs","L":"lstCustomerIDs","M":"lstDealIDs","N":"lstActivityIDs"}}
 for sheet,cols in relationships.items():
  ws=wb[sheet]
  end={"Leads":305,"Contacts":505,"Deals & Pipeline":505,"Activities":1005,"Follow-ups & Tasks":505}[sheet]
  for col,nm in cols.items():
   dv=DataValidation(type="list",formula1="="+nm,allow_blank=True); dv.showErrorMessage=True; dv.errorTitle="Invalid relationship"; dv.error="Choose an ID from the related register. Confirm the ID belongs to an entered record."; ws.add_data_validation(dv); dv.add(f"{col}6:{col}{end}")
 build_settings(wb); build_dashboard(wb); build_reports(wb); build_import(wb); build_instructions(wb)
 for ws in wb.worksheets:
  ws.oddFooter.center.text="Professional Small Business CRM | Fictional sample data"; ws.oddFooter.right.text="Page &P of &N"
 wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode="auto"; wb.active=0
 wb.save(TARGET)
 check=load_workbook(TARGET,data_only=False)
 assert check.sheetnames==SHEETS
 assert len(check["Dashboard"]._charts)==2
 assert all(check[s].tables for s in HEADERS)
 for s in HEADERS:
  ids=[check[s].cell(r,1).value for r in range(6,6+CAP[s])]
  assert len(ids)==len(set(ids)) and all(ids)
 check.close()
 print(f"Generated {TARGET} ({TARGET.stat().st_size} bytes)")
 return TARGET
if __name__=="__main__": build()
+str(last)+',A'+str(first)+')=1)'; id_dv=DataValidation(type="custom",formula1=id_formula,allow_blank=False); id_dv.showErrorMessage=True; id_dv.errorStyle="stop"; id_dv.errorTitle="ID must stay unique"; id_dv.error="Keep the preassigned ID in this row. Duplicate IDs are not allowed."; ws.add_data_validation(id_dv); id_dv.add(f"A{first}:A{last}")
   dup_formula='AND(A'+str(first)+'<>"",COUNTIF($A
   if h in hs: validation(ws,h,opts,first,last)
  for h in hs:
   if h in DATE_FIELDS:
    col=get_column_letter(hs.index(h)+1); dv=DataValidation(type="date",operator="between",formula1="DATE(2000,1,1)",formula2="DATE(2100,12,31)",allow_blank=True); dv.showErrorMessage=True; dv.error="Enter a valid date between 2000 and 2100."; ws.add_data_validation(dv); dv.add(f"{col}{first}:{col}{last}")
  if sheet=="Deals & Pipeline":
   for r in range(first,last+1):
    ws.cell(r,9,f'=IF(H{r}="","",IFERROR(VLOOKUP(H{r},Settings!$A$40:$B$45,2,FALSE),0))')
    ws.cell(r,11,f'=IF(OR(J{r}="",I{r}="",H{r}="Closed Won",H{r}="Closed Lost"),"",J{r}*I{r})')
  if sheet=="Leads":
   for r in range(first,last+1):
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$J$6:$J$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,17,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$K$6:$K$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Customers":
   for r in range(first,last+1):
    ws.cell(r,15,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$K$6:$K$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$L$6:$L$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Sales Targets":
   for r in range(first,last+1):
    ws.cell(r,10,f'=IF(B{r}="","",SUMIFS(\'Deals & Pipeline\'!$J$6:$J$505,\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,11,f'=IF(B{r}="","",COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,12,f'=IF(OR(B{r}="",H{r}=""),"",IFERROR(J{r}/H{r},0))'); ws.cell(r,13,f'=IF(OR(B{r}="",H{r}=""),"",MAX(0,H{r}-J{r}))'); ws.cell(r,14,f'=IF(OR(B{r}="",I{r}=""),"",MAX(0,I{r}-K{r}))'); ws.cell(r,15,f'=IF(B{r}="","",IF(OR(F{r}="",G{r}=""),"Set Period",IF(OR(H{r}="",H{r}<=0),"Set Target",IF(J{r}>=H{r},"Achieved",IF(G{r}<TODAY(),"Period Ended","In Progress")))))')
  if sheet=="Follow-ups & Tasks":
   ws.conditional_formatting.add(f"H{first}:H{last}",FormulaRule(formula=[f'AND(H{first}<TODAY(),H{first}<>"",E{first}<>"Completed",E{first}<>"Cancelled")'],fill=solid(RED)))
   ws.conditional_formatting.add(f"E{first}:E{last}",FormulaRule(formula=[f'E{first}="Completed"'],fill=solid(GREEN)))

 # Relationship dropdowns use the workbook's fixed ID ranges.
 from openpyxl.workbook.defined_name import DefinedName
 id_ranges={
  "lstLeadIDs":"'Leads'!$A$6:$A$305",
  "lstCustomerIDs":"'Customers'!$A$6:$A$305",
  "lstDealIDs":"'Deals & Pipeline'!$A$6:$A$505",
  "lstActivityIDs":"'Activities'!$A$6:$A$1005",
  "lstTaskIDs":"'Follow-ups & Tasks'!$A$6:$A$505",
  "lstContactIDs":"'Contacts'!$A$6:$A$505"}
 for nm,ref in id_ranges.items(): wb.defined_names.add(DefinedName(nm,attr_text=ref))
 relationships={
  "Leads":{"R":"lstCustomerIDs"},
  "Contacts":{"B":"lstCustomerIDs"},
  "Deals & Pipeline":{"D":"lstLeadIDs","E":"lstCustomerIDs"},
  "Activities":{"J":"lstLeadIDs","K":"lstCustomerIDs","L":"lstDealIDs","M":"lstTaskIDs","N":"lstContactIDs"},
  "Follow-ups & Tasks":{"K":"lstLeadIDs","L":"lstCustomerIDs","M":"lstDealIDs","N":"lstActivityIDs"}}
 for sheet,cols in relationships.items():
  ws=wb[sheet]
  end={"Leads":305,"Contacts":505,"Deals & Pipeline":505,"Activities":1005,"Follow-ups & Tasks":505}[sheet]
  for col,nm in cols.items():
   dv=DataValidation(type="list",formula1="="+nm,allow_blank=True); dv.showErrorMessage=True; dv.errorTitle="Invalid relationship"; dv.error="Choose an ID from the related register. Confirm the ID belongs to an entered record."; ws.add_data_validation(dv); dv.add(f"{col}6:{col}{end}")
 build_settings(wb); build_dashboard(wb); build_reports(wb); build_import(wb); build_instructions(wb)
 for ws in wb.worksheets:
  ws.oddFooter.center.text="Professional Small Business CRM | Fictional sample data"; ws.oddFooter.right.text="Page &P of &N"
 wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode="auto"; wb.active=0
 wb.save(TARGET)
 check=load_workbook(TARGET,data_only=False)
 assert check.sheetnames==SHEETS
 assert len(check["Dashboard"]._charts)==2
 assert all(check[s].tables for s in HEADERS)
 for s in HEADERS:
  ids=[check[s].cell(r,1).value for r in range(6,6+CAP[s])]
  assert len(ids)==len(set(ids)) and all(ids)
 check.close()
 print(f"Generated {TARGET} ({TARGET.stat().st_size} bytes)")
 return TARGET
if __name__=="__main__": build()
+str(first)+':$A
   if h in hs: validation(ws,h,opts,first,last)
  for h in hs:
   if h in DATE_FIELDS:
    col=get_column_letter(hs.index(h)+1); dv=DataValidation(type="date",operator="between",formula1="DATE(2000,1,1)",formula2="DATE(2100,12,31)",allow_blank=True); dv.showErrorMessage=True; dv.error="Enter a valid date between 2000 and 2100."; ws.add_data_validation(dv); dv.add(f"{col}{first}:{col}{last}")
  if sheet=="Deals & Pipeline":
   for r in range(first,last+1):
    ws.cell(r,9,f'=IF(H{r}="","",IFERROR(VLOOKUP(H{r},Settings!$A$40:$B$45,2,FALSE),0))')
    ws.cell(r,11,f'=IF(OR(J{r}="",I{r}="",H{r}="Closed Won",H{r}="Closed Lost"),"",J{r}*I{r})')
  if sheet=="Leads":
   for r in range(first,last+1):
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$J$6:$J$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,17,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$K$6:$K$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Customers":
   for r in range(first,last+1):
    ws.cell(r,15,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$K$6:$K$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$L$6:$L$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Sales Targets":
   for r in range(first,last+1):
    ws.cell(r,10,f'=IF(B{r}="","",SUMIFS(\'Deals & Pipeline\'!$J$6:$J$505,\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,11,f'=IF(B{r}="","",COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,12,f'=IF(OR(B{r}="",H{r}=""),"",IFERROR(J{r}/H{r},0))'); ws.cell(r,13,f'=IF(OR(B{r}="",H{r}=""),"",MAX(0,H{r}-J{r}))'); ws.cell(r,14,f'=IF(OR(B{r}="",I{r}=""),"",MAX(0,I{r}-K{r}))'); ws.cell(r,15,f'=IF(B{r}="","",IF(OR(F{r}="",G{r}=""),"Set Period",IF(OR(H{r}="",H{r}<=0),"Set Target",IF(J{r}>=H{r},"Achieved",IF(G{r}<TODAY(),"Period Ended","In Progress")))))')
  if sheet=="Follow-ups & Tasks":
   ws.conditional_formatting.add(f"H{first}:H{last}",FormulaRule(formula=[f'AND(H{first}<TODAY(),H{first}<>"",E{first}<>"Completed",E{first}<>"Cancelled")'],fill=solid(RED)))
   ws.conditional_formatting.add(f"E{first}:E{last}",FormulaRule(formula=[f'E{first}="Completed"'],fill=solid(GREEN)))

 # Relationship dropdowns use the workbook's fixed ID ranges.
 from openpyxl.workbook.defined_name import DefinedName
 id_ranges={
  "lstLeadIDs":"'Leads'!$A$6:$A$305",
  "lstCustomerIDs":"'Customers'!$A$6:$A$305",
  "lstDealIDs":"'Deals & Pipeline'!$A$6:$A$505",
  "lstActivityIDs":"'Activities'!$A$6:$A$1005",
  "lstTaskIDs":"'Follow-ups & Tasks'!$A$6:$A$505",
  "lstContactIDs":"'Contacts'!$A$6:$A$505"}
 for nm,ref in id_ranges.items(): wb.defined_names.add(DefinedName(nm,attr_text=ref))
 relationships={
  "Leads":{"R":"lstCustomerIDs"},
  "Contacts":{"B":"lstCustomerIDs"},
  "Deals & Pipeline":{"D":"lstLeadIDs","E":"lstCustomerIDs"},
  "Activities":{"J":"lstLeadIDs","K":"lstCustomerIDs","L":"lstDealIDs","M":"lstTaskIDs","N":"lstContactIDs"},
  "Follow-ups & Tasks":{"K":"lstLeadIDs","L":"lstCustomerIDs","M":"lstDealIDs","N":"lstActivityIDs"}}
 for sheet,cols in relationships.items():
  ws=wb[sheet]
  end={"Leads":305,"Contacts":505,"Deals & Pipeline":505,"Activities":1005,"Follow-ups & Tasks":505}[sheet]
  for col,nm in cols.items():
   dv=DataValidation(type="list",formula1="="+nm,allow_blank=True); dv.showErrorMessage=True; dv.errorTitle="Invalid relationship"; dv.error="Choose an ID from the related register. Confirm the ID belongs to an entered record."; ws.add_data_validation(dv); dv.add(f"{col}6:{col}{end}")
 build_settings(wb); build_dashboard(wb); build_reports(wb); build_import(wb); build_instructions(wb)
 for ws in wb.worksheets:
  ws.oddFooter.center.text="Professional Small Business CRM | Fictional sample data"; ws.oddFooter.right.text="Page &P of &N"
 wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode="auto"; wb.active=0
 wb.save(TARGET)
 check=load_workbook(TARGET,data_only=False)
 assert check.sheetnames==SHEETS
 assert len(check["Dashboard"]._charts)==2
 assert all(check[s].tables for s in HEADERS)
 for s in HEADERS:
  ids=[check[s].cell(r,1).value for r in range(6,6+CAP[s])]
  assert len(ids)==len(set(ids)) and all(ids)
 check.close()
 print(f"Generated {TARGET} ({TARGET.stat().st_size} bytes)")
 return TARGET
if __name__=="__main__": build()
+str(last)+',A'+str(first)+')>1)'; ws.conditional_formatting.add(f"A{first}:A{last}",FormulaRule(formula=[dup_formula],fill=solid(RED)))
   for h,opts in OPTIONS.items():
   if h in hs: validation(ws,h,opts,first,last)
  for h in hs:
   if h in DATE_FIELDS:
    col=get_column_letter(hs.index(h)+1); dv=DataValidation(type="date",operator="between",formula1="DATE(2000,1,1)",formula2="DATE(2100,12,31)",allow_blank=True); dv.showErrorMessage=True; dv.error="Enter a valid date between 2000 and 2100."; ws.add_data_validation(dv); dv.add(f"{col}{first}:{col}{last}")
  if sheet=="Deals & Pipeline":
   for r in range(first,last+1):
    ws.cell(r,9,f'=IF(H{r}="","",IFERROR(VLOOKUP(H{r},Settings!$A$40:$B$45,2,FALSE),0))')
    ws.cell(r,11,f'=IF(OR(J{r}="",I{r}="",H{r}="Closed Won",H{r}="Closed Lost"),"",J{r}*I{r})')
  if sheet=="Leads":
   for r in range(first,last+1):
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$J$6:$J$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,17,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$K$6:$K$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Customers":
   for r in range(first,last+1):
    ws.cell(r,15,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$K$6:$K$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$L$6:$L$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Sales Targets":
   for r in range(first,last+1):
    ws.cell(r,10,f'=IF(B{r}="","",SUMIFS(\'Deals & Pipeline\'!$J$6:$J$505,\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,11,f'=IF(B{r}="","",COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,12,f'=IF(OR(B{r}="",H{r}=""),"",IFERROR(J{r}/H{r},0))'); ws.cell(r,13,f'=IF(OR(B{r}="",H{r}=""),"",MAX(0,H{r}-J{r}))'); ws.cell(r,14,f'=IF(OR(B{r}="",I{r}=""),"",MAX(0,I{r}-K{r}))'); ws.cell(r,15,f'=IF(B{r}="","",IF(OR(F{r}="",G{r}=""),"Set Period",IF(OR(H{r}="",H{r}<=0),"Set Target",IF(J{r}>=H{r},"Achieved",IF(G{r}<TODAY(),"Period Ended","In Progress")))))')
  if sheet=="Follow-ups & Tasks":
   ws.conditional_formatting.add(f"H{first}:H{last}",FormulaRule(formula=[f'AND(H{first}<TODAY(),H{first}<>"",E{first}<>"Completed",E{first}<>"Cancelled")'],fill=solid(RED)))
   ws.conditional_formatting.add(f"E{first}:E{last}",FormulaRule(formula=[f'E{first}="Completed"'],fill=solid(GREEN)))

 # Relationship dropdowns use the workbook's fixed ID ranges.
 from openpyxl.workbook.defined_name import DefinedName
 id_ranges={
  "lstLeadIDs":"'Leads'!$A$6:$A$305",
  "lstCustomerIDs":"'Customers'!$A$6:$A$305",
  "lstDealIDs":"'Deals & Pipeline'!$A$6:$A$505",
  "lstActivityIDs":"'Activities'!$A$6:$A$1005",
  "lstTaskIDs":"'Follow-ups & Tasks'!$A$6:$A$505",
  "lstContactIDs":"'Contacts'!$A$6:$A$505"}
 for nm,ref in id_ranges.items(): wb.defined_names.add(DefinedName(nm,attr_text=ref))
 relationships={
  "Leads":{"R":"lstCustomerIDs"},
  "Contacts":{"B":"lstCustomerIDs"},
  "Deals & Pipeline":{"D":"lstLeadIDs","E":"lstCustomerIDs"},
  "Activities":{"J":"lstLeadIDs","K":"lstCustomerIDs","L":"lstDealIDs","M":"lstTaskIDs","N":"lstContactIDs"},
  "Follow-ups & Tasks":{"K":"lstLeadIDs","L":"lstCustomerIDs","M":"lstDealIDs","N":"lstActivityIDs"}}
 for sheet,cols in relationships.items():
  ws=wb[sheet]
  end={"Leads":305,"Contacts":505,"Deals & Pipeline":505,"Activities":1005,"Follow-ups & Tasks":505}[sheet]
  for col,nm in cols.items():
   dv=DataValidation(type="list",formula1="="+nm,allow_blank=True); dv.showErrorMessage=True; dv.errorTitle="Invalid relationship"; dv.error="Choose an ID from the related register. Confirm the ID belongs to an entered record."; ws.add_data_validation(dv); dv.add(f"{col}6:{col}{end}")
 build_settings(wb); build_dashboard(wb); build_reports(wb); build_import(wb); build_instructions(wb)
 for ws in wb.worksheets:
  ws.oddFooter.center.text="Professional Small Business CRM | Fictional sample data"; ws.oddFooter.right.text="Page &P of &N"
 wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode="auto"; wb.active=0
 wb.save(TARGET)
 check=load_workbook(TARGET,data_only=False)
 assert check.sheetnames==SHEETS
 assert len(check["Dashboard"]._charts)==2
 assert all(check[s].tables for s in HEADERS)
 for s in HEADERS:
  ids=[check[s].cell(r,1).value for r in range(6,6+CAP[s])]
  assert len(ids)==len(set(ids)) and all(ids)
 check.close()
 print(f"Generated {TARGET} ({TARGET.stat().st_size} bytes)")
 return TARGET
if __name__=="__main__": build()
 + str(last) + ',A' + str(first) + ')>1)'
  ws.conditional_formatting.add(f"A{first}:A{last}", FormulaRule(formula=[dup_formula], fill=solid(RED)))
  for h,opts in OPTIONS.items():
   if h in hs: validation(ws,h,opts,first,last)
  for h in hs:
   if h in DATE_FIELDS:
    col=get_column_letter(hs.index(h)+1); dv=DataValidation(type="date",operator="between",formula1="DATE(2000,1,1)",formula2="DATE(2100,12,31)",allow_blank=True); dv.showErrorMessage=True; dv.error="Enter a valid date between 2000 and 2100."; ws.add_data_validation(dv); dv.add(f"{col}{first}:{col}{last}")
  if sheet=="Deals & Pipeline":
   for r in range(first,last+1):
    ws.cell(r,9,f'=IF(H{r}="","",IFERROR(VLOOKUP(H{r},Settings!$A$40:$B$45,2,FALSE),0))')
    ws.cell(r,11,f'=IF(OR(J{r}="",I{r}="",H{r}="Closed Won",H{r}="Closed Lost"),"",J{r}*I{r})')
  if sheet=="Leads":
   for r in range(first,last+1):
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$J$6:$J$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,17,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$K$6:$K$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Customers":
   for r in range(first,last+1):
    ws.cell(r,15,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$K$6:$K$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$L$6:$L$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Sales Targets":
   for r in range(first,last+1):
    ws.cell(r,10,f'=IF(B{r}="","",SUMIFS(\'Deals & Pipeline\'!$J$6:$J$505,\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,11,f'=IF(B{r}="","",COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,12,f'=IF(OR(B{r}="",H{r}=""),"",IFERROR(J{r}/H{r},0))'); ws.cell(r,13,f'=IF(OR(B{r}="",H{r}=""),"",MAX(0,H{r}-J{r}))'); ws.cell(r,14,f'=IF(OR(B{r}="",I{r}=""),"",MAX(0,I{r}-K{r}))'); ws.cell(r,15,f'=IF(B{r}="","",IF(OR(F{r}="",G{r}=""),"Set Period",IF(OR(H{r}="",H{r}<=0),"Set Target",IF(J{r}>=H{r},"Achieved",IF(G{r}<TODAY(),"Period Ended","In Progress")))))')
  if sheet=="Follow-ups & Tasks":
   ws.conditional_formatting.add(f"H{first}:H{last}",FormulaRule(formula=[f'AND(H{first}<TODAY(),H{first}<>"",E{first}<>"Completed",E{first}<>"Cancelled")'],fill=solid(RED)))
   ws.conditional_formatting.add(f"E{first}:E{last}",FormulaRule(formula=[f'E{first}="Completed"'],fill=solid(GREEN)))

 # Relationship dropdowns use the workbook's fixed ID ranges.
 from openpyxl.workbook.defined_name import DefinedName
 id_ranges={
  "lstLeadIDs":"'Leads'!$A$6:$A$305",
  "lstCustomerIDs":"'Customers'!$A$6:$A$305",
  "lstDealIDs":"'Deals & Pipeline'!$A$6:$A$505",
  "lstActivityIDs":"'Activities'!$A$6:$A$1005",
  "lstTaskIDs":"'Follow-ups & Tasks'!$A$6:$A$505",
  "lstContactIDs":"'Contacts'!$A$6:$A$505"}
 for nm,ref in id_ranges.items(): wb.defined_names.add(DefinedName(nm,attr_text=ref))
 relationships={
  "Leads":{"R":"lstCustomerIDs"},
  "Contacts":{"B":"lstCustomerIDs"},
  "Deals & Pipeline":{"D":"lstLeadIDs","E":"lstCustomerIDs"},
  "Activities":{"J":"lstLeadIDs","K":"lstCustomerIDs","L":"lstDealIDs","M":"lstTaskIDs","N":"lstContactIDs"},
  "Follow-ups & Tasks":{"K":"lstLeadIDs","L":"lstCustomerIDs","M":"lstDealIDs","N":"lstActivityIDs"}}
 for sheet,cols in relationships.items():
  ws=wb[sheet]
  end={"Leads":305,"Contacts":505,"Deals & Pipeline":505,"Activities":1005,"Follow-ups & Tasks":505}[sheet]
  for col,nm in cols.items():
   dv=DataValidation(type="list",formula1="="+nm,allow_blank=True); dv.showErrorMessage=True; dv.errorTitle="Invalid relationship"; dv.error="Choose an ID from the related register. Confirm the ID belongs to an entered record."; ws.add_data_validation(dv); dv.add(f"{col}6:{col}{end}")
 build_settings(wb); build_dashboard(wb); build_reports(wb); build_import(wb); build_instructions(wb)
 for ws in wb.worksheets:
  ws.oddFooter.center.text="Professional Small Business CRM | Fictional sample data"; ws.oddFooter.right.text="Page &P of &N"
 wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode="auto"; wb.active=0
 wb.save(TARGET)
 check=load_workbook(TARGET,data_only=False)
 assert check.sheetnames==SHEETS
 assert len(check["Dashboard"]._charts)==2
 assert all(check[s].tables for s in HEADERS)
 for s in HEADERS:
  ids=[check[s].cell(r,1).value for r in range(6,6+CAP[s])]
  assert len(ids)==len(set(ids)) and all(ids)
 check.close()
 print(f"Generated {TARGET} ({TARGET.stat().st_size} bytes)")
 return TARGET
if __name__=="__main__": build()
+str(first)+':$A
   if h in hs: validation(ws,h,opts,first,last)
  for h in hs:
   if h in DATE_FIELDS:
    col=get_column_letter(hs.index(h)+1); dv=DataValidation(type="date",operator="between",formula1="DATE(2000,1,1)",formula2="DATE(2100,12,31)",allow_blank=True); dv.showErrorMessage=True; dv.error="Enter a valid date between 2000 and 2100."; ws.add_data_validation(dv); dv.add(f"{col}{first}:{col}{last}")
  if sheet=="Deals & Pipeline":
   for r in range(first,last+1):
    ws.cell(r,9,f'=IF(H{r}="","",IFERROR(VLOOKUP(H{r},Settings!$A$40:$B$45,2,FALSE),0))')
    ws.cell(r,11,f'=IF(OR(J{r}="",I{r}="",H{r}="Closed Won",H{r}="Closed Lost"),"",J{r}*I{r})')
  if sheet=="Leads":
   for r in range(first,last+1):
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$J$6:$J$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,17,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$K$6:$K$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Customers":
   for r in range(first,last+1):
    ws.cell(r,15,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$K$6:$K$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$L$6:$L$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Sales Targets":
   for r in range(first,last+1):
    ws.cell(r,10,f'=IF(B{r}="","",SUMIFS(\'Deals & Pipeline\'!$J$6:$J$505,\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,11,f'=IF(B{r}="","",COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,12,f'=IF(OR(B{r}="",H{r}=""),"",IFERROR(J{r}/H{r},0))'); ws.cell(r,13,f'=IF(OR(B{r}="",H{r}=""),"",MAX(0,H{r}-J{r}))'); ws.cell(r,14,f'=IF(OR(B{r}="",I{r}=""),"",MAX(0,I{r}-K{r}))'); ws.cell(r,15,f'=IF(B{r}="","",IF(OR(F{r}="",G{r}=""),"Set Period",IF(OR(H{r}="",H{r}<=0),"Set Target",IF(J{r}>=H{r},"Achieved",IF(G{r}<TODAY(),"Period Ended","In Progress")))))')
  if sheet=="Follow-ups & Tasks":
   ws.conditional_formatting.add(f"H{first}:H{last}",FormulaRule(formula=[f'AND(H{first}<TODAY(),H{first}<>"",E{first}<>"Completed",E{first}<>"Cancelled")'],fill=solid(RED)))
   ws.conditional_formatting.add(f"E{first}:E{last}",FormulaRule(formula=[f'E{first}="Completed"'],fill=solid(GREEN)))

 # Relationship dropdowns use the workbook's fixed ID ranges.
 from openpyxl.workbook.defined_name import DefinedName
 id_ranges={
  "lstLeadIDs":"'Leads'!$A$6:$A$305",
  "lstCustomerIDs":"'Customers'!$A$6:$A$305",
  "lstDealIDs":"'Deals & Pipeline'!$A$6:$A$505",
  "lstActivityIDs":"'Activities'!$A$6:$A$1005",
  "lstTaskIDs":"'Follow-ups & Tasks'!$A$6:$A$505",
  "lstContactIDs":"'Contacts'!$A$6:$A$505"}
 for nm,ref in id_ranges.items(): wb.defined_names.add(DefinedName(nm,attr_text=ref))
 relationships={
  "Leads":{"R":"lstCustomerIDs"},
  "Contacts":{"B":"lstCustomerIDs"},
  "Deals & Pipeline":{"D":"lstLeadIDs","E":"lstCustomerIDs"},
  "Activities":{"J":"lstLeadIDs","K":"lstCustomerIDs","L":"lstDealIDs","M":"lstTaskIDs","N":"lstContactIDs"},
  "Follow-ups & Tasks":{"K":"lstLeadIDs","L":"lstCustomerIDs","M":"lstDealIDs","N":"lstActivityIDs"}}
 for sheet,cols in relationships.items():
  ws=wb[sheet]
  end={"Leads":305,"Contacts":505,"Deals & Pipeline":505,"Activities":1005,"Follow-ups & Tasks":505}[sheet]
  for col,nm in cols.items():
   dv=DataValidation(type="list",formula1="="+nm,allow_blank=True); dv.showErrorMessage=True; dv.errorTitle="Invalid relationship"; dv.error="Choose an ID from the related register. Confirm the ID belongs to an entered record."; ws.add_data_validation(dv); dv.add(f"{col}6:{col}{end}")
 build_settings(wb); build_dashboard(wb); build_reports(wb); build_import(wb); build_instructions(wb)
 for ws in wb.worksheets:
  ws.oddFooter.center.text="Professional Small Business CRM | Fictional sample data"; ws.oddFooter.right.text="Page &P of &N"
 wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode="auto"; wb.active=0
 wb.save(TARGET)
 check=load_workbook(TARGET,data_only=False)
 assert check.sheetnames==SHEETS
 assert len(check["Dashboard"]._charts)==2
 assert all(check[s].tables for s in HEADERS)
 for s in HEADERS:
  ids=[check[s].cell(r,1).value for r in range(6,6+CAP[s])]
  assert len(ids)==len(set(ids)) and all(ids)
 check.close()
 print(f"Generated {TARGET} ({TARGET.stat().st_size} bytes)")
 return TARGET
if __name__=="__main__": build()
+str(last)+',A'+str(first)+')=1)'; id_dv=DataValidation(type="custom",formula1=id_formula,allow_blank=False); id_dv.showErrorMessage=True; id_dv.errorStyle="stop"; id_dv.errorTitle="ID must stay unique"; id_dv.error="Keep the preassigned ID in this row. Duplicate IDs are not allowed."; ws.add_data_validation(id_dv); id_dv.add(f"A{first}:A{last}")
   dup_formula='AND(A'+str(first)+'<>"",COUNTIF($A
   if h in hs: validation(ws,h,opts,first,last)
  for h in hs:
   if h in DATE_FIELDS:
    col=get_column_letter(hs.index(h)+1); dv=DataValidation(type="date",operator="between",formula1="DATE(2000,1,1)",formula2="DATE(2100,12,31)",allow_blank=True); dv.showErrorMessage=True; dv.error="Enter a valid date between 2000 and 2100."; ws.add_data_validation(dv); dv.add(f"{col}{first}:{col}{last}")
  if sheet=="Deals & Pipeline":
   for r in range(first,last+1):
    ws.cell(r,9,f'=IF(H{r}="","",IFERROR(VLOOKUP(H{r},Settings!$A$40:$B$45,2,FALSE),0))')
    ws.cell(r,11,f'=IF(OR(J{r}="",I{r}="",H{r}="Closed Won",H{r}="Closed Lost"),"",J{r}*I{r})')
  if sheet=="Leads":
   for r in range(first,last+1):
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$J$6:$J$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,17,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$K$6:$K$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Customers":
   for r in range(first,last+1):
    ws.cell(r,15,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$K$6:$K$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$L$6:$L$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Sales Targets":
   for r in range(first,last+1):
    ws.cell(r,10,f'=IF(B{r}="","",SUMIFS(\'Deals & Pipeline\'!$J$6:$J$505,\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,11,f'=IF(B{r}="","",COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,12,f'=IF(OR(B{r}="",H{r}=""),"",IFERROR(J{r}/H{r},0))'); ws.cell(r,13,f'=IF(OR(B{r}="",H{r}=""),"",MAX(0,H{r}-J{r}))'); ws.cell(r,14,f'=IF(OR(B{r}="",I{r}=""),"",MAX(0,I{r}-K{r}))'); ws.cell(r,15,f'=IF(B{r}="","",IF(OR(F{r}="",G{r}=""),"Set Period",IF(OR(H{r}="",H{r}<=0),"Set Target",IF(J{r}>=H{r},"Achieved",IF(G{r}<TODAY(),"Period Ended","In Progress")))))')
  if sheet=="Follow-ups & Tasks":
   ws.conditional_formatting.add(f"H{first}:H{last}",FormulaRule(formula=[f'AND(H{first}<TODAY(),H{first}<>"",E{first}<>"Completed",E{first}<>"Cancelled")'],fill=solid(RED)))
   ws.conditional_formatting.add(f"E{first}:E{last}",FormulaRule(formula=[f'E{first}="Completed"'],fill=solid(GREEN)))

 # Relationship dropdowns use the workbook's fixed ID ranges.
 from openpyxl.workbook.defined_name import DefinedName
 id_ranges={
  "lstLeadIDs":"'Leads'!$A$6:$A$305",
  "lstCustomerIDs":"'Customers'!$A$6:$A$305",
  "lstDealIDs":"'Deals & Pipeline'!$A$6:$A$505",
  "lstActivityIDs":"'Activities'!$A$6:$A$1005",
  "lstTaskIDs":"'Follow-ups & Tasks'!$A$6:$A$505",
  "lstContactIDs":"'Contacts'!$A$6:$A$505"}
 for nm,ref in id_ranges.items(): wb.defined_names.add(DefinedName(nm,attr_text=ref))
 relationships={
  "Leads":{"R":"lstCustomerIDs"},
  "Contacts":{"B":"lstCustomerIDs"},
  "Deals & Pipeline":{"D":"lstLeadIDs","E":"lstCustomerIDs"},
  "Activities":{"J":"lstLeadIDs","K":"lstCustomerIDs","L":"lstDealIDs","M":"lstTaskIDs","N":"lstContactIDs"},
  "Follow-ups & Tasks":{"K":"lstLeadIDs","L":"lstCustomerIDs","M":"lstDealIDs","N":"lstActivityIDs"}}
 for sheet,cols in relationships.items():
  ws=wb[sheet]
  end={"Leads":305,"Contacts":505,"Deals & Pipeline":505,"Activities":1005,"Follow-ups & Tasks":505}[sheet]
  for col,nm in cols.items():
   dv=DataValidation(type="list",formula1="="+nm,allow_blank=True); dv.showErrorMessage=True; dv.errorTitle="Invalid relationship"; dv.error="Choose an ID from the related register. Confirm the ID belongs to an entered record."; ws.add_data_validation(dv); dv.add(f"{col}6:{col}{end}")
 build_settings(wb); build_dashboard(wb); build_reports(wb); build_import(wb); build_instructions(wb)
 for ws in wb.worksheets:
  ws.oddFooter.center.text="Professional Small Business CRM | Fictional sample data"; ws.oddFooter.right.text="Page &P of &N"
 wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode="auto"; wb.active=0
 wb.save(TARGET)
 check=load_workbook(TARGET,data_only=False)
 assert check.sheetnames==SHEETS
 assert len(check["Dashboard"]._charts)==2
 assert all(check[s].tables for s in HEADERS)
 for s in HEADERS:
  ids=[check[s].cell(r,1).value for r in range(6,6+CAP[s])]
  assert len(ids)==len(set(ids)) and all(ids)
 check.close()
 print(f"Generated {TARGET} ({TARGET.stat().st_size} bytes)")
 return TARGET
if __name__=="__main__": build()
+str(first)+':$A
   if h in hs: validation(ws,h,opts,first,last)
  for h in hs:
   if h in DATE_FIELDS:
    col=get_column_letter(hs.index(h)+1); dv=DataValidation(type="date",operator="between",formula1="DATE(2000,1,1)",formula2="DATE(2100,12,31)",allow_blank=True); dv.showErrorMessage=True; dv.error="Enter a valid date between 2000 and 2100."; ws.add_data_validation(dv); dv.add(f"{col}{first}:{col}{last}")
  if sheet=="Deals & Pipeline":
   for r in range(first,last+1):
    ws.cell(r,9,f'=IF(H{r}="","",IFERROR(VLOOKUP(H{r},Settings!$A$40:$B$45,2,FALSE),0))')
    ws.cell(r,11,f'=IF(OR(J{r}="",I{r}="",H{r}="Closed Won",H{r}="Closed Lost"),"",J{r}*I{r})')
  if sheet=="Leads":
   for r in range(first,last+1):
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$J$6:$J$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,17,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$K$6:$K$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Customers":
   for r in range(first,last+1):
    ws.cell(r,15,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$K$6:$K$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$L$6:$L$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Sales Targets":
   for r in range(first,last+1):
    ws.cell(r,10,f'=IF(B{r}="","",SUMIFS(\'Deals & Pipeline\'!$J$6:$J$505,\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,11,f'=IF(B{r}="","",COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,12,f'=IF(OR(B{r}="",H{r}=""),"",IFERROR(J{r}/H{r},0))'); ws.cell(r,13,f'=IF(OR(B{r}="",H{r}=""),"",MAX(0,H{r}-J{r}))'); ws.cell(r,14,f'=IF(OR(B{r}="",I{r}=""),"",MAX(0,I{r}-K{r}))'); ws.cell(r,15,f'=IF(B{r}="","",IF(OR(F{r}="",G{r}=""),"Set Period",IF(OR(H{r}="",H{r}<=0),"Set Target",IF(J{r}>=H{r},"Achieved",IF(G{r}<TODAY(),"Period Ended","In Progress")))))')
  if sheet=="Follow-ups & Tasks":
   ws.conditional_formatting.add(f"H{first}:H{last}",FormulaRule(formula=[f'AND(H{first}<TODAY(),H{first}<>"",E{first}<>"Completed",E{first}<>"Cancelled")'],fill=solid(RED)))
   ws.conditional_formatting.add(f"E{first}:E{last}",FormulaRule(formula=[f'E{first}="Completed"'],fill=solid(GREEN)))

 # Relationship dropdowns use the workbook's fixed ID ranges.
 from openpyxl.workbook.defined_name import DefinedName
 id_ranges={
  "lstLeadIDs":"'Leads'!$A$6:$A$305",
  "lstCustomerIDs":"'Customers'!$A$6:$A$305",
  "lstDealIDs":"'Deals & Pipeline'!$A$6:$A$505",
  "lstActivityIDs":"'Activities'!$A$6:$A$1005",
  "lstTaskIDs":"'Follow-ups & Tasks'!$A$6:$A$505",
  "lstContactIDs":"'Contacts'!$A$6:$A$505"}
 for nm,ref in id_ranges.items(): wb.defined_names.add(DefinedName(nm,attr_text=ref))
 relationships={
  "Leads":{"R":"lstCustomerIDs"},
  "Contacts":{"B":"lstCustomerIDs"},
  "Deals & Pipeline":{"D":"lstLeadIDs","E":"lstCustomerIDs"},
  "Activities":{"J":"lstLeadIDs","K":"lstCustomerIDs","L":"lstDealIDs","M":"lstTaskIDs","N":"lstContactIDs"},
  "Follow-ups & Tasks":{"K":"lstLeadIDs","L":"lstCustomerIDs","M":"lstDealIDs","N":"lstActivityIDs"}}
 for sheet,cols in relationships.items():
  ws=wb[sheet]
  end={"Leads":305,"Contacts":505,"Deals & Pipeline":505,"Activities":1005,"Follow-ups & Tasks":505}[sheet]
  for col,nm in cols.items():
   dv=DataValidation(type="list",formula1="="+nm,allow_blank=True); dv.showErrorMessage=True; dv.errorTitle="Invalid relationship"; dv.error="Choose an ID from the related register. Confirm the ID belongs to an entered record."; ws.add_data_validation(dv); dv.add(f"{col}6:{col}{end}")
 build_settings(wb); build_dashboard(wb); build_reports(wb); build_import(wb); build_instructions(wb)
 for ws in wb.worksheets:
  ws.oddFooter.center.text="Professional Small Business CRM | Fictional sample data"; ws.oddFooter.right.text="Page &P of &N"
 wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode="auto"; wb.active=0
 wb.save(TARGET)
 check=load_workbook(TARGET,data_only=False)
 assert check.sheetnames==SHEETS
 assert len(check["Dashboard"]._charts)==2
 assert all(check[s].tables for s in HEADERS)
 for s in HEADERS:
  ids=[check[s].cell(r,1).value for r in range(6,6+CAP[s])]
  assert len(ids)==len(set(ids)) and all(ids)
 check.close()
 print(f"Generated {TARGET} ({TARGET.stat().st_size} bytes)")
 return TARGET
if __name__=="__main__": build()
+str(last)+',A'+str(first)+')>1)'; ws.conditional_formatting.add(f"A{first}:A{last}",FormulaRule(formula=[dup_formula],fill=solid(RED)))
   for h,opts in OPTIONS.items():
   if h in hs: validation(ws,h,opts,first,last)
  for h in hs:
   if h in DATE_FIELDS:
    col=get_column_letter(hs.index(h)+1); dv=DataValidation(type="date",operator="between",formula1="DATE(2000,1,1)",formula2="DATE(2100,12,31)",allow_blank=True); dv.showErrorMessage=True; dv.error="Enter a valid date between 2000 and 2100."; ws.add_data_validation(dv); dv.add(f"{col}{first}:{col}{last}")
  if sheet=="Deals & Pipeline":
   for r in range(first,last+1):
    ws.cell(r,9,f'=IF(H{r}="","",IFERROR(VLOOKUP(H{r},Settings!$A$40:$B$45,2,FALSE),0))')
    ws.cell(r,11,f'=IF(OR(J{r}="",I{r}="",H{r}="Closed Won",H{r}="Closed Lost"),"",J{r}*I{r})')
  if sheet=="Leads":
   for r in range(first,last+1):
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$J$6:$J$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,17,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$K$6:$K$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Customers":
   for r in range(first,last+1):
    ws.cell(r,15,f'=IF(A{r}="","",IFERROR(AGGREGATE(14,6,Activities!$B$6:$B$1005/((Activities!$K$6:$K$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)),1),""))')
    ws.cell(r,16,f'=IF(A{r}="","",IFERROR(AGGREGATE(15,6,\'Follow-ups & Tasks\'!$H$6:$H$505/((\'Follow-ups & Tasks\'!$L$6:$L$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0)),1),""))')
  if sheet=="Sales Targets":
   for r in range(first,last+1):
    ws.cell(r,10,f'=IF(B{r}="","",SUMIFS(\'Deals & Pipeline\'!$J$6:$J$505,\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,11,f'=IF(B{r}="","",COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r}))')
    ws.cell(r,12,f'=IF(OR(B{r}="",H{r}=""),"",IFERROR(J{r}/H{r},0))'); ws.cell(r,13,f'=IF(OR(B{r}="",H{r}=""),"",MAX(0,H{r}-J{r}))'); ws.cell(r,14,f'=IF(OR(B{r}="",I{r}=""),"",MAX(0,I{r}-K{r}))'); ws.cell(r,15,f'=IF(B{r}="","",IF(OR(F{r}="",G{r}=""),"Set Period",IF(OR(H{r}="",H{r}<=0),"Set Target",IF(J{r}>=H{r},"Achieved",IF(G{r}<TODAY(),"Period Ended","In Progress")))))')
  if sheet=="Follow-ups & Tasks":
   ws.conditional_formatting.add(f"H{first}:H{last}",FormulaRule(formula=[f'AND(H{first}<TODAY(),H{first}<>"",E{first}<>"Completed",E{first}<>"Cancelled")'],fill=solid(RED)))
   ws.conditional_formatting.add(f"E{first}:E{last}",FormulaRule(formula=[f'E{first}="Completed"'],fill=solid(GREEN)))

 # Relationship dropdowns use the workbook's fixed ID ranges.
 from openpyxl.workbook.defined_name import DefinedName
 id_ranges={
  "lstLeadIDs":"'Leads'!$A$6:$A$305",
  "lstCustomerIDs":"'Customers'!$A$6:$A$305",
  "lstDealIDs":"'Deals & Pipeline'!$A$6:$A$505",
  "lstActivityIDs":"'Activities'!$A$6:$A$1005",
  "lstTaskIDs":"'Follow-ups & Tasks'!$A$6:$A$505",
  "lstContactIDs":"'Contacts'!$A$6:$A$505"}
 for nm,ref in id_ranges.items(): wb.defined_names.add(DefinedName(nm,attr_text=ref))
 relationships={
  "Leads":{"R":"lstCustomerIDs"},
  "Contacts":{"B":"lstCustomerIDs"},
  "Deals & Pipeline":{"D":"lstLeadIDs","E":"lstCustomerIDs"},
  "Activities":{"J":"lstLeadIDs","K":"lstCustomerIDs","L":"lstDealIDs","M":"lstTaskIDs","N":"lstContactIDs"},
  "Follow-ups & Tasks":{"K":"lstLeadIDs","L":"lstCustomerIDs","M":"lstDealIDs","N":"lstActivityIDs"}}
 for sheet,cols in relationships.items():
  ws=wb[sheet]
  end={"Leads":305,"Contacts":505,"Deals & Pipeline":505,"Activities":1005,"Follow-ups & Tasks":505}[sheet]
  for col,nm in cols.items():
   dv=DataValidation(type="list",formula1="="+nm,allow_blank=True); dv.showErrorMessage=True; dv.errorTitle="Invalid relationship"; dv.error="Choose an ID from the related register. Confirm the ID belongs to an entered record."; ws.add_data_validation(dv); dv.add(f"{col}6:{col}{end}")
 build_settings(wb); build_dashboard(wb); build_reports(wb); build_import(wb); build_instructions(wb)
 for ws in wb.worksheets:
  ws.oddFooter.center.text="Professional Small Business CRM | Fictional sample data"; ws.oddFooter.right.text="Page &P of &N"
 wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode="auto"; wb.active=0
 wb.save(TARGET)
 check=load_workbook(TARGET,data_only=False)
 assert check.sheetnames==SHEETS
 assert len(check["Dashboard"]._charts)==2
 assert all(check[s].tables for s in HEADERS)
 for s in HEADERS:
  ids=[check[s].cell(r,1).value for r in range(6,6+CAP[s])]
  assert len(ids)==len(set(ids)) and all(ids)
 check.close()
 print(f"Generated {TARGET} ({TARGET.stat().st_size} bytes)")
 return TARGET
if __name__=="__main__": build()

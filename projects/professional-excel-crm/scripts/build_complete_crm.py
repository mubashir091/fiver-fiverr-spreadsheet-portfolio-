"""Generate the integrated, macro-free small-business CRM workbook."""
from pathlib import Path
from datetime import date
import sys

REPO_ROOT = Path(__file__).resolve().parents[3]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from template.design_system import (
    PALETTE, title_block, section_heading, style_table_header, style_input_cell,
    style_formula_cell, style_note, add_table, setup_sheet,
    configure_print_layout, kpi_card, style_chart, dashboard_filter_band,
    dashboard_chart_panel, dashboard_insight_panel, apply_workbook_theme,
)
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, DoughnutChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.data_source import AxDataSource, StrRef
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
"Target Scope":["Individual","Team"],"Target Owner":["Team","Alex Morgan","Mina Shah","Omar Khan"],"Period Type":["Monthly","Quarterly","Annual","Custom"]}
STAGES={"Discovery":.1,"Qualified":.25,"Proposal":.5,"Negotiation":.75,"Closed Won":1,"Closed Lost":0}
DATE_FIELDS={"Date Added","Last Contact Date","Next Follow-up Date","Conversion Date","Last Updated Date","Customer Since","Date Created","Expected Close Date","Actual Close Date","Activity Date","Created Date","Due Date","Last Completed Date","Reminder Date","Period Start Date","Period End Date"}
def solid(c): return PatternFill("solid",fgColor=c)
def title(ws,name,sub,n):
    title_block(ws, name, sub, n)
    setup_sheet(ws, freeze="A6", zoom=85)
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.45
    ws.page_margins.bottom = 0.45

def table(ws,name,headers,rows,capacity):
    for j, header in enumerate(headers, 1):
        ws.cell(5, j, header)
    style_table_header(ws, 5, 1, len(headers))
    first = 6
    calculated = {
        "Stage Probability", "Weighted Forecast Value", "Last Contact Date",
        "Next Follow-up Date", "Required Fields Check", "Duplicate Check", "Review Result", "Actual Won Sales", "Actual Won Deals",
        "Sales Achievement %", "Remaining Sales Target",
        "Remaining Deals Target", "Target Status",
    }
    fixed_ids = {h for h in headers if h.endswith("ID") and j == 1}
    for i in range(capacity):
        values = rows[i] if i < len(rows) else []
        for j, header in enumerate(headers, 1):
            value = values[j - 1] if j <= len(values) else None
            cell = ws.cell(first + i, j, value)
            cell.font = Font(name="Aptos", size=10, color=DARK)
            if header in calculated:
                style_formula_cell(cell)
            elif j == 1 and header.endswith("ID"):
                cell.fill = solid(GREY)
                cell.font = Font(name="Aptos", size=9, bold=True, color=NAVY)
                cell.alignment = Alignment(vertical="center")
            else:
                style_input_cell(cell)
            cell.alignment = Alignment(
                vertical="center",
                wrap_text=header in (
                    "Qualification Notes", "Customer Notes", "Deal Description",
                    "Activity Details", "Task Details", "Completion Notes", "Next Step",
                ),
            )
            if header in DATE_FIELDS:
                cell.number_format = "dd-mmm-yyyy"
            if header in (
                "Estimated Value", "Deal Value", "Weighted Forecast Value",
                "Sales Target", "Actual Won Sales", "Remaining Sales Target",
            ):
                cell.number_format = '#,##0.00;[Red](#,##0.00);-'
            if header in ("Stage Probability", "Sales Achievement %"):
                cell.number_format = "0.0%"
            if header in ("Activity Time", "Due Time"):
                cell.number_format = "hh:mm"
            if header.endswith("ID"):
                cell.number_format = "@"
        ws.row_dimensions[first + i].height = 25
    last = first + capacity - 1
    end = get_column_letter(len(headers))
    add_table(ws, name, f"A5:{end}{last}")
    for j, header in enumerate(headers, 1):
        width = min(32, max(13, len(header) + 4))
        if header in (
            "Qualification Notes", "Customer Notes", "Deal Description",
            "Activity Details", "Task Details", "Completion Notes", "Next Step",
        ):
            width = 32
        if header in ("Email", "Website"):
            width = 26
        ws.column_dimensions[get_column_letter(j)].width = width
    ws.freeze_panes = "A6"
    configure_print_layout(
        ws, orientation="landscape", repeat_rows="1:5",
        print_area=f"A1:{end}{last}", fit_to_width=1, fit_to_height=0,
    )
    return first, last

def validation(ws,header,opts,first,last):
 j=HEADERS[ws.title].index(header)+1; col=get_column_letter(j)
 dv=DataValidation(type="list",formula1="=lst"+header.replace(" ",""),allow_blank=True); dv.showErrorMessage=True; dv.errorTitle="Invalid choice"; dv.error="Choose a value from Settings."; ws.add_data_validation(dv); dv.add(f"{col}{first}:{col}{last}")
def build_settings(wb):
 ws=wb["Settings"]; title(ws,"CRM SETTINGS","Edit the option lists in columns G onward. The Allowed Values column is an automatic preview.",25)
 ws["A4"]="BUSINESS SETTINGS"; ws["A4"].font=Font(bold=True,color=TEAL,size=12)
 for r,(k,v) in enumerate([("Business Name","Your Business"),("Reporting Currency Code","USD"),("Default Report Period","All Time")],5):
  ws.cell(r,1,k).font=Font(bold=True); ws.cell(r,2,v).fill=solid(INPUT)
 ws["D4"]="WORKFLOW OPTIONS"; ws["D4"].font=Font(bold=True,color=TEAL,size=12)
 ws["D5"]="Option Group"; ws["E5"]="Allowed Values"
 for c in ("D5","E5"): ws[c].font=Font(bold=True,color=WHITE); ws[c].fill=solid(BLUE)
 row=6
 for idx,(k,v) in enumerate(OPTIONS.items()):
  ws.cell(row,4,k)
  option_col=get_column_letter(7+idx)
  parts=[f'IF({option_col}6<>"",{option_col}6,"")']
  for option_row in range(7,26):
   previous=option_col+"$6:"+option_col+"$"+str(option_row-1)
   parts.append(f'&IF({option_col}{option_row}<>"",IF(COUNTA({previous})>0,", ","")&{option_col}{option_row},"")')
  preview=ws.cell(row,5,"="+"".join(parts))
  style_formula_cell(preview)
  row+=1
 from openpyxl.workbook.defined_name import DefinedName
 for idx,(k,values) in enumerate(OPTIONS.items()):
  col=7+idx; letter=get_column_letter(col); ws.cell(5,col,k).font=Font(bold=True,color=WHITE); ws.cell(5,col).fill=solid(TEAL)
  for offset in range(20): ws.cell(6+offset,col,values[offset] if offset<len(values) else None)
  ws.conditional_formatting.add(f"{letter}6:{letter}25",FormulaRule(formula=[f'AND({letter}6<>"",COUNTIF(${letter}$6:${letter}$25,{letter}6)>1)'],fill=solid(RED)))
  wb.defined_names.add(DefinedName("lst"+k.replace(" ",""),attr_text="'Settings'!$"+letter+"$6:$"+letter+"$25"))
 ws["A39"]="Deal Stage"; ws["B39"]="Probability"
 for c in ("A39","B39"): ws[c].font=Font(bold=True,color=WHITE); ws[c].fill=solid(BLUE)
 for idx in range(20):
  r=40+idx
  if idx < len(STAGES):
   s,p=list(STAGES.items())[idx]; ws.cell(r,1,s); ws.cell(r,2,p).number_format="0%"
  else:
   ws.cell(r,1,None); ws.cell(r,2,None)
 for c,w in {"A":27,"B":18,"D":22,"E":72}.items(): ws.column_dimensions[c].width=w
 stage_probability=DataValidation(type="decimal",operator="between",formula1="0",formula2="1",allow_blank=True)
 stage_probability.showErrorMessage=True; stage_probability.errorTitle="Invalid stage probability"; stage_probability.error="Enter a probability between 0% and 100%."
 ws.add_data_validation(stage_probability); stage_probability.add("B40:B59")
 ws.conditional_formatting.add("A40:A59",FormulaRule(formula=['AND(A40<>"",COUNTIF($A$40:$A$59,A40)>1)'],fill=solid(RED)))
 default_period=DataValidation(type="list",formula1='"All Time,This Month,This Quarter,This Year"',allow_blank=False)
 default_period.showErrorMessage=True; default_period.errorTitle="Invalid reporting period"; default_period.error="Choose a supported reporting period."
 ws.add_data_validation(default_period); default_period.add("B7")
 ws.freeze_panes="A5"
def _countifs(criteria_pairs):
    args = []
    for cell_range, criterion in criteria_pairs:
        args.extend([cell_range, criterion])
    return "=COUNTIFS(" + ",".join(args) + ")"


def _sumifs(sum_range, criteria_pairs):
    args = [sum_range]
    for cell_range, criterion in criteria_pairs:
        args.extend([cell_range, criterion])
    return "=SUMIFS(" + ",".join(args) + ")"


def _period_countifs(date_range, criteria_pairs, period_cell):
    def expression(start=None, end=None):
        args = []
        if start is not None:
            args.extend([date_range, f'">="&{start}', date_range, f'"<"&{end}'])
        for cell_range, criterion in criteria_pairs:
            args.extend([cell_range, criterion])
        return "COUNTIFS(" + ",".join(args) + ")"
    all_time = expression()
    month = expression("EOMONTH(TODAY(),-1)+1", "EOMONTH(TODAY(),0)+1")
    quarter_start = "DATE(YEAR(TODAY()),INT((MONTH(TODAY())-1)/3)*3+1,1)"
    quarter = expression(quarter_start, f"EDATE({quarter_start},3)")
    year = expression("DATE(YEAR(TODAY()),1,1)", "DATE(YEAR(TODAY())+1,1,1)")
    return (
        f'=IF({period_cell}="All Time",{all_time},'
        f'IF({period_cell}="This Month",{month},'
        f'IF({period_cell}="This Quarter",{quarter},{year})))'
    )


def _period_sumifs(sum_range, date_range, criteria_pairs, period_cell):
    def expression(start=None, end=None):
        args = [sum_range]
        if start is not None:
            args.extend([date_range, f'">="&{start}', date_range, f'"<"&{end}'])
        for cell_range, criterion in criteria_pairs:
            args.extend([cell_range, criterion])
        return "SUMIFS(" + ",".join(args) + ")"
    all_time = expression()
    month = expression("EOMONTH(TODAY(),-1)+1", "EOMONTH(TODAY(),0)+1")
    quarter_start = "DATE(YEAR(TODAY()),INT((MONTH(TODAY())-1)/3)*3+1,1)"
    quarter = expression(quarter_start, f"EDATE({quarter_start},3)")
    year = expression("DATE(YEAR(TODAY()),1,1)", "DATE(YEAR(TODAY())+1,1,1)")
    return (
        f'=IF({period_cell}="All Time",{all_time},'
        f'IF({period_cell}="This Month",{month},'
        f'IF({period_cell}="This Quarter",{quarter},{year})))'
    )


def build_dashboard(wb):
    ws = wb["Dashboard"]
    title(ws, "SMALL BUSINESS CRM | OVERVIEW",
          "A live view of leads, customers, sales pipeline and the actions that need attention.", 12)

    filters = {
        "Reporting Period": ["All Time", "This Month", "This Quarter", "This Year"],
        "Owner": ["All"] + OPTIONS["Lead Owner"],
        "Lead Source": ["All"] + OPTIONS["Lead Source"],
        "Deal Stage": ["All"] + OPTIONS["Deal Stage"],
    }
    filter_band = dashboard_filter_band(ws, filters, start_row=3, start_col=1, end_col=12)
    # Dashboard filter lists stay connected to editable Settings options.
    for filter_label, defined_name in {
        "Owner": "lstLeadOwner",
        "Lead Source": "lstLeadSource",
        "Deal Stage": "lstDealStage",
    }.items():
        target_cell = filter_band["filters"][filter_label]["cell"]
        for validation in ws.data_validations.dataValidation:
            if target_cell in validation.sqref:
                validation.formula1 = "=" + defined_name
    period_cell = filter_band["filters"]["Reporting Period"]["cell"]
    ws[period_cell] = "=Settings!$B$7"
    ws["A2"] = '="Live business overview | "&Settings!$B$5&" | Currency: "&Settings!$B$6'
    owner_cell = filter_band["filters"]["Owner"]["cell"]
    source_cell = filter_band["filters"]["Lead Source"]["cell"]
    stage_cell = filter_band["filters"]["Deal Stage"]["cell"]

    owner_criterion = 'IF($' + owner_cell + '="All","<>",$' + owner_cell + ')'
    source_criterion = 'IF($' + source_cell + '="All","<>",$' + source_cell + ')'
    stage_criterion = 'IF($' + stage_cell + '="All","<>",$' + stage_cell + ')'
    period_ref = "$" + period_cell

    lead_criteria = [
        ("Leads!$K$6:$K$305", owner_criterion),
        ("Leads!$J$6:$J$305", source_criterion),
    ]
    customer_criteria = [
        ("Customers!$N$6:$N$305", owner_criterion),
    ]
    deal_criteria = [
        ("'Deals & Pipeline'!$G$6:$G$505", owner_criterion),
        ("'Deals & Pipeline'!$H$6:$H$505", stage_criterion),
        ("'Deals & Pipeline'!$B$6:$B$505", '"<>"'),
    ]

    def count_valid_leads(status=None, period=None):
        parts = []
        valid_fields = [
            [("Leads!$C$6:$C$305", '"<>"')],
            [("Leads!$C$6:$C$305", '""'), ("Leads!$D$6:$D$305", '"<>"')],
            [("Leads!$C$6:$C$305", '""'), ("Leads!$D$6:$D$305", '""'),
             ("Leads!$F$6:$F$305", '"<>"')],
            [("Leads!$C$6:$C$305", '""'), ("Leads!$D$6:$D$305", '""'),
             ("Leads!$F$6:$F$305", '""'), ("Leads!$G$6:$G$305", '"<>"')],
        ]
        for fields in valid_fields:
            criteria = lead_criteria + fields
            if status:
                criteria.append(("Leads!$L$6:$L$305", '"' + status + '"'))
            formula = (
                _period_countifs("Leads!$B$6:$B$305", criteria, period)
                if period else _countifs(criteria)
            )
            parts.append(formula[1:])
        return "=" + "+".join(parts)

    overdue_formula = (
        '=COUNTIFS(\'Follow-ups & Tasks\'!$B$6:$B$505,"<>",'
        '\'Follow-ups & Tasks\'!$H$6:$H$505,">0",'
        '\'Follow-ups & Tasks\'!$H$6:$H$505,"<"&TODAY(),'
        '\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Completed",'
        '\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Cancelled",'
        '\'Follow-ups & Tasks\'!$E$6:$E$505,"<>",'
        '\'Follow-ups & Tasks\'!$J$6:$J$505,' + owner_criterion + ')'
    )

    # Count active customer rows only when an identifying field is present.
    identity_groups = [
        [("Customers!$D$6:$D$305", '"<>"')],
        [("Customers!$D$6:$D$305", '""'), ("Customers!$E$6:$E$305", '"<>"')],
        [("Customers!$D$6:$D$305", '""'), ("Customers!$E$6:$E$305", '""'),
         ("Customers!$G$6:$G$305", '"<>"')],
        [("Customers!$D$6:$D$305", '""'), ("Customers!$E$6:$E$305", '""'),
         ("Customers!$G$6:$G$305", '""'), ("Customers!$I$6:$I$305", '"<>"')],
        [("Customers!$D$6:$D$305", '""'), ("Customers!$E$6:$E$305", '""'),
         ("Customers!$G$6:$G$305", '""'), ("Customers!$I$6:$I$305", '""'),
         ("Customers!$J$6:$J$305", '"<>"')],
    ]
    active_customer_parts = [
        _countifs(customer_criteria + [("Customers!$M$6:$M$305", '"Active"')] + fields)[1:]
        for fields in identity_groups
    ]
    active_customers_formula = "=" + "+".join(active_customer_parts)

    kpis = [
        ("LEADS ADDED", count_valid_leads(period=period_ref), "0"),
        ("QUALIFIED LEADS", count_valid_leads(status="Qualified"), "0"),
        ("ACTIVE CUSTOMERS", active_customers_formula, "0"),
        ("OPEN DEALS", "=SUM(O2:O21)", "0"),
        ("OPEN PIPELINE", "=SUM(P2:P21)", '#,##0.00;[Red](#,##0.00);-'),
        ("WEIGHTED FORECAST", "=SUM(Q2:Q21)", '#,##0.00;[Red](#,##0.00);-'),
        ("WON DEAL VALUE", _period_sumifs(
            "'Deals & Pipeline'!$J$6:$J$505",
            "'Deals & Pipeline'!$M$6:$M$505",
            [
                ("'Deals & Pipeline'!$G$6:$G$505", owner_criterion),
                ("'Deals & Pipeline'!$H$6:$H$505", '"Closed Won"'),
                ("'Deals & Pipeline'!$B$6:$B$505", '"<>"'),
                ("'Deals & Pipeline'!$M$6:$M$505", '"<>"'),
            ], period_ref), '#,##0.00;[Red](#,##0.00);-'),
        ("OVERDUE TASKS", overdue_formula, "0"),
    ]

    positions = [
        ("A7:B7", "A8:B9"), ("D7:E7", "D8:E9"),
        ("G7:H7", "G8:H9"), ("J7:K7", "J8:K9"),
        ("A11:B11", "A12:B13"), ("D11:E11", "D12:E13"),
        ("G11:H11", "G12:H13"), ("J11:K11", "J12:K13"),
    ]
    for (label, formula, number_format), (label_range, value_range) in zip(kpis, positions):
        kpi_card(
            ws, label_range, value_range, label, formula,
            accent=PALETTE["teal"] if label in ("LEADS ADDED", "OPEN PIPELINE") else PALETTE["blue"],
            number_format=number_format,
        )

    # Chart source tables stay in hidden columns on this sheet.
    for col in range(14, 21):
        ws.column_dimensions[get_column_letter(col)].hidden = True
    for cell, value in zip(("N1", "O1", "P1", "Q1"), ("Stage", "Deal Count", "Deal Value", "Weighted Forecast")):
        ws[cell] = value
    for idx in range(20):
        row = idx + 2
        settings_row = idx + 40
        ws.cell(row, 14, f'=IF(Settings!A{settings_row}="","",Settings!A{settings_row})')
        stage_ref = f"N{row}"
        stage_criteria = [
            ("'Deals & Pipeline'!$H$6:$H$505", stage_ref),
            ("'Deals & Pipeline'!$G$6:$G$505", owner_criterion),
            ("'Deals & Pipeline'!$H$6:$H$505", stage_criterion),
            ("'Deals & Pipeline'!$B$6:$B$505", '"<>"'),
            ("'Deals & Pipeline'!$H$6:$H$505", '"<>Closed Won"'),
            ("'Deals & Pipeline'!$H$6:$H$505", '"<>Closed Lost"'),
        ]
        stage_count = _countifs(stage_criteria)
        stage_value = _sumifs(
            "'Deals & Pipeline'!$J$6:$J$505", stage_criteria
        )
        ws.cell(row, 15, f'=IF({stage_ref}="","",{stage_count[1:]})')
        ws.cell(row, 16, f'=IF({stage_ref}="","",{stage_value[1:]})')
        weighted_value = _sumifs(
            "'Deals & Pipeline'!$K$6:$K$505",
            stage_criteria + [
                ("'Deals & Pipeline'!$H$6:$H$505", '"<>Closed Won"'),
                ("'Deals & Pipeline'!$H$6:$H$505", '"<>Closed Lost"'),
            ],
        )
        ws.cell(row, 17, f'=IF({stage_ref}="","",{weighted_value[1:]})')

    for cell, value in zip(("R1", "S1"), ("Lead Status", "Lead Count")):
        ws[cell] = value
    status_col = get_column_letter(7 + list(OPTIONS).index("Status"))
    for idx in range(20):
        row = idx + 2
        settings_row = idx + 6
        ws.cell(row, 18, f'=IF(Settings!{status_col}{settings_row}="","",Settings!{status_col}{settings_row})')
        status_formula = _period_countifs(
            "Leads!$B$6:$B$305",
            [
                ("Leads!$L$6:$L$305", f"R{row}"),
                ("Leads!$K$6:$K$305", owner_criterion),
                ("Leads!$J$6:$J$305", source_criterion),
            ],
            period_ref,
        )
        ws.cell(row, 19, f'=IF(R{row}="","",{status_formula[1:]})')

    left_panel = dashboard_chart_panel(
        ws, "SALES PIPELINE BY STAGE", 16, 1, 35, 6,
        "Current open deal value by configured stage and selected filters."
    )
    right_panel = dashboard_chart_panel(
        ws, "LEAD STATUS MIX", 16, 7, 35, 12,
        "Lead status distribution using the selected period, owner and source."
    )
    pipeline = BarChart()
    pipeline.type = "bar"
    pipeline.grouping = "clustered"
    pipeline.add_data(
        Reference(ws, min_col=16, min_row=1, max_row=21), titles_from_data=True
    )
    pipeline.set_categories(Reference(ws, min_col=14, min_row=2, max_row=21))
    # In a horizontal bar chart, the category axis is vertical (x_axis in OOXML)
    # and the numeric value axis is horizontal (y_axis).
    pipeline.x_axis.title = "Deal stage"
    pipeline.y_axis.title = "Open deal value"
    if pipeline.ser:
        pipeline.ser[0].cat = AxDataSource(strRef=StrRef(f="'Dashboard'!$N$2:$N$21"))
    style_chart(pipeline, "Open pipeline by stage", width=12.5, height=7.2)
    pipeline.visible_cells_only = False
    ws.add_chart(pipeline, left_panel["chart_anchor"])

    lead_chart = DoughnutChart()
    lead_chart.add_data(
        Reference(ws, min_col=19, min_row=1, max_row=21), titles_from_data=True
    )
    lead_chart.set_categories(Reference(ws, min_col=18, min_row=2, max_row=21))
    if lead_chart.ser:
        lead_chart.ser[0].cat = AxDataSource(strRef=StrRef(f="'Dashboard'!$R$2:$R$21"))
    lead_chart.holeSize = 62
    lead_chart.dataLabels = DataLabelList()
    lead_chart.dataLabels.showPercent = True
    style_chart(lead_chart, "Lead status mix", width=12.5, height=7.2)
    lead_chart.visible_cells_only = False
    ws.add_chart(lead_chart, right_panel["chart_anchor"])

    actions = dashboard_insight_panel(
        ws, "ATTENTION & NEXT ACTIONS", 37, 1, 12,
        [
            ("OVERDUE TASKS", "Open tasks with a due date before today."),
            ("TASKS DUE TODAY", "Open tasks scheduled for today."),
            ("DEALS WITHOUT NEXT STEP", "Open deals that need a documented next action."),
            ("STALE DEALS", "Open deals not updated in the last 30 days."),
        ],
    )
    action_rows = actions["items"]
    action_formulas = {
        "OVERDUE TASKS": "=J12",
        "TASKS DUE TODAY": (
            '=COUNTIFS(\'Follow-ups & Tasks\'!$B$6:$B$505,"<>",'
            '\'Follow-ups & Tasks\'!$H$6:$H$505,TODAY(),'
            '\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Completed",'
            '\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Cancelled",'
            '\'Follow-ups & Tasks\'!$E$6:$E$505,"<>",'
            '\'Follow-ups & Tasks\'!$J$6:$J$505,' + owner_criterion + ')'
        ),
        "DEALS WITHOUT NEXT STEP": (
            '=COUNTIFS(\'Deals & Pipeline\'!$B$6:$B$505,"<>",'
            '\'Deals & Pipeline\'!$H$6:$H$505,"<>",'
            '\'Deals & Pipeline\'!$H$6:$H$505,"<>Closed Won",'
            '\'Deals & Pipeline\'!$H$6:$H$505,"<>Closed Lost",'
            '\'Deals & Pipeline\'!$O$6:$O$505,"",'
            '\'Deals & Pipeline\'!$G$6:$G$505,' + owner_criterion + ','
            '\'Deals & Pipeline\'!$H$6:$H$505,' + stage_criterion + ')'
        ),
        "STALE DEALS": (
            '=COUNTIFS(\'Deals & Pipeline\'!$B$6:$B$505,"<>",'
            '\'Deals & Pipeline\'!$H$6:$H$505,"<>",'
            '\'Deals & Pipeline\'!$H$6:$H$505,"<>Closed Won",'
            '\'Deals & Pipeline\'!$H$6:$H$505,"<>Closed Lost",'
            '\'Deals & Pipeline\'!$P$6:$P$505,">0",'
            '\'Deals & Pipeline\'!$P$6:$P$505,"<"&TODAY()-30,'
            '\'Deals & Pipeline\'!$G$6:$G$505,' + owner_criterion + ','
            '\'Deals & Pipeline\'!$H$6:$H$505,' + stage_criterion + ')'
        ),
    }
    for label, row in action_rows.items():
        ws.cell(row, 3, action_formulas[label])
        ws.cell(row, 3).font = Font(name="Aptos Display", size=13, bold=True, color=NAVY)
        ws.cell(row, 3).fill = solid(PALE)
        ws.cell(row, 3).number_format = "0"
    ws.merge_cells("A43:L43")
    ws["A43"] = (
        "FILTER SCOPE: Period affects Leads Added, Lead Status Mix and Won Deal Value by Actual Close Date. "
        "Active Customers and pipeline KPIs are current-state snapshots. Owner affects applicable records; "
        "Lead Source affects lead measures; Deal Stage affects pipeline measures. Task counts are current."
    )
    style_note(ws["A43"])
    for col in range(1, 13):
        ws.column_dimensions[get_column_letter(col)].width = 14
    ws.freeze_panes = "A7"
    configure_print_layout(
        ws, orientation="landscape", repeat_rows="1:5",
        print_area="A1:L43", fit_to_width=1, fit_to_height=1,
    )

def build_reports(wb):
    ws = wb["Reports"]
    title(ws, "MANAGEMENT REPORTS",
          "Consistent, formula-driven summaries from the CRM registers.", 6)
    blocks = [
        ("LEAD SUMMARY", [
            ("Total Leads",
             '=COUNTIFS(Leads!$C$6:$C$305,"<>")+COUNTIFS(Leads!$C$6:$C$305,"",Leads!$D$6:$D$305,"<>")+COUNTIFS(Leads!$C$6:$C$305,"",Leads!$D$6:$D$305,"",Leads!$F$6:$F$305,"<>")+COUNTIFS(Leads!$C$6:$C$305,"",Leads!$D$6:$D$305,"",Leads!$F$6:$F$305,"",Leads!$G$6:$G$305,"<>")', "0"),
            ("Qualified Leads", '=COUNTIF(Leads!$L$6:$L$305,"Qualified")', "0"),
            ("Converted Leads", '=COUNTIF(Leads!$L$6:$L$305,"Converted")', "0"),
            ("Lost Leads", '=COUNTIF(Leads!$L$6:$L$305,"Lost")', "0"),
        ]),
        ("DEAL SUMMARY", [
            ("Total Deals", '=COUNTIF(\'Deals & Pipeline\'!$B$6:$B$505,"<>")', "0"),
            ("Won Deals", '=COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$B$6:$B$505,"<>",\'Deals & Pipeline\'!$M$6:$M$505,">0")', "0"),
            ("Lost Deals", '=COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Lost",\'Deals & Pipeline\'!$B$6:$B$505,"<>",\'Deals & Pipeline\'!$M$6:$M$505,">0")', "0"),
            ("Win Rate", '=IFERROR(B13/(B13+B14),0)', "0.0%"),
        ]),
        ("ACTIVITY & TASK SUMMARY", [
            ("Completed Activities", '=COUNTIFS(Activities!$E$6:$E$1005,"<>",Activities!$G$6:$G$1005,"Completed",Activities!$B$6:$B$1005,">0")', "0"),
            ("Open Tasks",
             '=COUNTIFS(\'Follow-ups & Tasks\'!$B$6:$B$505,"<>",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Completed",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Cancelled",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>")', "0"),
            ("Overdue Tasks",
             '=COUNTIFS(\'Follow-ups & Tasks\'!$B$6:$B$505,"<>",\'Follow-ups & Tasks\'!$H$6:$H$505,">0",\'Follow-ups & Tasks\'!$H$6:$H$505,"<"&TODAY(),\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Completed",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Cancelled",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>")', "0"),
            ("Task Completion",
             '=IFERROR(COUNTIFS(\'Follow-ups & Tasks\'!$B$6:$B$505,"<>",\'Follow-ups & Tasks\'!$E$6:$E$505,"Completed")/COUNTIF(\'Follow-ups & Tasks\'!$B$6:$B$505,"<>"),0)', "0.0%"),
        ]),
    ]
    row = 4
    for section, items in blocks:
        section_heading(ws, row, 1, 4, section, color=PALETTE["teal"])
        row += 1
        for label, formula, number_format in items:
            ws.cell(row, 1, label)
            ws.cell(row, 1).font = Font(name="Aptos", size=10, bold=True, color=NAVY)
            value = ws.cell(row, 2, formula)
            style_formula_cell(value)
            value.number_format = number_format
            row += 1
        row += 2
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 22
    for col in "CDEF":
        ws.column_dimensions[col].width = 15
    configure_print_layout(
        ws, orientation="portrait", repeat_rows="1:2",
        print_area=f"A1:F{row - 1}", fit_to_width=1, fit_to_height=1,
    )

def build_import(wb):
 ws=wb["Import & Validation"]
 title(ws,"IMPORT & VALIDATION STAGING","Stage external rows, review field checks and possible duplicates, then manually copy accepted data. No automatic import or record saving.",12)
 headers=["Import Batch","Entity Type","External ID","Record Name","Email","Phone","Company","Status","Required Fields Check","Duplicate Check","Review Result","Reviewer Notes"]
 first,last=table(ws,"tblImportStaging",headers,[],100)
 for r in range(first,last+1):
  ws.cell(r,9,f'=IF(COUNTA(A{r}:H{r})=0,"",IF(B{r}="","MISSING ENTITY TYPE",IF(D{r}="","MISSING RECORD NAME",IF(AND(OR(B{r}="Lead",B{r}="Customer",B{r}="Contact"),E{r}="",F{r}="",G{r}=""),"MISSING CONTACT DETAIL","READY TO REVIEW"))))')
  ws.cell(r,10,f'=IF(COUNTA(A{r}:H{r})=0,"",IF(AND(C{r}<>"",COUNTIF($C$6:$C$105,C{r})>1),"DUPLICATE IN BATCH",IF(OR(AND(B{r}="Lead",E{r}<>"",COUNTIF(Leads!$G$6:$G$305,E{r})>0),AND(B{r}="Customer",E{r}<>"",COUNTIF(Customers!$I$6:$I$305,E{r})>0),AND(B{r}="Contact",E{r}<>"",COUNTIF(Contacts!$F$6:$F$505,E{r})>0),AND(B{r}="Deal",D{r}<>"",COUNTIF(\'Deals & Pipeline\'!$B$6:$B$505,D{r})>0),AND(B{r}="Activity",D{r}<>"",COUNTIF(Activities!$E$6:$E$1005,D{r})>0),AND(B{r}="Task",D{r}<>"",COUNTIF(\'Follow-ups & Tasks\'!$B$6:$B$505,D{r})>0)),"POSSIBLE EXISTING MATCH","CHECK REGISTER")))')
  ws.cell(r,11,f'=IF(COUNTA(A{r}:H{r})=0,"",IF(I{r}<>"READY TO REVIEW","FIX REQUIRED",IF(OR(J{r}="DUPLICATE IN BATCH",J{r}="POSSIBLE EXISTING MATCH"),"POSSIBLE DUPLICATE - REVIEW","MANUAL REVIEW - NOT IMPORTED")))')
 dv=DataValidation(type="list",formula1='"Lead,Customer,Contact,Deal,Activity,Task"',allow_blank=True)
 dv.showErrorMessage=True; dv.errorTitle="Choose an entity type"; dv.error="Select a supported entity type from the list."
 ws.add_data_validation(dv); dv.add(f"B{first}:B{last}")
 ws.conditional_formatting.add(f"I{first}:I{last}",FormulaRule(formula=[f'AND(I{first}<>"",I{first}<>"READY TO REVIEW")'],fill=solid(RED)))
 ws.conditional_formatting.add(f"J{first}:J{last}",FormulaRule(formula=[f'OR(J{first}="DUPLICATE IN BATCH",J{first}="POSSIBLE EXISTING MATCH")'],fill=solid(RED)))
 ws.conditional_formatting.add(f"K{first}:K{last}",FormulaRule(formula=[f'K{first}="MANUAL REVIEW - NOT IMPORTED"'],fill=solid(PALE)))
 ws.column_dimensions["D"].width=24; ws.column_dimensions["L"].width=32
 ws.column_dimensions["I"].width=25; ws.column_dimensions["J"].width=27; ws.column_dimensions["K"].width=30

def build_instructions(wb):
 ws=wb["Instructions"]
 title(ws,"HOW TO USE YOUR CRM","A practical Excel-first CRM for small-business lead tracking, customer records, sales pipeline and follow-ups.",6)
 sections=[
 ("START HERE",[
  "Save a working copy before entering business data. The starter records are fictional.",
  "Yellow cells are editable inputs. Grey cells are preassigned IDs. Calculated cells use the formula style and should not be overwritten.",
  "Red highlights identify incomplete required information, missing relationships, invalid stage/close-date combinations or duplicate Settings options."
 ]),
 ("DAILY WORKFLOW",[
  "1. Add prospects in Leads. Enter at least one identifying detail, then choose Lead Source, Lead Owner and Status.",
  "2. When a prospect converts, create a Customers record, enter its Customer ID on the lead, set Status to Converted and enter Conversion Date.",
  "3. Add people in Contacts and link each contact to a Customer ID.",
  "4. Create Deals linked to a Lead ID or Customer ID. Choose a Deal Owner and Deal Stage. Stage Probability and Weighted Forecast Value calculate automatically.",
  "5. Record calls, emails and meetings in Activities. Link each activity to at least one Lead, Customer or Deal.",
  "6. Create actions in Follow-ups & Tasks. Enter a title, status, assigned owner and due date where appropriate. Update Last Completed Date when a task is completed.",
  "7. Review Dashboard, Reports and Sales Targets regularly."
 ]),
 ("DASHBOARD & KPI DEFINITIONS",[
  "Dashboard filters: Reporting Period, Owner, Lead Source and Deal Stage. Reporting Period filters Leads Added and Lead Status Mix by Date Added, and Won Deal Value by Actual Close Date. Active Customers and pipeline measures are current-state snapshots and are not period-filtered.",
  "Owner filters applicable lead, customer, deal and task measures. Lead Source filters lead measures. Deal Stage filters pipeline measures and deal-attention cards. Overdue and due-today counts are current operational measures, not historical-period counts.",
  "Active Customers counts Active customer rows only when at least one identifying field (name, company, email or phone) is present. Open Deals and Open Pipeline include only stages configured in both the Deal Stage list and Stage Probability table. Unrecognized pasted stage text is excluded from pipeline KPIs and charts.", 
  "Weighted Forecast applies the configured probability to each open deal. Won Deal Value is the recorded value of Closed Won deals with an Actual Close Date; it is not cash collected or accounting revenue.",
  "Win Rate is Won Deals divided by Won plus Lost Deals. Closed deals without an Actual Close Date are not included in the report win-rate calculation.",
  "Reporting Currency Code appears in the Dashboard subtitle. Values remain numeric; change the code in Settings to identify the currency used in the workbook."
 ]),
 ("SETTINGS & CUSTOM OPTIONS",[
  "Edit dropdown options in the Settings list columns G onward. The Allowed Values column is an automatic preview. Avoid duplicate option names; duplicates are highlighted.",
  "To add a Deal Stage, add its name to the Deal Stage option list and add the same name with a probability from 0% to 100% in the Stage Probability table A40:B59. Both entries are required for the stage to appear in charts and weighted forecasts.",
  "Task statuses may be customized. Any nonblank task status other than Completed or Cancelled is treated as open. Blank task statuses are ignored by follow-up, open-task and overdue calculations.",
  "Settings Default Report Period controls the Dashboard's initial period selection. Supported choices are All Time, This Month, This Quarter and This Year."
 ]),
 ("SALES TARGETS",[
  "Choose Individual or Team scope. Individual targets include only Won Deals assigned to the selected Target Owner. Team targets include Won Deals with an assigned Deal Owner.",
  "Enter Period Start Date and Period End Date. The end date must not precede the start date. Sales Achievement and Target Status consider both Sales Target and Won Deals Target when each is provided."
 ]),
 ("IMPORT & VALIDATION",[
  "Import & Validation is a staging and review area only; it does not automatically import or save records into the registers.",
  "Required-field checks are entity-specific. Duplicate checks compare external IDs within the staging batch and look for possible email/name matches in existing registers.",
  "Review every possible match manually. After review, copy accepted rows into the correct register and let the CRM assign its preassigned ID."
 ]),
 ("IMPORTANT ID & DATA RULES",[
  "Each register row has a preassigned fixed ID. Never edit, clear or reuse it, and do not delete physical register rows. To retire a record, clear only its non-ID fields and leave the ID reserved.",
  "ID dropdowns contain the reserved ID sequence, so confirm that a linked record has actually been entered. Duplicate-ID validation blocks ordinary typed duplicates; paste operations may bypass it, so red highlighting is the repair warning.",
  "Use one row per record. Do not paste over calculated columns. A Deal, Activity or Task should have its appropriate primary Lead, Customer or Deal relationship; secondary links do not replace the primary relationship."
 ]),
 ("CAPACITY & COMPATIBILITY",[
  "Fixed capacity: Leads 300; Customers 300; Contacts 500; Deals 500; Activities 1,000; Tasks 500; Sales Targets 100.",
  "Macro-free .xlsx designed for modern Microsoft Excel. LibreOffice recalculation is part of automated testing; check the final appearance and interactions in your Excel version. WPS is a secondary compatibility target and needs separate manual verification.",
  "This downloadable workbook is the current Excel workbook release; an Office Add-in and central record database are not implemented in this file. They remain separate future architecture work and must not be advertised as available until built and tested. This workbook alone does not provide cloud synchronization, multi-user permissions, background notifications or a mobile app."
 ]),
 ("SAMPLE DATA & PRIVACY",[
  "All starter records are fictional. Replace them after saving a clean copy.",
  "Keep confidential customer information private and share only with authorized people."
 ])]
 row=4
 for section,items in sections:
  ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=6)
  c=ws.cell(row,1,section); c.font=Font(bold=True,color=WHITE); c.fill=solid(TEAL)
  row+=1
  for item in items:
   ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=6)
   c=ws.cell(row,1,"• "+item)
   c.alignment=Alignment(wrap_text=True,vertical="top")
   c.font=Font(size=10,color=DARK)
   ws.row_dimensions[row].height=max(30,min(58,18+len(item)//78*14))
   row+=1
  row+=1
 ws.column_dimensions["A"].width=31
 for col in "BCDEF": ws.column_dimensions[col].width=18
 configure_print_layout(
  ws,orientation="portrait",repeat_rows="1:2",
  print_area=f"A1:F{row-1}",fit_to_width=1,fit_to_height=0
)

def add_integrity_warnings(wb):
    warnings = {
        "Leads": [
            ("J6:L305", 'AND(OR($C6<>"",$D6<>"",$F6<>"",$G6<>""),OR($J6="",$K6="",$L6=""))'),
            ("R6:S305", 'AND($L6="Converted",OR($R6="",$S6=""))'),
        ],
        "Customers": [
            ("M6:N305", 'AND(OR($D6<>"",$E6<>"",$G6<>"",$I6<>""),OR($M6="",$N6=""))'),
        ],
        "Contacts": [
            ("B6:B505", 'AND(OR($C6<>"",$D6<>"",$F6<>""),$B6="")'),
        ],
        "Deals & Pipeline": [
            ("D6:H505", 'AND($B6<>"",OR($G6="",$H6="",AND($D6="",$E6="")))'),
            ("M6:M505", 'AND(OR($H6="Closed Won",$H6="Closed Lost"),$M6="")'),
        ],
        "Activities": [
            ("B6:G1005", 'AND($E6<>"",OR($B6="",$G6=""))'),
            ("J6:L1005", 'AND($E6<>"",$J6="",$K6="",$L6="")'),
        ],
        "Follow-ups & Tasks": [
            ("E6:J505", 'AND($B6<>"",OR($E6="",$J6=""))'),
            ("K6:M505", 'AND($B6<>"",$K6="",$L6="",$M6="")'),
            ("O6:O505", 'AND($E6="Completed",$O6="")'),
        ],
        "Sales Targets": [
            ("C6:D105", 'AND($B6<>"",OR($C6="",$D6="",AND($D6="Individual",$C6="Team"),AND($D6="Team",$C6<>"Team")))'),
        ],
    }
    for sheet_name, rules in warnings.items():
        ws = wb[sheet_name]
        for cell_range, formula in rules:
            ws.conditional_formatting.add(
                cell_range, FormulaRule(formula=[formula], fill=solid(RED))
            )

    def add_nonnegative(sheet_name, cell_range, whole=False):
        ws = wb[sheet_name]
        dv = DataValidation(
            type="whole" if whole else "decimal",
            operator="greaterThanOrEqual", formula1="0", allow_blank=True
        )
        dv.showErrorMessage = True
        dv.errorStyle = "stop"
        dv.errorTitle = "Invalid numeric value"
        dv.error = "Enter zero or a positive number."
        ws.add_data_validation(dv)
        dv.add(cell_range)

    def add_date_order(sheet_name, cell_range, formula, message):
        ws = wb[sheet_name]
        dv = DataValidation(type="custom", formula1=formula, allow_blank=True)
        dv.showErrorMessage = True
        dv.errorStyle = "stop"
        dv.errorTitle = "Invalid date order"
        dv.error = message
        ws.add_data_validation(dv)
        dv.add(cell_range)

    add_nonnegative("Leads", "N6:N305")
    add_nonnegative("Deals & Pipeline", "J6:J505")
    add_nonnegative("Activities", "P6:P1005", whole=True)
    add_date_order(
        "Deals & Pipeline", "L6:L505",
        '=OR(L6="",F6="",L6>=F6)',
        "Expected Close Date must be on or after Date Created."
    )
    add_date_order(
        "Deals & Pipeline", "M6:M505",
        '=OR(M6="",F6="",M6>=F6)',
        "Actual Close Date must be on or after Date Created."
    )
    add_date_order(
        "Leads", "S6:S305",
        '=OR(S6="",B6="",S6>=B6)',
        "Conversion Date must be on or after Date Added."
    )
    add_date_order(
        "Customers", "L6:L305",
        '=OR(L6="",B6="",L6>=B6)',
        "Customer Since must be on or after Date Added."
    )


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
 targets=[["TGT-0001","Q4 2026 Revenue Target","Mina Shah","Individual","Quarterly",date(2026,10,1),date(2026,12,31),60000,3,None,None,None,None,None,None,date(2026,12,20)]]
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
    ws.cell(r,9,f'=IF(H{r}="","",IFERROR(VLOOKUP(H{r},Settings!$A$40:$B$59,2,FALSE),""))')
    ws.cell(r,11,f'=IF(OR(J{r}="",I{r}="",I{r}=0,H{r}="",H{r}="Closed Won",H{r}="Closed Lost"),"",J{r}*I{r})')
  if sheet=="Leads":
   for r in range(first,last+1):
    ws.cell(r,16,f'=IF(A{r}="","",IF(COUNTIFS(Activities!$J$6:$J$1005,A{r},Activities!$G$6:$G$1005,"Completed",Activities!$B$6:$B$1005,">0")=0,"",SUMPRODUCT(MAX((Activities!$J$6:$J$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)*Activities!$B$6:$B$1005))))')
    ws.cell(r,17,f'=IF(A{r}="","",IF(COUNTIFS(\'Follow-ups & Tasks\'!$K$6:$K$505,A{r},\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Completed",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Cancelled",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>",\'Follow-ups & Tasks\'!$H$6:$H$505,">0")=0,"",SUMPRODUCT(MIN(IF((\'Follow-ups & Tasks\'!$K$6:$K$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0),\'Follow-ups & Tasks\'!$H$6:$H$505,DATE(9999,12,31))))))')
  if sheet=="Customers":
   for r in range(first,last+1):
    ws.cell(r,15,f'=IF(A{r}="","",IF(COUNTIFS(Activities!$K$6:$K$1005,A{r},Activities!$G$6:$G$1005,"Completed",Activities!$B$6:$B$1005,">0")=0,"",SUMPRODUCT(MAX((Activities!$K$6:$K$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)*Activities!$B$6:$B$1005))))')
    ws.cell(r,16,f'=IF(A{r}="","",IF(COUNTIFS(\'Follow-ups & Tasks\'!$L$6:$L$505,A{r},\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Completed",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Cancelled",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>",\'Follow-ups & Tasks\'!$H$6:$H$505,">0")=0,"",SUMPRODUCT(MIN(IF((\'Follow-ups & Tasks\'!$L$6:$L$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0),\'Follow-ups & Tasks\'!$H$6:$H$505,DATE(9999,12,31))))))')
  if sheet=="Sales Targets":
   for r in range(first,last+1):
    owner_criteria=f'IF(D{r}="Individual",C{r},"<>")'
    ws.cell(r,10,f'=IF(B{r}="","",SUMIFS(\'Deals & Pipeline\'!$J$6:$J$505,\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r},\'Deals & Pipeline\'!$G$6:$G$505,{owner_criteria}))')
    ws.cell(r,11,f'=IF(B{r}="","",COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r},\'Deals & Pipeline\'!$G$6:$G$505,{owner_criteria}))')
    ws.cell(r,12,f'=IF(OR(B{r}="",H{r}=""),"",IFERROR(J{r}/H{r},0))')
    ws.cell(r,13,f'=IF(OR(B{r}="",H{r}=""),"",MAX(0,H{r}-J{r}))')
    ws.cell(r,14,f'=IF(OR(B{r}="",I{r}=""),"",MAX(0,I{r}-K{r}))')
    ws.cell(r,15,f'=IF(B{r}="","",IF(OR(F{r}="",G{r}=""),"Set Period",IF(F{r}>G{r},"Check Period",IF(AND(H{r}="",I{r}=""),"Set Target",IF(AND(OR(H{r}="",J{r}>=H{r}),OR(I{r}="",K{r}>=I{r})),"Achieved",IF(G{r}<TODAY(),"Period Ended","In Progress"))))))')
   date_order=DataValidation(type="custom",formula1='=OR(F6="",G6="",G6>=F6)',allow_blank=True)
   date_order.showErrorMessage=True; date_order.errorStyle="stop"; date_order.errorTitle="Invalid target period"; date_order.error="Period End Date must be on or after Period Start Date."
   ws.add_data_validation(date_order); date_order.add(f"G{first}:G{last}")
   sales_amount=DataValidation(type="decimal",operator="greaterThanOrEqual",formula1="0",allow_blank=True)
   sales_amount.showErrorMessage=True; sales_amount.errorTitle="Invalid sales target"; sales_amount.error="Enter zero or a positive amount."
   ws.add_data_validation(sales_amount); sales_amount.add(f"H{first}:H{last}")
   deal_count=DataValidation(type="whole",operator="greaterThanOrEqual",formula1="0",allow_blank=True)
   deal_count.showErrorMessage=True; deal_count.errorTitle="Invalid deal target"; deal_count.error="Enter zero or a positive whole number."
   ws.add_data_validation(deal_count); deal_count.add(f"I{first}:I{last}")
  if sheet=="Follow-ups & Tasks":
   ws.conditional_formatting.add(f"H{first}:H{last}",FormulaRule(formula=[f'AND(H{first}<TODAY(),H{first}<>"",E{first}<>"",E{first}<>"Completed",E{first}<>"Cancelled")'],fill=solid(RED)))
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
  "Customers":{"C":"lstLeadIDs"},
  "Contacts":{"B":"lstCustomerIDs"},
  "Deals & Pipeline":{"D":"lstLeadIDs","E":"lstCustomerIDs"},
  "Activities":{"J":"lstLeadIDs","K":"lstCustomerIDs","L":"lstDealIDs","M":"lstTaskIDs","N":"lstContactIDs"},
  "Follow-ups & Tasks":{"K":"lstLeadIDs","L":"lstCustomerIDs","M":"lstDealIDs","N":"lstActivityIDs"}}
 for sheet,cols in relationships.items():
  ws=wb[sheet]
  end={"Leads":305,"Customers":305,"Contacts":505,"Deals & Pipeline":505,"Activities":1005,"Follow-ups & Tasks":505}[sheet]
  for col,nm in cols.items():
   dv=DataValidation(type="list",formula1="="+nm,allow_blank=True); dv.showErrorMessage=True; dv.errorTitle="Invalid relationship"; dv.error="Choose an ID from the related register. Confirm the ID belongs to an entered record."; ws.add_data_validation(dv); dv.add(f"{col}6:{col}{end}")
 build_settings(wb); build_dashboard(wb); build_reports(wb); build_import(wb); build_instructions(wb)
 add_integrity_warnings(wb)
 apply_workbook_theme(wb, dashboard_sheets=["Dashboard"], data_sheets=list(HEADERS), report_sheets=["Reports"], guide_sheets=["Settings", "Import & Validation", "Instructions"])
 configure_print_layout(wb["Dashboard"], orientation="landscape", repeat_rows="1:5", print_area="A1:L43", fit_to_width=1, fit_to_height=1)
 configure_print_layout(wb["Reports"], orientation="portrait", repeat_rows="1:2", print_area="A1:F23", fit_to_width=1, fit_to_height=1)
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
 + owner_cell + '="All",1,--(Customers!$N$6:$N$305=
        ("OPEN DEALS", _countifs(
            deal_criteria + [
                ("'Deals & Pipeline'!$H$6:$H$505", '"<>Closed Won"'),
                ("'Deals & Pipeline'!$H$6:$H$505", '"<>Closed Lost"'),
                ("'Deals & Pipeline'!$H$6:$H$505", '"<>"'),
            ]
        ), "0"),
        ("OPEN PIPELINE", _sumifs(
            "'Deals & Pipeline'!$J$6:$J$505",
            deal_criteria + [
                ("'Deals & Pipeline'!$H$6:$H$505", '"<>Closed Won"'),
                ("'Deals & Pipeline'!$H$6:$H$505", '"<>Closed Lost"'),
                ("'Deals & Pipeline'!$H$6:$H$505", '"<>"'),
            ]
        ), '#,##0.00;[Red](#,##0.00);-'),
        ("WEIGHTED FORECAST", _sumifs(
            "'Deals & Pipeline'!$K$6:$K$505",
            deal_criteria + [
                ("'Deals & Pipeline'!$H$6:$H$505", '"<>Closed Won"'),
                ("'Deals & Pipeline'!$H$6:$H$505", '"<>Closed Lost"'),
                ("'Deals & Pipeline'!$H$6:$H$505", '"<>"'),
            ]
        ), '#,##0.00;[Red](#,##0.00);-'),
        ("WON REVENUE", _period_sumifs(
            "'Deals & Pipeline'!$J$6:$J$505",
            "'Deals & Pipeline'!$M$6:$M$505",
            [
                ("'Deals & Pipeline'!$G$6:$G$505", owner_criterion),
                ("'Deals & Pipeline'!$H$6:$H$505", '"Closed Won"'),
                ("'Deals & Pipeline'!$B$6:$B$505", '"<>"'),
            ], period_ref), '#,##0.00;[Red](#,##0.00);-'),
        ("OVERDUE TASKS", overdue_formula, "0"),
    ]

    positions = [
        ("A7:B7", "A8:B9"), ("D7:E7", "D8:E9"),
        ("G7:H7", "G8:H9"), ("J7:K7", "J8:K9"),
        ("A11:B11", "A12:B13"), ("D11:E11", "D12:E13"),
        ("G11:H11", "G12:H13"), ("J11:K11", "J12:K13"),
    ]
    for (label, formula, number_format), (label_range, value_range) in zip(kpis, positions):
        kpi_card(
            ws, label_range, value_range, label, formula,
            accent=PALETTE["teal"] if label in ("LEADS ADDED", "OPEN PIPELINE") else PALETTE["blue"],
            number_format=number_format,
        )

    # Chart source tables stay in hidden columns on this sheet.
    for col in range(14, 20):
        ws.column_dimensions[get_column_letter(col)].hidden = True
    for cell, value in zip(("N1", "O1", "P1"), ("Stage", "Deal Count", "Deal Value")):
        ws[cell] = value
    for idx in range(20):
        row = idx + 2
        settings_row = idx + 40
        ws.cell(row, 14, f'=IF(Settings!A{settings_row}="","",Settings!A{settings_row})')
        stage_ref = f"N{row}"
        stage_criteria = [
            ("'Deals & Pipeline'!$H$6:$H$505", stage_ref),
            ("'Deals & Pipeline'!$G$6:$G$505", owner_criterion),
            ("'Deals & Pipeline'!$H$6:$H$505", stage_criterion),
            ("'Deals & Pipeline'!$B$6:$B$505", '"<>"'),
            ("'Deals & Pipeline'!$H$6:$H$505", '"<>Closed Won"'),
            ("'Deals & Pipeline'!$H$6:$H$505", '"<>Closed Lost"'),
        ]
        stage_count = _countifs(stage_criteria)
        stage_value = _sumifs(
            "'Deals & Pipeline'!$J$6:$J$505", stage_criteria
        )
        ws.cell(row, 15, f'=IF({stage_ref}="","",{stage_count[1:]})')
        ws.cell(row, 16, f'=IF({stage_ref}="","",{stage_value[1:]})')

    for cell, value in zip(("R1", "S1"), ("Lead Status", "Lead Count")):
        ws[cell] = value
    status_col = get_column_letter(7 + list(OPTIONS).index("Status"))
    for idx in range(20):
        row = idx + 2
        settings_row = idx + 6
        ws.cell(row, 18, f'=IF(Settings!{status_col}{settings_row}="","",Settings!{status_col}{settings_row})')
        status_formula = _period_countifs(
            "Leads!$B$6:$B$305",
            [
                ("Leads!$L$6:$L$305", f"R{row}"),
                ("Leads!$K$6:$K$305", owner_criterion),
                ("Leads!$J$6:$J$305", source_criterion),
            ],
            period_ref,
        )
        ws.cell(row, 19, f'=IF(R{row}="","",{status_formula[1:]})')

    left_panel = dashboard_chart_panel(
        ws, "SALES PIPELINE BY STAGE", 16, 1, 35, 6,
        "Current open deal value by configured stage and selected filters."
    )
    right_panel = dashboard_chart_panel(
        ws, "LEAD STATUS MIX", 16, 7, 35, 12,
        "Lead status distribution using the selected period, owner and source."
    )
    pipeline = BarChart()
    pipeline.type = "bar"
    pipeline.grouping = "clustered"
    pipeline.add_data(
        Reference(ws, min_col=16, min_row=1, max_row=21), titles_from_data=True
    )
    pipeline.set_categories(Reference(ws, min_col=14, min_row=2, max_row=21))
    pipeline.y_axis.title = "Deal stage"
    pipeline.x_axis.title = "Open deal value"
    style_chart(pipeline, "Open pipeline by stage", width=7, height=5.2)
    pipeline.visible_cells_only = False
    ws.add_chart(pipeline, left_panel["chart_anchor"])

    lead_chart = DoughnutChart()
    lead_chart.add_data(
        Reference(ws, min_col=19, min_row=1, max_row=21), titles_from_data=True
    )
    lead_chart.set_categories(Reference(ws, min_col=18, min_row=2, max_row=21))
    lead_chart.holeSize = 62
    lead_chart.dataLabels = DataLabelList()
    lead_chart.dataLabels.showPercent = True
    style_chart(lead_chart, "Lead status mix", width=7, height=5.2)
    lead_chart.visible_cells_only = False
    ws.add_chart(lead_chart, right_panel["chart_anchor"])

    actions = dashboard_insight_panel(
        ws, "ATTENTION & NEXT ACTIONS", 37, 1, 12,
        [
            ("OVERDUE TASKS", "Open tasks with a due date before today."),
            ("TASKS DUE TODAY", "Open tasks scheduled for today."),
            ("DEALS WITHOUT NEXT STEP", "Open deals that need a documented next action."),
            ("STALE DEALS", "Open deals not updated in the last 30 days."),
        ],
    )
    action_rows = actions["items"]
    action_formulas = {
        "OVERDUE TASKS": "=J12",
        "TASKS DUE TODAY": (
            '=COUNTIFS(\'Follow-ups & Tasks\'!$B$6:$B$505,"<>",'
            '\'Follow-ups & Tasks\'!$H$6:$H$505,TODAY(),'
            '\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Completed",'
            '\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Cancelled",'
            '\'Follow-ups & Tasks\'!$E$6:$E$505,"<>",'
            '\'Follow-ups & Tasks\'!$J$6:$J$505,' + owner_criterion + ')'
        ),
        "DEALS WITHOUT NEXT STEP": (
            '=COUNTIFS(\'Deals & Pipeline\'!$B$6:$B$505,"<>",'
            '\'Deals & Pipeline\'!$H$6:$H$505,"<>",'
            '\'Deals & Pipeline\'!$H$6:$H$505,"<>Closed Won",'
            '\'Deals & Pipeline\'!$H$6:$H$505,"<>Closed Lost",'
            '\'Deals & Pipeline\'!$O$6:$O$505,"",'
            '\'Deals & Pipeline\'!$G$6:$G$505,' + owner_criterion + ','
            '\'Deals & Pipeline\'!$H$6:$H$505,' + stage_criterion + ')'
        ),
        "STALE DEALS": (
            '=COUNTIFS(\'Deals & Pipeline\'!$B$6:$B$505,"<>",'
            '\'Deals & Pipeline\'!$H$6:$H$505,"<>",'
            '\'Deals & Pipeline\'!$H$6:$H$505,"<>Closed Won",'
            '\'Deals & Pipeline\'!$H$6:$H$505,"<>Closed Lost",'
            '\'Deals & Pipeline\'!$P$6:$P$505,">0",'
            '\'Deals & Pipeline\'!$P$6:$P$505,"<"&TODAY()-30,'
            '\'Deals & Pipeline\'!$G$6:$G$505,' + owner_criterion + ','
            '\'Deals & Pipeline\'!$H$6:$H$505,' + stage_criterion + ')'
        ),
    }
    for label, row in action_rows.items():
        ws.cell(row, 3, action_formulas[label])
        ws.cell(row, 3).font = Font(name="Aptos Display", size=13, bold=True, color=NAVY)
        ws.cell(row, 3).fill = solid(PALE)
        ws.cell(row, 3).number_format = "0"
    ws.merge_cells("A43:L43")
    ws["A43"] = (
        "FILTER SCOPE: Period affects leads, customers, pipeline and won revenue; "
        "Owner affects applicable records; Lead Source affects lead measures; "
        "Deal Stage affects pipeline measures. Operational task counts are current."
    )
    style_note(ws["A43"])
    for col in range(1, 13):
        ws.column_dimensions[get_column_letter(col)].width = 14
    ws.freeze_panes = "A7"
    configure_print_layout(
        ws, orientation="landscape", repeat_rows="1:5",
        print_area="A1:L43", fit_to_width=1, fit_to_height=1,
    )

def build_reports(wb):
    ws = wb["Reports"]
    title(ws, "MANAGEMENT REPORTS",
          "Consistent, formula-driven summaries from the CRM registers.", 6)
    blocks = [
        ("LEAD SUMMARY", [
            ("Total Leads",
             '=COUNTIFS(Leads!$C$6:$C$305,"<>")+COUNTIFS(Leads!$C$6:$C$305,"",Leads!$D$6:$D$305,"<>")+COUNTIFS(Leads!$C$6:$C$305,"",Leads!$D$6:$D$305,"",Leads!$F$6:$F$305,"<>")+COUNTIFS(Leads!$C$6:$C$305,"",Leads!$D$6:$D$305,"",Leads!$F$6:$F$305,"",Leads!$G$6:$G$305,"<>")', "0"),
            ("Qualified Leads", '=COUNTIF(Leads!$L$6:$L$305,"Qualified")', "0"),
            ("Converted Leads", '=COUNTIF(Leads!$L$6:$L$305,"Converted")', "0"),
            ("Lost Leads", '=COUNTIF(Leads!$L$6:$L$305,"Lost")', "0"),
        ]),
        ("DEAL SUMMARY", [
            ("Total Deals", '=COUNTIF(\'Deals & Pipeline\'!$B$6:$B$505,"<>")', "0"),
            ("Won Deals", '=COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$B$6:$B$505,"<>",\'Deals & Pipeline\'!$M$6:$M$505,">0")', "0"),
            ("Lost Deals", '=COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Lost",\'Deals & Pipeline\'!$B$6:$B$505,"<>",\'Deals & Pipeline\'!$M$6:$M$505,">0")', "0"),
            ("Win Rate", '=IFERROR(B13/(B13+B14),0)', "0.0%"),
        ]),
        ("ACTIVITY & TASK SUMMARY", [
            ("Completed Activities", '=COUNTIFS(Activities!$E$6:$E$1005,"<>",Activities!$G$6:$G$1005,"Completed",Activities!$B$6:$B$1005,">0")', "0"),
            ("Open Tasks",
             '=COUNTIFS(\'Follow-ups & Tasks\'!$B$6:$B$505,"<>",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Completed",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Cancelled",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>")', "0"),
            ("Overdue Tasks",
             '=COUNTIFS(\'Follow-ups & Tasks\'!$B$6:$B$505,"<>",\'Follow-ups & Tasks\'!$H$6:$H$505,">0",\'Follow-ups & Tasks\'!$H$6:$H$505,"<"&TODAY(),\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Completed",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Cancelled",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>")', "0"),
            ("Task Completion",
             '=IFERROR(COUNTIFS(\'Follow-ups & Tasks\'!$B$6:$B$505,"<>",\'Follow-ups & Tasks\'!$E$6:$E$505,"Completed")/COUNTIF(\'Follow-ups & Tasks\'!$B$6:$B$505,"<>"),0)', "0.0%"),
        ]),
    ]
    row = 4
    for section, items in blocks:
        section_heading(ws, row, 1, 4, section, color=PALETTE["teal"])
        row += 1
        for label, formula, number_format in items:
            ws.cell(row, 1, label)
            ws.cell(row, 1).font = Font(name="Aptos", size=10, bold=True, color=NAVY)
            value = ws.cell(row, 2, formula)
            style_formula_cell(value)
            value.number_format = number_format
            row += 1
        row += 2
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 22
    for col in "CDEF":
        ws.column_dimensions[col].width = 15
    configure_print_layout(
        ws, orientation="portrait", repeat_rows="1:2",
        print_area=f"A1:F{row - 1}", fit_to_width=1, fit_to_height=1,
    )

def build_import(wb):
 ws=wb["Import & Validation"]
 title(ws,"IMPORT & VALIDATION STAGING","Stage external rows, review field checks and possible duplicates, then manually copy accepted data. No automatic import or record saving.",12)
 headers=["Import Batch","Entity Type","External ID","Record Name","Email","Phone","Company","Status","Required Fields Check","Duplicate Check","Review Result","Reviewer Notes"]
 first,last=table(ws,"tblImportStaging",headers,[],100)
 for r in range(first,last+1):
  ws.cell(r,9,f'=IF(COUNTA(A{r}:H{r})=0,"",IF(B{r}="","MISSING ENTITY TYPE",IF(D{r}="","MISSING RECORD NAME",IF(AND(OR(B{r}="Lead",B{r}="Customer",B{r}="Contact"),E{r}="",F{r}="",G{r}=""),"MISSING CONTACT DETAIL","READY TO REVIEW"))))')
  ws.cell(r,10,f'=IF(COUNTA(A{r}:H{r})=0,"",IF(AND(C{r}<>"",COUNTIF($C$6:$C$105,C{r})>1),"DUPLICATE IN BATCH",IF(OR(AND(B{r}="Lead",E{r}<>"",COUNTIF(Leads!$G$6:$G$305,E{r})>0),AND(B{r}="Customer",E{r}<>"",COUNTIF(Customers!$I$6:$I$305,E{r})>0),AND(B{r}="Contact",E{r}<>"",COUNTIF(Contacts!$F$6:$F$505,E{r})>0),AND(B{r}="Deal",D{r}<>"",COUNTIF(\'Deals & Pipeline\'!$B$6:$B$505,D{r})>0),AND(B{r}="Activity",D{r}<>"",COUNTIF(Activities!$E$6:$E$1005,D{r})>0),AND(B{r}="Task",D{r}<>"",COUNTIF(\'Follow-ups & Tasks\'!$B$6:$B$505,D{r})>0)),"POSSIBLE EXISTING MATCH","CHECK REGISTER")))')
  ws.cell(r,11,f'=IF(COUNTA(A{r}:H{r})=0,"",IF(I{r}<>"READY TO REVIEW","FIX REQUIRED",IF(OR(J{r}="DUPLICATE IN BATCH",J{r}="POSSIBLE EXISTING MATCH"),"POSSIBLE DUPLICATE - REVIEW","MANUAL REVIEW - NOT IMPORTED")))')
 dv=DataValidation(type="list",formula1='"Lead,Customer,Contact,Deal,Activity,Task"',allow_blank=True)
 dv.showErrorMessage=True; dv.errorTitle="Choose an entity type"; dv.error="Select a supported entity type from the list."
 ws.add_data_validation(dv); dv.add(f"B{first}:B{last}")
 ws.conditional_formatting.add(f"I{first}:I{last}",FormulaRule(formula=[f'AND(I{first}<>"",I{first}<>"READY TO REVIEW")'],fill=solid(RED)))
 ws.conditional_formatting.add(f"J{first}:J{last}",FormulaRule(formula=[f'OR(J{first}="DUPLICATE IN BATCH",J{first}="POSSIBLE EXISTING MATCH")'],fill=solid(RED)))
 ws.conditional_formatting.add(f"K{first}:K{last}",FormulaRule(formula=[f'K{first}="MANUAL REVIEW - NOT IMPORTED"'],fill=solid(PALE)))
 ws.column_dimensions["D"].width=24; ws.column_dimensions["L"].width=32
 ws.column_dimensions["I"].width=25; ws.column_dimensions["J"].width=27; ws.column_dimensions["K"].width=30

def build_instructions(wb):
 ws=wb["Instructions"]
 title(ws,"HOW TO USE YOUR CRM","A practical Excel-first CRM for small-business lead tracking, customer records, sales pipeline and follow-ups.",6)
 sections=[
 ("START HERE",[
  "Save a working copy before entering business data. The starter records are fictional.",
  "Yellow cells are editable inputs. Grey cells are preassigned IDs. Calculated cells use the formula style and should not be overwritten.",
  "Red highlights identify incomplete required information, missing relationships, invalid stage/close-date combinations or duplicate Settings options."
 ]),
 ("DAILY WORKFLOW",[
  "1. Add prospects in Leads. Enter at least one identifying detail, then choose Lead Source, Lead Owner and Status.",
  "2. When a prospect converts, create a Customers record, enter its Customer ID on the lead, set Status to Converted and enter Conversion Date.",
  "3. Add people in Contacts and link each contact to a Customer ID.",
  "4. Create Deals linked to a Lead ID or Customer ID. Choose a Deal Owner and Deal Stage. Stage Probability and Weighted Forecast Value calculate automatically.",
  "5. Record calls, emails and meetings in Activities. Link each activity to at least one Lead, Customer or Deal.",
  "6. Create actions in Follow-ups & Tasks. Enter a title, status, assigned owner and due date where appropriate. Update Last Completed Date when a task is completed.",
  "7. Review Dashboard, Reports and Sales Targets regularly."
 ]),
 ("DASHBOARD & KPI DEFINITIONS",[
  "Dashboard filters: Reporting Period, Owner, Lead Source and Deal Stage. Reporting Period filters Leads Added and Lead Status Mix by Date Added, and Won Revenue by Actual Close Date. Active Customers and pipeline measures are current-state snapshots and are not period-filtered.",
  "Owner filters applicable lead, customer, deal and task measures. Lead Source filters lead measures. Deal Stage filters pipeline measures and deal-attention cards. Overdue and due-today counts are current operational measures, not historical-period counts.",
  "Open Pipeline includes named deals with a nonblank open stage. Weighted Forecast also requires a configured stage probability. Blank or unmapped stages are excluded from the forecast.",
  "Win Rate is Won Deals divided by Won plus Lost Deals. Closed deals without an Actual Close Date are not included in the report win-rate calculation.",
  "Reporting Currency Code appears in the Dashboard subtitle. Values remain numeric; change the code in Settings to identify the currency used in the workbook."
 ]),
 ("SETTINGS & CUSTOM OPTIONS",[
  "Edit dropdown options in the Settings list columns G onward. The Allowed Values column is an automatic preview. Avoid duplicate option names; duplicates are highlighted.",
  "To add a Deal Stage, add its name to the Deal Stage option list and add the same name with a probability from 0% to 100% in the Stage Probability table A40:B59. Both entries are required for the stage to appear in charts and weighted forecasts.",
  "Task statuses may be customized. Any nonblank task status other than Completed or Cancelled is treated as open. Blank task statuses are ignored by follow-up, open-task and overdue calculations.",
  "Settings Default Report Period controls the Dashboard's initial period selection. Supported choices are All Time, This Month, This Quarter and This Year."
 ]),
 ("SALES TARGETS",[
  "Choose Individual or Team scope. Individual targets include only Won Deals assigned to the selected Target Owner. Team targets include Won Deals with an assigned Deal Owner.",
  "Enter Period Start Date and Period End Date. The end date must not precede the start date. Sales Achievement and Target Status consider both Sales Target and Won Deals Target when each is provided."
 ]),
 ("IMPORT & VALIDATION",[
  "Import & Validation is a staging and review area only; it does not automatically import or save records into the registers.",
  "Required-field checks are entity-specific. Duplicate checks compare external IDs within the staging batch and look for possible email/name matches in existing registers.",
  "Review every possible match manually. After review, copy accepted rows into the correct register and let the CRM assign its preassigned ID."
 ]),
 ("IMPORTANT ID & DATA RULES",[
  "Each register row has a preassigned fixed ID. Never edit, clear or reuse it, and do not delete physical register rows. To retire a record, clear only its non-ID fields and leave the ID reserved.",
  "ID dropdowns contain the reserved ID sequence, so confirm that a linked record has actually been entered. Duplicate-ID validation blocks ordinary typed duplicates; paste operations may bypass it, so red highlighting is the repair warning.",
  "Use one row per record. Do not paste over calculated columns. A Deal, Activity or Task should have its appropriate primary Lead, Customer or Deal relationship; secondary links do not replace the primary relationship."
 ]),
 ("CAPACITY & COMPATIBILITY",[
  "Fixed capacity: Leads 300; Customers 300; Contacts 500; Deals 500; Activities 1,000; Tasks 500; Sales Targets 100.",
  "Macro-free .xlsx designed for modern Microsoft Excel. LibreOffice recalculation is part of automated testing; check the final appearance and interactions in your Excel version. WPS is a secondary compatibility target and needs separate manual verification.",
  "This release is a workbook-only CRM. It does not include cloud synchronization, multi-user permissions, an Office Add-in, a central database, background notifications or a mobile app."
 ]),
 ("SAMPLE DATA & PRIVACY",[
  "All starter records are fictional. Replace them after saving a clean copy.",
  "Keep confidential customer information private and share only with authorized people."
 ])]
 row=4
 for section,items in sections:
  ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=6)
  c=ws.cell(row,1,section); c.font=Font(bold=True,color=WHITE); c.fill=solid(TEAL)
  row+=1
  for item in items:
   ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=6)
   c=ws.cell(row,1,"• "+item)
   c.alignment=Alignment(wrap_text=True,vertical="top")
   c.font=Font(size=10,color=DARK)
   ws.row_dimensions[row].height=max(30,min(58,18+len(item)//78*14))
   row+=1
  row+=1
 ws.column_dimensions["A"].width=31
 for col in "BCDEF": ws.column_dimensions[col].width=18
 configure_print_layout(
  ws,orientation="portrait",repeat_rows="1:2",
  print_area=f"A1:F{row-1}",fit_to_width=1,fit_to_height=0
)

def add_integrity_warnings(wb):
    warnings = {
        "Leads": [
            ("J6:L305", 'AND(OR($C6<>"",$D6<>"",$F6<>"",$G6<>""),OR($J6="",$K6="",$L6=""))'),
            ("R6:S305", 'AND($L6="Converted",OR($R6="",$S6=""))'),
        ],
        "Customers": [
            ("M6:N305", 'AND(OR($D6<>"",$E6<>"",$G6<>"",$I6<>""),OR($M6="",$N6=""))'),
        ],
        "Contacts": [
            ("B6:B505", 'AND(OR($C6<>"",$D6<>"",$F6<>""),$B6="")'),
        ],
        "Deals & Pipeline": [
            ("D6:H505", 'AND($B6<>"",OR($G6="",$H6="",AND($D6="",$E6="")))'),
            ("M6:M505", 'AND(OR($H6="Closed Won",$H6="Closed Lost"),$M6="")'),
        ],
        "Activities": [
            ("B6:G1005", 'AND($E6<>"",OR($B6="",$G6=""))'),
            ("J6:L1005", 'AND($E6<>"",$J6="",$K6="",$L6="")'),
        ],
        "Follow-ups & Tasks": [
            ("E6:J505", 'AND($B6<>"",OR($E6="",$J6=""))'),
            ("K6:M505", 'AND($B6<>"",$K6="",$L6="",$M6="")'),
            ("O6:O505", 'AND($E6="Completed",$O6="")'),
        ],
        "Sales Targets": [
            ("C6:D105", 'AND($B6<>"",OR($C6="",$D6="",AND($D6="Individual",$C6="Team"),AND($D6="Team",$C6<>"Team")))'),
        ],
    }
    for sheet_name, rules in warnings.items():
        ws = wb[sheet_name]
        for cell_range, formula in rules:
            ws.conditional_formatting.add(
                cell_range, FormulaRule(formula=[formula], fill=solid(RED))
            )

    def add_nonnegative(sheet_name, cell_range, whole=False):
        ws = wb[sheet_name]
        dv = DataValidation(
            type="whole" if whole else "decimal",
            operator="greaterThanOrEqual", formula1="0", allow_blank=True
        )
        dv.showErrorMessage = True
        dv.errorStyle = "stop"
        dv.errorTitle = "Invalid numeric value"
        dv.error = "Enter zero or a positive number."
        ws.add_data_validation(dv)
        dv.add(cell_range)

    def add_date_order(sheet_name, cell_range, formula, message):
        ws = wb[sheet_name]
        dv = DataValidation(type="custom", formula1=formula, allow_blank=True)
        dv.showErrorMessage = True
        dv.errorStyle = "stop"
        dv.errorTitle = "Invalid date order"
        dv.error = message
        ws.add_data_validation(dv)
        dv.add(cell_range)

    add_nonnegative("Leads", "N6:N305")
    add_nonnegative("Deals & Pipeline", "J6:J505")
    add_nonnegative("Activities", "P6:P1005", whole=True)
    add_date_order(
        "Deals & Pipeline", "L6:L505",
        '=OR(L6="",F6="",L6>=F6)',
        "Expected Close Date must be on or after Date Created."
    )
    add_date_order(
        "Deals & Pipeline", "M6:M505",
        '=OR(M6="",F6="",M6>=F6)',
        "Actual Close Date must be on or after Date Created."
    )
    add_date_order(
        "Leads", "S6:S305",
        '=OR(S6="",B6="",S6>=B6)',
        "Conversion Date must be on or after Date Added."
    )
    add_date_order(
        "Customers", "L6:L305",
        '=OR(L6="",B6="",L6>=B6)',
        "Customer Since must be on or after Date Added."
    )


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
 targets=[["TGT-0001","Q4 2026 Revenue Target","Mina Shah","Individual","Quarterly",date(2026,10,1),date(2026,12,31),60000,3,None,None,None,None,None,None,date(2026,12,20)]]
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
    ws.cell(r,9,f'=IF(H{r}="","",IFERROR(VLOOKUP(H{r},Settings!$A$40:$B$59,2,FALSE),""))')
    ws.cell(r,11,f'=IF(OR(J{r}="",I{r}="",I{r}=0,H{r}="",H{r}="Closed Won",H{r}="Closed Lost"),"",J{r}*I{r})')
  if sheet=="Leads":
   for r in range(first,last+1):
    ws.cell(r,16,f'=IF(A{r}="","",IF(COUNTIFS(Activities!$J$6:$J$1005,A{r},Activities!$G$6:$G$1005,"Completed",Activities!$B$6:$B$1005,">0")=0,"",SUMPRODUCT(MAX((Activities!$J$6:$J$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)*Activities!$B$6:$B$1005))))')
    ws.cell(r,17,f'=IF(A{r}="","",IF(COUNTIFS(\'Follow-ups & Tasks\'!$K$6:$K$505,A{r},\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Completed",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Cancelled",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>",\'Follow-ups & Tasks\'!$H$6:$H$505,">0")=0,"",SUMPRODUCT(MIN(IF((\'Follow-ups & Tasks\'!$K$6:$K$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0),\'Follow-ups & Tasks\'!$H$6:$H$505,DATE(9999,12,31))))))')
  if sheet=="Customers":
   for r in range(first,last+1):
    ws.cell(r,15,f'=IF(A{r}="","",IF(COUNTIFS(Activities!$K$6:$K$1005,A{r},Activities!$G$6:$G$1005,"Completed",Activities!$B$6:$B$1005,">0")=0,"",SUMPRODUCT(MAX((Activities!$K$6:$K$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)*Activities!$B$6:$B$1005))))')
    ws.cell(r,16,f'=IF(A{r}="","",IF(COUNTIFS(\'Follow-ups & Tasks\'!$L$6:$L$505,A{r},\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Completed",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Cancelled",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>",\'Follow-ups & Tasks\'!$H$6:$H$505,">0")=0,"",SUMPRODUCT(MIN(IF((\'Follow-ups & Tasks\'!$L$6:$L$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0),\'Follow-ups & Tasks\'!$H$6:$H$505,DATE(9999,12,31))))))')
  if sheet=="Sales Targets":
   for r in range(first,last+1):
    owner_criteria=f'IF(D{r}="Individual",C{r},"<>")'
    ws.cell(r,10,f'=IF(B{r}="","",SUMIFS(\'Deals & Pipeline\'!$J$6:$J$505,\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r},\'Deals & Pipeline\'!$G$6:$G$505,{owner_criteria}))')
    ws.cell(r,11,f'=IF(B{r}="","",COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r},\'Deals & Pipeline\'!$G$6:$G$505,{owner_criteria}))')
    ws.cell(r,12,f'=IF(OR(B{r}="",H{r}=""),"",IFERROR(J{r}/H{r},0))')
    ws.cell(r,13,f'=IF(OR(B{r}="",H{r}=""),"",MAX(0,H{r}-J{r}))')
    ws.cell(r,14,f'=IF(OR(B{r}="",I{r}=""),"",MAX(0,I{r}-K{r}))')
    ws.cell(r,15,f'=IF(B{r}="","",IF(OR(F{r}="",G{r}=""),"Set Period",IF(F{r}>G{r},"Check Period",IF(AND(H{r}="",I{r}=""),"Set Target",IF(AND(OR(H{r}="",J{r}>=H{r}),OR(I{r}="",K{r}>=I{r})),"Achieved",IF(G{r}<TODAY(),"Period Ended","In Progress"))))))')
   date_order=DataValidation(type="custom",formula1='=OR(F6="",G6="",G6>=F6)',allow_blank=True)
   date_order.showErrorMessage=True; date_order.errorStyle="stop"; date_order.errorTitle="Invalid target period"; date_order.error="Period End Date must be on or after Period Start Date."
   ws.add_data_validation(date_order); date_order.add(f"G{first}:G{last}")
   sales_amount=DataValidation(type="decimal",operator="greaterThanOrEqual",formula1="0",allow_blank=True)
   sales_amount.showErrorMessage=True; sales_amount.errorTitle="Invalid sales target"; sales_amount.error="Enter zero or a positive amount."
   ws.add_data_validation(sales_amount); sales_amount.add(f"H{first}:H{last}")
   deal_count=DataValidation(type="whole",operator="greaterThanOrEqual",formula1="0",allow_blank=True)
   deal_count.showErrorMessage=True; deal_count.errorTitle="Invalid deal target"; deal_count.error="Enter zero or a positive whole number."
   ws.add_data_validation(deal_count); deal_count.add(f"I{first}:I{last}")
  if sheet=="Follow-ups & Tasks":
   ws.conditional_formatting.add(f"H{first}:H{last}",FormulaRule(formula=[f'AND(H{first}<TODAY(),H{first}<>"",E{first}<>"",E{first}<>"Completed",E{first}<>"Cancelled")'],fill=solid(RED)))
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
  "Customers":{"C":"lstLeadIDs"},
  "Contacts":{"B":"lstCustomerIDs"},
  "Deals & Pipeline":{"D":"lstLeadIDs","E":"lstCustomerIDs"},
  "Activities":{"J":"lstLeadIDs","K":"lstCustomerIDs","L":"lstDealIDs","M":"lstTaskIDs","N":"lstContactIDs"},
  "Follow-ups & Tasks":{"K":"lstLeadIDs","L":"lstCustomerIDs","M":"lstDealIDs","N":"lstActivityIDs"}}
 for sheet,cols in relationships.items():
  ws=wb[sheet]
  end={"Leads":305,"Customers":305,"Contacts":505,"Deals & Pipeline":505,"Activities":1005,"Follow-ups & Tasks":505}[sheet]
  for col,nm in cols.items():
   dv=DataValidation(type="list",formula1="="+nm,allow_blank=True); dv.showErrorMessage=True; dv.errorTitle="Invalid relationship"; dv.error="Choose an ID from the related register. Confirm the ID belongs to an entered record."; ws.add_data_validation(dv); dv.add(f"{col}6:{col}{end}")
 build_settings(wb); build_dashboard(wb); build_reports(wb); build_import(wb); build_instructions(wb)
 add_integrity_warnings(wb)
 apply_workbook_theme(wb, dashboard_sheets=["Dashboard"], data_sheets=list(HEADERS), report_sheets=["Reports"], guide_sheets=["Settings", "Import & Validation", "Instructions"])
 configure_print_layout(wb["Dashboard"], orientation="landscape", repeat_rows="1:5", print_area="A1:L43", fit_to_width=1, fit_to_height=1)
 configure_print_layout(wb["Reports"], orientation="portrait", repeat_rows="1:2", print_area="A1:F23", fit_to_width=1, fit_to_height=1)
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
 + owner_cell + '))*'
            '--(((Customers!$D$6:$D$305<>"")+(Customers!$E$6:$E$305<>"")+'
            '(Customers!$G$6:$G$305<>"")+(Customers!$I$6:$I$305<>"")+'
            '(Customers!$J$6:$J$305<>""))>0))'
        ), "0"),
        ("OPEN DEALS", _countifs(
            deal_criteria + [
                ("'Deals & Pipeline'!$H$6:$H$505", '"<>Closed Won"'),
                ("'Deals & Pipeline'!$H$6:$H$505", '"<>Closed Lost"'),
                ("'Deals & Pipeline'!$H$6:$H$505", '"<>"'),
            ]
        ), "0"),
        ("OPEN PIPELINE", _sumifs(
            "'Deals & Pipeline'!$J$6:$J$505",
            deal_criteria + [
                ("'Deals & Pipeline'!$H$6:$H$505", '"<>Closed Won"'),
                ("'Deals & Pipeline'!$H$6:$H$505", '"<>Closed Lost"'),
                ("'Deals & Pipeline'!$H$6:$H$505", '"<>"'),
            ]
        ), '#,##0.00;[Red](#,##0.00);-'),
        ("WEIGHTED FORECAST", _sumifs(
            "'Deals & Pipeline'!$K$6:$K$505",
            deal_criteria + [
                ("'Deals & Pipeline'!$H$6:$H$505", '"<>Closed Won"'),
                ("'Deals & Pipeline'!$H$6:$H$505", '"<>Closed Lost"'),
                ("'Deals & Pipeline'!$H$6:$H$505", '"<>"'),
            ]
        ), '#,##0.00;[Red](#,##0.00);-'),
        ("WON REVENUE", _period_sumifs(
            "'Deals & Pipeline'!$J$6:$J$505",
            "'Deals & Pipeline'!$M$6:$M$505",
            [
                ("'Deals & Pipeline'!$G$6:$G$505", owner_criterion),
                ("'Deals & Pipeline'!$H$6:$H$505", '"Closed Won"'),
                ("'Deals & Pipeline'!$B$6:$B$505", '"<>"'),
            ], period_ref), '#,##0.00;[Red](#,##0.00);-'),
        ("OVERDUE TASKS", overdue_formula, "0"),
    ]

    positions = [
        ("A7:B7", "A8:B9"), ("D7:E7", "D8:E9"),
        ("G7:H7", "G8:H9"), ("J7:K7", "J8:K9"),
        ("A11:B11", "A12:B13"), ("D11:E11", "D12:E13"),
        ("G11:H11", "G12:H13"), ("J11:K11", "J12:K13"),
    ]
    for (label, formula, number_format), (label_range, value_range) in zip(kpis, positions):
        kpi_card(
            ws, label_range, value_range, label, formula,
            accent=PALETTE["teal"] if label in ("LEADS ADDED", "OPEN PIPELINE") else PALETTE["blue"],
            number_format=number_format,
        )

    # Chart source tables stay in hidden columns on this sheet.
    for col in range(14, 20):
        ws.column_dimensions[get_column_letter(col)].hidden = True
    for cell, value in zip(("N1", "O1", "P1"), ("Stage", "Deal Count", "Deal Value")):
        ws[cell] = value
    for idx in range(20):
        row = idx + 2
        settings_row = idx + 40
        ws.cell(row, 14, f'=IF(Settings!A{settings_row}="","",Settings!A{settings_row})')
        stage_ref = f"N{row}"
        stage_criteria = [
            ("'Deals & Pipeline'!$H$6:$H$505", stage_ref),
            ("'Deals & Pipeline'!$G$6:$G$505", owner_criterion),
            ("'Deals & Pipeline'!$H$6:$H$505", stage_criterion),
            ("'Deals & Pipeline'!$B$6:$B$505", '"<>"'),
            ("'Deals & Pipeline'!$H$6:$H$505", '"<>Closed Won"'),
            ("'Deals & Pipeline'!$H$6:$H$505", '"<>Closed Lost"'),
        ]
        stage_count = _countifs(stage_criteria)
        stage_value = _sumifs(
            "'Deals & Pipeline'!$J$6:$J$505", stage_criteria
        )
        ws.cell(row, 15, f'=IF({stage_ref}="","",{stage_count[1:]})')
        ws.cell(row, 16, f'=IF({stage_ref}="","",{stage_value[1:]})')

    for cell, value in zip(("R1", "S1"), ("Lead Status", "Lead Count")):
        ws[cell] = value
    status_col = get_column_letter(7 + list(OPTIONS).index("Status"))
    for idx in range(20):
        row = idx + 2
        settings_row = idx + 6
        ws.cell(row, 18, f'=IF(Settings!{status_col}{settings_row}="","",Settings!{status_col}{settings_row})')
        status_formula = _period_countifs(
            "Leads!$B$6:$B$305",
            [
                ("Leads!$L$6:$L$305", f"R{row}"),
                ("Leads!$K$6:$K$305", owner_criterion),
                ("Leads!$J$6:$J$305", source_criterion),
            ],
            period_ref,
        )
        ws.cell(row, 19, f'=IF(R{row}="","",{status_formula[1:]})')

    left_panel = dashboard_chart_panel(
        ws, "SALES PIPELINE BY STAGE", 16, 1, 35, 6,
        "Current open deal value by configured stage and selected filters."
    )
    right_panel = dashboard_chart_panel(
        ws, "LEAD STATUS MIX", 16, 7, 35, 12,
        "Lead status distribution using the selected period, owner and source."
    )
    pipeline = BarChart()
    pipeline.type = "bar"
    pipeline.grouping = "clustered"
    pipeline.add_data(
        Reference(ws, min_col=16, min_row=1, max_row=21), titles_from_data=True
    )
    pipeline.set_categories(Reference(ws, min_col=14, min_row=2, max_row=21))
    pipeline.y_axis.title = "Deal stage"
    pipeline.x_axis.title = "Open deal value"
    style_chart(pipeline, "Open pipeline by stage", width=7, height=5.2)
    pipeline.visible_cells_only = False
    ws.add_chart(pipeline, left_panel["chart_anchor"])

    lead_chart = DoughnutChart()
    lead_chart.add_data(
        Reference(ws, min_col=19, min_row=1, max_row=21), titles_from_data=True
    )
    lead_chart.set_categories(Reference(ws, min_col=18, min_row=2, max_row=21))
    lead_chart.holeSize = 62
    lead_chart.dataLabels = DataLabelList()
    lead_chart.dataLabels.showPercent = True
    style_chart(lead_chart, "Lead status mix", width=7, height=5.2)
    lead_chart.visible_cells_only = False
    ws.add_chart(lead_chart, right_panel["chart_anchor"])

    actions = dashboard_insight_panel(
        ws, "ATTENTION & NEXT ACTIONS", 37, 1, 12,
        [
            ("OVERDUE TASKS", "Open tasks with a due date before today."),
            ("TASKS DUE TODAY", "Open tasks scheduled for today."),
            ("DEALS WITHOUT NEXT STEP", "Open deals that need a documented next action."),
            ("STALE DEALS", "Open deals not updated in the last 30 days."),
        ],
    )
    action_rows = actions["items"]
    action_formulas = {
        "OVERDUE TASKS": "=J12",
        "TASKS DUE TODAY": (
            '=COUNTIFS(\'Follow-ups & Tasks\'!$B$6:$B$505,"<>",'
            '\'Follow-ups & Tasks\'!$H$6:$H$505,TODAY(),'
            '\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Completed",'
            '\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Cancelled",'
            '\'Follow-ups & Tasks\'!$E$6:$E$505,"<>",'
            '\'Follow-ups & Tasks\'!$J$6:$J$505,' + owner_criterion + ')'
        ),
        "DEALS WITHOUT NEXT STEP": (
            '=COUNTIFS(\'Deals & Pipeline\'!$B$6:$B$505,"<>",'
            '\'Deals & Pipeline\'!$H$6:$H$505,"<>",'
            '\'Deals & Pipeline\'!$H$6:$H$505,"<>Closed Won",'
            '\'Deals & Pipeline\'!$H$6:$H$505,"<>Closed Lost",'
            '\'Deals & Pipeline\'!$O$6:$O$505,"",'
            '\'Deals & Pipeline\'!$G$6:$G$505,' + owner_criterion + ','
            '\'Deals & Pipeline\'!$H$6:$H$505,' + stage_criterion + ')'
        ),
        "STALE DEALS": (
            '=COUNTIFS(\'Deals & Pipeline\'!$B$6:$B$505,"<>",'
            '\'Deals & Pipeline\'!$H$6:$H$505,"<>",'
            '\'Deals & Pipeline\'!$H$6:$H$505,"<>Closed Won",'
            '\'Deals & Pipeline\'!$H$6:$H$505,"<>Closed Lost",'
            '\'Deals & Pipeline\'!$P$6:$P$505,">0",'
            '\'Deals & Pipeline\'!$P$6:$P$505,"<"&TODAY()-30,'
            '\'Deals & Pipeline\'!$G$6:$G$505,' + owner_criterion + ','
            '\'Deals & Pipeline\'!$H$6:$H$505,' + stage_criterion + ')'
        ),
    }
    for label, row in action_rows.items():
        ws.cell(row, 3, action_formulas[label])
        ws.cell(row, 3).font = Font(name="Aptos Display", size=13, bold=True, color=NAVY)
        ws.cell(row, 3).fill = solid(PALE)
        ws.cell(row, 3).number_format = "0"
    ws.merge_cells("A43:L43")
    ws["A43"] = (
        "FILTER SCOPE: Period affects leads, customers, pipeline and won revenue; "
        "Owner affects applicable records; Lead Source affects lead measures; "
        "Deal Stage affects pipeline measures. Operational task counts are current."
    )
    style_note(ws["A43"])
    for col in range(1, 13):
        ws.column_dimensions[get_column_letter(col)].width = 14
    ws.freeze_panes = "A7"
    configure_print_layout(
        ws, orientation="landscape", repeat_rows="1:5",
        print_area="A1:L43", fit_to_width=1, fit_to_height=1,
    )

def build_reports(wb):
    ws = wb["Reports"]
    title(ws, "MANAGEMENT REPORTS",
          "Consistent, formula-driven summaries from the CRM registers.", 6)
    blocks = [
        ("LEAD SUMMARY", [
            ("Total Leads",
             '=COUNTIFS(Leads!$C$6:$C$305,"<>")+COUNTIFS(Leads!$C$6:$C$305,"",Leads!$D$6:$D$305,"<>")+COUNTIFS(Leads!$C$6:$C$305,"",Leads!$D$6:$D$305,"",Leads!$F$6:$F$305,"<>")+COUNTIFS(Leads!$C$6:$C$305,"",Leads!$D$6:$D$305,"",Leads!$F$6:$F$305,"",Leads!$G$6:$G$305,"<>")', "0"),
            ("Qualified Leads", '=COUNTIF(Leads!$L$6:$L$305,"Qualified")', "0"),
            ("Converted Leads", '=COUNTIF(Leads!$L$6:$L$305,"Converted")', "0"),
            ("Lost Leads", '=COUNTIF(Leads!$L$6:$L$305,"Lost")', "0"),
        ]),
        ("DEAL SUMMARY", [
            ("Total Deals", '=COUNTIF(\'Deals & Pipeline\'!$B$6:$B$505,"<>")', "0"),
            ("Won Deals", '=COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$B$6:$B$505,"<>",\'Deals & Pipeline\'!$M$6:$M$505,">0")', "0"),
            ("Lost Deals", '=COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Lost",\'Deals & Pipeline\'!$B$6:$B$505,"<>",\'Deals & Pipeline\'!$M$6:$M$505,">0")', "0"),
            ("Win Rate", '=IFERROR(B13/(B13+B14),0)', "0.0%"),
        ]),
        ("ACTIVITY & TASK SUMMARY", [
            ("Completed Activities", '=COUNTIFS(Activities!$E$6:$E$1005,"<>",Activities!$G$6:$G$1005,"Completed",Activities!$B$6:$B$1005,">0")', "0"),
            ("Open Tasks",
             '=COUNTIFS(\'Follow-ups & Tasks\'!$B$6:$B$505,"<>",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Completed",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Cancelled",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>")', "0"),
            ("Overdue Tasks",
             '=COUNTIFS(\'Follow-ups & Tasks\'!$B$6:$B$505,"<>",\'Follow-ups & Tasks\'!$H$6:$H$505,">0",\'Follow-ups & Tasks\'!$H$6:$H$505,"<"&TODAY(),\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Completed",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Cancelled",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>")', "0"),
            ("Task Completion",
             '=IFERROR(COUNTIFS(\'Follow-ups & Tasks\'!$B$6:$B$505,"<>",\'Follow-ups & Tasks\'!$E$6:$E$505,"Completed")/COUNTIF(\'Follow-ups & Tasks\'!$B$6:$B$505,"<>"),0)', "0.0%"),
        ]),
    ]
    row = 4
    for section, items in blocks:
        section_heading(ws, row, 1, 4, section, color=PALETTE["teal"])
        row += 1
        for label, formula, number_format in items:
            ws.cell(row, 1, label)
            ws.cell(row, 1).font = Font(name="Aptos", size=10, bold=True, color=NAVY)
            value = ws.cell(row, 2, formula)
            style_formula_cell(value)
            value.number_format = number_format
            row += 1
        row += 2
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 22
    for col in "CDEF":
        ws.column_dimensions[col].width = 15
    configure_print_layout(
        ws, orientation="portrait", repeat_rows="1:2",
        print_area=f"A1:F{row - 1}", fit_to_width=1, fit_to_height=1,
    )

def build_import(wb):
 ws=wb["Import & Validation"]
 title(ws,"IMPORT & VALIDATION STAGING","Stage external rows, review field checks and possible duplicates, then manually copy accepted data. No automatic import or record saving.",12)
 headers=["Import Batch","Entity Type","External ID","Record Name","Email","Phone","Company","Status","Required Fields Check","Duplicate Check","Review Result","Reviewer Notes"]
 first,last=table(ws,"tblImportStaging",headers,[],100)
 for r in range(first,last+1):
  ws.cell(r,9,f'=IF(COUNTA(A{r}:H{r})=0,"",IF(B{r}="","MISSING ENTITY TYPE",IF(D{r}="","MISSING RECORD NAME",IF(AND(OR(B{r}="Lead",B{r}="Customer",B{r}="Contact"),E{r}="",F{r}="",G{r}=""),"MISSING CONTACT DETAIL","READY TO REVIEW"))))')
  ws.cell(r,10,f'=IF(COUNTA(A{r}:H{r})=0,"",IF(AND(C{r}<>"",COUNTIF($C$6:$C$105,C{r})>1),"DUPLICATE IN BATCH",IF(OR(AND(B{r}="Lead",E{r}<>"",COUNTIF(Leads!$G$6:$G$305,E{r})>0),AND(B{r}="Customer",E{r}<>"",COUNTIF(Customers!$I$6:$I$305,E{r})>0),AND(B{r}="Contact",E{r}<>"",COUNTIF(Contacts!$F$6:$F$505,E{r})>0),AND(B{r}="Deal",D{r}<>"",COUNTIF(\'Deals & Pipeline\'!$B$6:$B$505,D{r})>0),AND(B{r}="Activity",D{r}<>"",COUNTIF(Activities!$E$6:$E$1005,D{r})>0),AND(B{r}="Task",D{r}<>"",COUNTIF(\'Follow-ups & Tasks\'!$B$6:$B$505,D{r})>0)),"POSSIBLE EXISTING MATCH","CHECK REGISTER")))')
  ws.cell(r,11,f'=IF(COUNTA(A{r}:H{r})=0,"",IF(I{r}<>"READY TO REVIEW","FIX REQUIRED",IF(OR(J{r}="DUPLICATE IN BATCH",J{r}="POSSIBLE EXISTING MATCH"),"POSSIBLE DUPLICATE - REVIEW","MANUAL REVIEW - NOT IMPORTED")))')
 dv=DataValidation(type="list",formula1='"Lead,Customer,Contact,Deal,Activity,Task"',allow_blank=True)
 dv.showErrorMessage=True; dv.errorTitle="Choose an entity type"; dv.error="Select a supported entity type from the list."
 ws.add_data_validation(dv); dv.add(f"B{first}:B{last}")
 ws.conditional_formatting.add(f"I{first}:I{last}",FormulaRule(formula=[f'AND(I{first}<>"",I{first}<>"READY TO REVIEW")'],fill=solid(RED)))
 ws.conditional_formatting.add(f"J{first}:J{last}",FormulaRule(formula=[f'OR(J{first}="DUPLICATE IN BATCH",J{first}="POSSIBLE EXISTING MATCH")'],fill=solid(RED)))
 ws.conditional_formatting.add(f"K{first}:K{last}",FormulaRule(formula=[f'K{first}="MANUAL REVIEW - NOT IMPORTED"'],fill=solid(PALE)))
 ws.column_dimensions["D"].width=24; ws.column_dimensions["L"].width=32
 ws.column_dimensions["I"].width=25; ws.column_dimensions["J"].width=27; ws.column_dimensions["K"].width=30

def build_instructions(wb):
 ws=wb["Instructions"]
 title(ws,"HOW TO USE YOUR CRM","A practical Excel-first CRM for small-business lead tracking, customer records, sales pipeline and follow-ups.",6)
 sections=[
 ("START HERE",[
  "Save a working copy before entering business data. The starter records are fictional.",
  "Yellow cells are editable inputs. Grey cells are preassigned IDs. Calculated cells use the formula style and should not be overwritten.",
  "Red highlights identify incomplete required information, missing relationships, invalid stage/close-date combinations or duplicate Settings options."
 ]),
 ("DAILY WORKFLOW",[
  "1. Add prospects in Leads. Enter at least one identifying detail, then choose Lead Source, Lead Owner and Status.",
  "2. When a prospect converts, create a Customers record, enter its Customer ID on the lead, set Status to Converted and enter Conversion Date.",
  "3. Add people in Contacts and link each contact to a Customer ID.",
  "4. Create Deals linked to a Lead ID or Customer ID. Choose a Deal Owner and Deal Stage. Stage Probability and Weighted Forecast Value calculate automatically.",
  "5. Record calls, emails and meetings in Activities. Link each activity to at least one Lead, Customer or Deal.",
  "6. Create actions in Follow-ups & Tasks. Enter a title, status, assigned owner and due date where appropriate. Update Last Completed Date when a task is completed.",
  "7. Review Dashboard, Reports and Sales Targets regularly."
 ]),
 ("DASHBOARD & KPI DEFINITIONS",[
  "Dashboard filters: Reporting Period, Owner, Lead Source and Deal Stage. Reporting Period filters Leads Added and Lead Status Mix by Date Added, and Won Revenue by Actual Close Date. Active Customers and pipeline measures are current-state snapshots and are not period-filtered.",
  "Owner filters applicable lead, customer, deal and task measures. Lead Source filters lead measures. Deal Stage filters pipeline measures and deal-attention cards. Overdue and due-today counts are current operational measures, not historical-period counts.",
  "Open Pipeline includes named deals with a nonblank open stage. Weighted Forecast also requires a configured stage probability. Blank or unmapped stages are excluded from the forecast.",
  "Win Rate is Won Deals divided by Won plus Lost Deals. Closed deals without an Actual Close Date are not included in the report win-rate calculation.",
  "Reporting Currency Code appears in the Dashboard subtitle. Values remain numeric; change the code in Settings to identify the currency used in the workbook."
 ]),
 ("SETTINGS & CUSTOM OPTIONS",[
  "Edit dropdown options in the Settings list columns G onward. The Allowed Values column is an automatic preview. Avoid duplicate option names; duplicates are highlighted.",
  "To add a Deal Stage, add its name to the Deal Stage option list and add the same name with a probability from 0% to 100% in the Stage Probability table A40:B59. Both entries are required for the stage to appear in charts and weighted forecasts.",
  "Task statuses may be customized. Any nonblank task status other than Completed or Cancelled is treated as open. Blank task statuses are ignored by follow-up, open-task and overdue calculations.",
  "Settings Default Report Period controls the Dashboard's initial period selection. Supported choices are All Time, This Month, This Quarter and This Year."
 ]),
 ("SALES TARGETS",[
  "Choose Individual or Team scope. Individual targets include only Won Deals assigned to the selected Target Owner. Team targets include Won Deals with an assigned Deal Owner.",
  "Enter Period Start Date and Period End Date. The end date must not precede the start date. Sales Achievement and Target Status consider both Sales Target and Won Deals Target when each is provided."
 ]),
 ("IMPORT & VALIDATION",[
  "Import & Validation is a staging and review area only; it does not automatically import or save records into the registers.",
  "Required-field checks are entity-specific. Duplicate checks compare external IDs within the staging batch and look for possible email/name matches in existing registers.",
  "Review every possible match manually. After review, copy accepted rows into the correct register and let the CRM assign its preassigned ID."
 ]),
 ("IMPORTANT ID & DATA RULES",[
  "Each register row has a preassigned fixed ID. Never edit, clear or reuse it, and do not delete physical register rows. To retire a record, clear only its non-ID fields and leave the ID reserved.",
  "ID dropdowns contain the reserved ID sequence, so confirm that a linked record has actually been entered. Duplicate-ID validation blocks ordinary typed duplicates; paste operations may bypass it, so red highlighting is the repair warning.",
  "Use one row per record. Do not paste over calculated columns. A Deal, Activity or Task should have its appropriate primary Lead, Customer or Deal relationship; secondary links do not replace the primary relationship."
 ]),
 ("CAPACITY & COMPATIBILITY",[
  "Fixed capacity: Leads 300; Customers 300; Contacts 500; Deals 500; Activities 1,000; Tasks 500; Sales Targets 100.",
  "Macro-free .xlsx designed for modern Microsoft Excel. LibreOffice recalculation is part of automated testing; check the final appearance and interactions in your Excel version. WPS is a secondary compatibility target and needs separate manual verification.",
  "This release is a workbook-only CRM. It does not include cloud synchronization, multi-user permissions, an Office Add-in, a central database, background notifications or a mobile app."
 ]),
 ("SAMPLE DATA & PRIVACY",[
  "All starter records are fictional. Replace them after saving a clean copy.",
  "Keep confidential customer information private and share only with authorized people."
 ])]
 row=4
 for section,items in sections:
  ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=6)
  c=ws.cell(row,1,section); c.font=Font(bold=True,color=WHITE); c.fill=solid(TEAL)
  row+=1
  for item in items:
   ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=6)
   c=ws.cell(row,1,"• "+item)
   c.alignment=Alignment(wrap_text=True,vertical="top")
   c.font=Font(size=10,color=DARK)
   ws.row_dimensions[row].height=max(30,min(58,18+len(item)//78*14))
   row+=1
  row+=1
 ws.column_dimensions["A"].width=31
 for col in "BCDEF": ws.column_dimensions[col].width=18
 configure_print_layout(
  ws,orientation="portrait",repeat_rows="1:2",
  print_area=f"A1:F{row-1}",fit_to_width=1,fit_to_height=0
)

def add_integrity_warnings(wb):
    warnings = {
        "Leads": [
            ("J6:L305", 'AND(OR($C6<>"",$D6<>"",$F6<>"",$G6<>""),OR($J6="",$K6="",$L6=""))'),
            ("R6:S305", 'AND($L6="Converted",OR($R6="",$S6=""))'),
        ],
        "Customers": [
            ("M6:N305", 'AND(OR($D6<>"",$E6<>"",$G6<>"",$I6<>""),OR($M6="",$N6=""))'),
        ],
        "Contacts": [
            ("B6:B505", 'AND(OR($C6<>"",$D6<>"",$F6<>""),$B6="")'),
        ],
        "Deals & Pipeline": [
            ("D6:H505", 'AND($B6<>"",OR($G6="",$H6="",AND($D6="",$E6="")))'),
            ("M6:M505", 'AND(OR($H6="Closed Won",$H6="Closed Lost"),$M6="")'),
        ],
        "Activities": [
            ("B6:G1005", 'AND($E6<>"",OR($B6="",$G6=""))'),
            ("J6:L1005", 'AND($E6<>"",$J6="",$K6="",$L6="")'),
        ],
        "Follow-ups & Tasks": [
            ("E6:J505", 'AND($B6<>"",OR($E6="",$J6=""))'),
            ("K6:M505", 'AND($B6<>"",$K6="",$L6="",$M6="")'),
            ("O6:O505", 'AND($E6="Completed",$O6="")'),
        ],
        "Sales Targets": [
            ("C6:D105", 'AND($B6<>"",OR($C6="",$D6="",AND($D6="Individual",$C6="Team"),AND($D6="Team",$C6<>"Team")))'),
        ],
    }
    for sheet_name, rules in warnings.items():
        ws = wb[sheet_name]
        for cell_range, formula in rules:
            ws.conditional_formatting.add(
                cell_range, FormulaRule(formula=[formula], fill=solid(RED))
            )

    def add_nonnegative(sheet_name, cell_range, whole=False):
        ws = wb[sheet_name]
        dv = DataValidation(
            type="whole" if whole else "decimal",
            operator="greaterThanOrEqual", formula1="0", allow_blank=True
        )
        dv.showErrorMessage = True
        dv.errorStyle = "stop"
        dv.errorTitle = "Invalid numeric value"
        dv.error = "Enter zero or a positive number."
        ws.add_data_validation(dv)
        dv.add(cell_range)

    def add_date_order(sheet_name, cell_range, formula, message):
        ws = wb[sheet_name]
        dv = DataValidation(type="custom", formula1=formula, allow_blank=True)
        dv.showErrorMessage = True
        dv.errorStyle = "stop"
        dv.errorTitle = "Invalid date order"
        dv.error = message
        ws.add_data_validation(dv)
        dv.add(cell_range)

    add_nonnegative("Leads", "N6:N305")
    add_nonnegative("Deals & Pipeline", "J6:J505")
    add_nonnegative("Activities", "P6:P1005", whole=True)
    add_date_order(
        "Deals & Pipeline", "L6:L505",
        '=OR(L6="",F6="",L6>=F6)',
        "Expected Close Date must be on or after Date Created."
    )
    add_date_order(
        "Deals & Pipeline", "M6:M505",
        '=OR(M6="",F6="",M6>=F6)',
        "Actual Close Date must be on or after Date Created."
    )
    add_date_order(
        "Leads", "S6:S305",
        '=OR(S6="",B6="",S6>=B6)',
        "Conversion Date must be on or after Date Added."
    )
    add_date_order(
        "Customers", "L6:L305",
        '=OR(L6="",B6="",L6>=B6)',
        "Customer Since must be on or after Date Added."
    )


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
 targets=[["TGT-0001","Q4 2026 Revenue Target","Mina Shah","Individual","Quarterly",date(2026,10,1),date(2026,12,31),60000,3,None,None,None,None,None,None,date(2026,12,20)]]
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
    ws.cell(r,9,f'=IF(H{r}="","",IFERROR(VLOOKUP(H{r},Settings!$A$40:$B$59,2,FALSE),""))')
    ws.cell(r,11,f'=IF(OR(J{r}="",I{r}="",I{r}=0,H{r}="",H{r}="Closed Won",H{r}="Closed Lost"),"",J{r}*I{r})')
  if sheet=="Leads":
   for r in range(first,last+1):
    ws.cell(r,16,f'=IF(A{r}="","",IF(COUNTIFS(Activities!$J$6:$J$1005,A{r},Activities!$G$6:$G$1005,"Completed",Activities!$B$6:$B$1005,">0")=0,"",SUMPRODUCT(MAX((Activities!$J$6:$J$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)*Activities!$B$6:$B$1005))))')
    ws.cell(r,17,f'=IF(A{r}="","",IF(COUNTIFS(\'Follow-ups & Tasks\'!$K$6:$K$505,A{r},\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Completed",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Cancelled",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>",\'Follow-ups & Tasks\'!$H$6:$H$505,">0")=0,"",SUMPRODUCT(MIN(IF((\'Follow-ups & Tasks\'!$K$6:$K$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0),\'Follow-ups & Tasks\'!$H$6:$H$505,DATE(9999,12,31))))))')
  if sheet=="Customers":
   for r in range(first,last+1):
    ws.cell(r,15,f'=IF(A{r}="","",IF(COUNTIFS(Activities!$K$6:$K$1005,A{r},Activities!$G$6:$G$1005,"Completed",Activities!$B$6:$B$1005,">0")=0,"",SUMPRODUCT(MAX((Activities!$K$6:$K$1005=A{r})*(Activities!$G$6:$G$1005="Completed")*(Activities!$B$6:$B$1005>0)*Activities!$B$6:$B$1005))))')
    ws.cell(r,16,f'=IF(A{r}="","",IF(COUNTIFS(\'Follow-ups & Tasks\'!$L$6:$L$505,A{r},\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Completed",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>Cancelled",\'Follow-ups & Tasks\'!$E$6:$E$505,"<>",\'Follow-ups & Tasks\'!$H$6:$H$505,">0")=0,"",SUMPRODUCT(MIN(IF((\'Follow-ups & Tasks\'!$L$6:$L$505=A{r})*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Completed")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"Cancelled")*(\'Follow-ups & Tasks\'!$E$6:$E$505<>"")*(\'Follow-ups & Tasks\'!$H$6:$H$505>0),\'Follow-ups & Tasks\'!$H$6:$H$505,DATE(9999,12,31))))))')
  if sheet=="Sales Targets":
   for r in range(first,last+1):
    owner_criteria=f'IF(D{r}="Individual",C{r},"<>")'
    ws.cell(r,10,f'=IF(B{r}="","",SUMIFS(\'Deals & Pipeline\'!$J$6:$J$505,\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r},\'Deals & Pipeline\'!$G$6:$G$505,{owner_criteria}))')
    ws.cell(r,11,f'=IF(B{r}="","",COUNTIFS(\'Deals & Pipeline\'!$H$6:$H$505,"Closed Won",\'Deals & Pipeline\'!$M$6:$M$505,">="&F{r},\'Deals & Pipeline\'!$M$6:$M$505,"<="&G{r},\'Deals & Pipeline\'!$G$6:$G$505,{owner_criteria}))')
    ws.cell(r,12,f'=IF(OR(B{r}="",H{r}=""),"",IFERROR(J{r}/H{r},0))')
    ws.cell(r,13,f'=IF(OR(B{r}="",H{r}=""),"",MAX(0,H{r}-J{r}))')
    ws.cell(r,14,f'=IF(OR(B{r}="",I{r}=""),"",MAX(0,I{r}-K{r}))')
    ws.cell(r,15,f'=IF(B{r}="","",IF(OR(F{r}="",G{r}=""),"Set Period",IF(F{r}>G{r},"Check Period",IF(AND(H{r}="",I{r}=""),"Set Target",IF(AND(OR(H{r}="",J{r}>=H{r}),OR(I{r}="",K{r}>=I{r})),"Achieved",IF(G{r}<TODAY(),"Period Ended","In Progress"))))))')
   date_order=DataValidation(type="custom",formula1='=OR(F6="",G6="",G6>=F6)',allow_blank=True)
   date_order.showErrorMessage=True; date_order.errorStyle="stop"; date_order.errorTitle="Invalid target period"; date_order.error="Period End Date must be on or after Period Start Date."
   ws.add_data_validation(date_order); date_order.add(f"G{first}:G{last}")
   sales_amount=DataValidation(type="decimal",operator="greaterThanOrEqual",formula1="0",allow_blank=True)
   sales_amount.showErrorMessage=True; sales_amount.errorTitle="Invalid sales target"; sales_amount.error="Enter zero or a positive amount."
   ws.add_data_validation(sales_amount); sales_amount.add(f"H{first}:H{last}")
   deal_count=DataValidation(type="whole",operator="greaterThanOrEqual",formula1="0",allow_blank=True)
   deal_count.showErrorMessage=True; deal_count.errorTitle="Invalid deal target"; deal_count.error="Enter zero or a positive whole number."
   ws.add_data_validation(deal_count); deal_count.add(f"I{first}:I{last}")
  if sheet=="Follow-ups & Tasks":
   ws.conditional_formatting.add(f"H{first}:H{last}",FormulaRule(formula=[f'AND(H{first}<TODAY(),H{first}<>"",E{first}<>"",E{first}<>"Completed",E{first}<>"Cancelled")'],fill=solid(RED)))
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
  "Customers":{"C":"lstLeadIDs"},
  "Contacts":{"B":"lstCustomerIDs"},
  "Deals & Pipeline":{"D":"lstLeadIDs","E":"lstCustomerIDs"},
  "Activities":{"J":"lstLeadIDs","K":"lstCustomerIDs","L":"lstDealIDs","M":"lstTaskIDs","N":"lstContactIDs"},
  "Follow-ups & Tasks":{"K":"lstLeadIDs","L":"lstCustomerIDs","M":"lstDealIDs","N":"lstActivityIDs"}}
 for sheet,cols in relationships.items():
  ws=wb[sheet]
  end={"Leads":305,"Customers":305,"Contacts":505,"Deals & Pipeline":505,"Activities":1005,"Follow-ups & Tasks":505}[sheet]
  for col,nm in cols.items():
   dv=DataValidation(type="list",formula1="="+nm,allow_blank=True); dv.showErrorMessage=True; dv.errorTitle="Invalid relationship"; dv.error="Choose an ID from the related register. Confirm the ID belongs to an entered record."; ws.add_data_validation(dv); dv.add(f"{col}6:{col}{end}")
 build_settings(wb); build_dashboard(wb); build_reports(wb); build_import(wb); build_instructions(wb)
 add_integrity_warnings(wb)
 apply_workbook_theme(wb, dashboard_sheets=["Dashboard"], data_sheets=list(HEADERS), report_sheets=["Reports"], guide_sheets=["Settings", "Import & Validation", "Instructions"])
 configure_print_layout(wb["Dashboard"], orientation="landscape", repeat_rows="1:5", print_area="A1:L43", fit_to_width=1, fit_to_height=1)
 configure_print_layout(wb["Reports"], orientation="portrait", repeat_rows="1:2", print_area="A1:F23", fit_to_width=1, fit_to_height=1)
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

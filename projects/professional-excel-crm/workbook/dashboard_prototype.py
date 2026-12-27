"""Build a CRM-shaped dashboard visual prototype using synthetic sample data.

This is a separate two-sheet proof-of-concept, not the production CRM workbook.
All KPIs, chart summaries and filters are formula-connected to the visible sample
data so the visual prototype demonstrates real Excel behavior rather than static
dashboard decoration.
"""
from __future__ import annotations

from datetime import date
from typing import Any

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import TableStyleInfo

from template.design_system import (
    PALETTE,
    add_table,
    dashboard_chart_panel,
    dashboard_filter_band,
    dashboard_insight_panel,
    dashboard_layout,
    setup_sheet,
    style_chart,
    style_header,
    style_note,
    style_section,
    solid_fill,
)

SAMPLE_ROWS = (
    (date(2026, 1, 12), "LEAD-0001", "Northwind Foods", "Alex", "Website", "Qualified", "Proposal", 18500, "Open", date(2026, 12, 4), "In Progress"),
    (date(2026, 1, 28), "LEAD-0002", "Brightline Studio", "Maya", "Referral", "Contacted", "Discovery", 7200, "Open", date(2026, 12, 18), "To Do"),
    (date(2026, 1, 19), "LEAD-0003", "Cedar Health", "Jordan", "Social Media", "Qualified", "Negotiation", 26400, "Open", date(2026, 11, 28), "In Progress"),
    (date(2026, 2, 22), "LEAD-0004", "Summit Retail", "Sam", "Email", "New", "Discovery", 5400, "Open", date(2026, 12, 20), "To Do"),
    (date(2026, 3, 14), "LEAD-0005", "Blue Oak Services", "Alex", "Website", "Converted", "Closed Won", 32000, "Won", date(2026, 11, 30), "Completed"),
    (date(2026, 3, 26), "LEAD-0006", "Riverstone Labs", "Maya", "Event", "Qualified", "Proposal", 14800, "Open", date(2026, 12, 7), "To Do"),
    (date(2026, 3, 30), "LEAD-0007", "Atlas Learning", "Jordan", "Referral", "Contacted", "Qualified", 9800, "Open", date(2026, 12, 15), "In Progress"),
    (date(2026, 4, 21), "LEAD-0008", "Harbor Property", "Sam", "Website", "Qualified", "Negotiation", 21800, "Open", date(2026, 11, 25), "In Progress"),
    (date(2026, 5, 6), "LEAD-0009", "Pinecrest Media", "Alex", "Social Media", "Lost", "Closed Lost", 6200, "Lost", date(2026, 12, 9), "Completed"),
    (date(2026, 5, 19), "LEAD-0010", "Silverline Travel", "Maya", "Email", "New", "Discovery", 4100, "Open", date(2026, 12, 22), "To Do"),
    (date(2026, 6, 11), "LEAD-0011", "Evergreen Supply", "Jordan", "Referral", "Qualified", "Proposal", 17200, "Open", date(2026, 12, 2), "In Progress"),
    (date(2026, 6, 27), "LEAD-0012", "Metro Design", "Sam", "Event", "Converted", "Closed Won", 28500, "Won", date(2026, 12, 5), "Completed"),
    (date(2026, 6, 29), "LEAD-0013", "Cobalt Systems", "Alex", "Website", "Qualified", "Negotiation", 30500, "Open", date(2026, 11, 29), "In Progress"),
    (date(2026, 7, 23), "LEAD-0014", "Maple & Main", "Maya", "Social Media", "Contacted", "Qualified", 8300, "Open", date(2026, 12, 16), "To Do"),
    (date(2026, 8, 10), "LEAD-0015", "Orchard Finance", "Jordan", "Email", "Qualified", "Proposal", 19500, "Open", date(2026, 12, 1), "In Progress"),
    (date(2026, 8, 29), "LEAD-0016", "Keystone Logistics", "Sam", "Referral", "New", "Discovery", 7600, "Open", date(2026, 12, 21), "To Do"),
    (date(2026, 8, 31), "LEAD-0017", "Redwood Care", "Alex", "Event", "Converted", "Closed Won", 41200, "Won", date(2026, 12, 3), "Completed"),
    (date(2026, 9, 26), "LEAD-0018", "Clearwater Apps", "Maya", "Website", "Qualified", "Negotiation", 23700, "Open", date(2026, 11, 27), "In Progress"),
    (date(2026, 10, 7), "LEAD-0019", "Westbridge Auto", "Jordan", "Social Media", "Contacted", "Qualified", 11200, "Open", date(2026, 12, 14), "To Do"),
    (date(2026, 10, 24), "LEAD-0020", "Golden Field Co", "Sam", "Email", "New", "Discovery", 5900, "Open", date(2026, 12, 19), "To Do"),
    (date(2026, 11, 9), "LEAD-0021", "Lakeside Energy", "Alex", "Referral", "Qualified", "Proposal", 22100, "Open", date(2026, 11, 30), "In Progress"),
    (date(2026, 11, 22), "LEAD-0022", "Juniper Commerce", "Maya", "Website", "Qualified", "Closed Won", 36500, "Won", date(2026, 12, 11), "Completed"),
    (date(2026, 11, 27), "LEAD-0023", "Stonegate Partners", "Jordan", "Event", "New", "Discovery", 6800, "Open", date(2026, 12, 23), "To Do"),
    (date(2026, 12, 8), "LEAD-0024", "Willow Tech", "Sam", "Social Media", "Contacted", "Qualified", 12900, "Open", date(2026, 12, 6), "In Progress"),
)

OWNERS = ("Alex", "Maya", "Jordan", "Sam")
SOURCES = ("Website", "Referral", "Social Media", "Email", "Event")
STAGES = ("Discovery", "Qualified", "Proposal", "Negotiation", "Closed Won", "Closed Lost")
PERIODS = ("Q1 2026", "Q2 2026", "Q3 2026", "Q4 2026")


def _filter_expressions() -> tuple[str, str, str, str, str]:
    start = 'IF(Dashboard!$A$6="All",DATE(2026,1,1),DATE(VALUE(RIGHT(Dashboard!$A$6,4)),VALUE(MID(Dashboard!$A$6,2,1))*3-2,1))'
    end = 'IF(Dashboard!$A$6="All",DATE(2027,1,1),EDATE(DATE(VALUE(RIGHT(Dashboard!$A$6,4)),VALUE(MID(Dashboard!$A$6,2,1))*3-2,1),3))'
    owner = 'IF(Dashboard!$D$6="All","<>",Dashboard!$D$6)'
    source = 'IF(Dashboard!$G$6="All","<>",Dashboard!$G$6)'
    stage = 'IF(Dashboard!$J$6="All","<>",Dashboard!$J$6)'
    return start, end, owner, source, stage


def _countifs_formula(extra_pairs: tuple[tuple[str, str], ...] = (), sheet_prefix: str = "") -> str:
    start, end, owner, source, stage = _filter_expressions()
    pairs = [
        ("$A$2:$A$25", '">="&' + start),
        ("$A$2:$A$25", '"<"&' + end),
        ("$D$2:$D$25", owner),
        ("$E$2:$E$25", source),
        ("$G$2:$G$25", stage),
    ]
    pairs.extend(extra_pairs)
    args = ",".join(f"{sheet_prefix}{rng},{criteria}" for rng, criteria in pairs)
    return f"=COUNTIFS({args})"


def _sumifs_formula(sum_range: str, extra_pairs: tuple[tuple[str, str], ...] = (), sheet_prefix: str = "") -> str:
    start, end, owner, source, stage = _filter_expressions()
    pairs = [
        ("$A$2:$A$25", '">="&' + start),
        ("$A$2:$A$25", '"<"&' + end),
        ("$D$2:$D$25", owner),
        ("$E$2:$E$25", source),
        ("$G$2:$G$25", stage),
    ]
    pairs.extend(extra_pairs)
    args = ",".join(f"{sheet_prefix}{rng},{criteria}" for rng, criteria in pairs)
    return f"=SUMIFS({sheet_prefix}{sum_range},{args})"


def _build_sample_data(wb: Workbook):
    ws = wb.create_sheet("Sample Data")
    setup_sheet(ws, freeze="A2", zoom=85, tab_color=PALETTE["blue"])
    headers = (
        "Lead Date", "Lead ID", "Lead / Account", "Owner", "Lead Source",
        "Lead Status", "Deal Stage", "Deal Value (USD)", "Deal Outcome",
        "Task Due Date", "Task Status",
    )
    for col, header in enumerate(headers, 1):
        cell = ws.cell(1, col, header)
        style_header(cell)
    for row_idx, record in enumerate(sorted(SAMPLE_ROWS, key=lambda item: item[0]), 2):
        for col, value in enumerate(record, 1):
            cell = ws.cell(row_idx, col, value)
            cell.alignment = Alignment(vertical="center")
            if col in (1, 10):
                cell.number_format = "dd-mmm-yyyy"
            if col == 8:
                cell.number_format = '$#,##0'
    add_table(ws, "tblSyntheticCRMRecords", f"A1:K{len(SAMPLE_ROWS)+1}")
    for col, width in enumerate((15, 14, 24, 14, 18, 16, 17, 18, 15, 16, 16), 1):
        ws.column_dimensions[get_column_letter(col)].width = width

    # Visible, formula-driven chart source tables; these are not hidden helpers.
    ws["M1"] = "LIVE FILTERED CHART SOURCES — SYNTHETIC DATA"
    ws.merge_cells("M1:U1")
    style_section(ws["M1"], color=PALETTE["navy"])
    ws.row_dimensions[1].height = 30
    ws["N3"], ws["O3"] = "Deal Stage", "Deal Value (USD)"
    ws["Q3"], ws["R3"] = "Lead Source", "Lead Count"
    ws["T3"], ws["U3"] = "Month", "Lead Count"
    for cell in ("N3", "O3", "Q3", "R3", "T3", "U3"):
        style_header(ws[cell])
    for idx, stage in enumerate(STAGES, 4):
        ws.cell(idx, 14, stage)
        ws.cell(idx, 15, _sumifs_formula("$H$2:$H$25", (("$G$2:$G$25", f"N{idx}"),)))
        ws.cell(idx, 15).number_format = '$#,##0'
    for idx, source in enumerate(SOURCES, 4):
        ws.cell(idx, 17, source)
        ws.cell(idx, 18, _countifs_formula((("$E$2:$E$25", f"Q{idx}"),)))
    for month in range(1, 13):
        row = month + 3
        ws.cell(row, 20, date(2026, month, 1))
        ws.cell(row, 20).number_format = "mmm"
        start, end, owner, source, stage = _filter_expressions()
        ws.cell(row, 21, (
            f'=IF(OR(T{row}<{start},T{row}>={end}),NA(),'
            f'COUNTIFS($A$2:$A$25,">="&T{row},$A$2:$A$25,"<"&EDATE(T{row},1),'
            f'$D$2:$D$25,{owner},$E$2:$E$25,{source},$G$2:$G$25,{stage}))'
        ))
    for col, width in ((14, 18), (15, 20), (17, 18), (18, 16), (20, 14), (21, 16)):
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.freeze_panes = "A2"
    ws.print_area = "A1:K25"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.print_title_rows = "1:1"
    return ws


def build_dashboard_prototype(workbook: Workbook | None = None) -> Workbook:
    """Create the standalone CRM dashboard prototype with live sample-driven visuals."""
    wb = workbook or Workbook()
    if wb.sheetnames == ["Sheet"] and wb["Sheet"].max_row == 1 and wb["Sheet"].max_column == 1:
        wb.remove(wb["Sheet"])
    if wb.sheetnames:
        raise ValueError("Dashboard prototype requires a new or empty workbook")

    ws = wb.create_sheet("Dashboard")
    setup_sheet(ws, freeze="A8", zoom=80, tab_color=PALETTE["teal"])
    layout = dashboard_layout(
        ws,
        "CRM PERFORMANCE DASHBOARD",
        "VISUAL PROTOTYPE  |  SYNTHETIC SAMPLE DATA  |  2026",
        14,
        ["Total Leads", "Qualified Leads", "Open Pipeline Value", "Won Deals", "Overdue Tasks"],
        kpi_row=8,
        chart_section="LIVE PERFORMANCE OVERVIEW",
    )
    ws.merge_cells("A3:N3")
    ws["A3"] = "DEMO ONLY — fictional records and values; replace with validated CRM records before client use."
    style_note(ws["A3"], emphasis=True)

    filters = dashboard_filter_band(
        ws,
        {
            "Reporting Period": list(PERIODS),
            "Owner": list(OWNERS),
            "Lead Source": list(SOURCES),
            "Deal Stage": list(STAGES),
        },
        start_row=4,
        start_col=1,
        end_col=14,
    )
    chart_source = _build_sample_data(wb)
    start, end, owner, source, stage = _filter_expressions()

    formulas = [
        _countifs_formula(sheet_prefix="'Sample Data'!"),
        _countifs_formula((("$F$2:$F$25", '"Qualified"'),), sheet_prefix="'Sample Data'!"),
        _sumifs_formula("$H$2:$H$25", (
            ("$G$2:$G$25", '"<>Closed Won"'),
            ("$G$2:$G$25", '"<>Closed Lost"'),
        ), sheet_prefix="'Sample Data'!"),
        _countifs_formula((("$I$2:$I$25", '"Won"'),), sheet_prefix="'Sample Data'!"),
        _countifs_formula((
            ("$J$2:$J$25", '"<"&TODAY()'),
            ("$K$2:$K$25", '"<>Completed"'),
            ("$K$2:$K$25", '"<>"'),
        ), sheet_prefix="'Sample Data'!"),
    ]
    number_formats = ("0", "0", '$#,##0', "0", "0")
    for card, formula, number_format in zip(layout["kpis"], formulas, number_formats):
        value_cell = ws[card["value_range"].split(":")[0]]
        value_cell.value = formula
        value_cell.number_format = number_format

    panel1 = dashboard_chart_panel(
        ws, "DEAL VALUE BY STAGE", 14, 1, 30, 7,
        note="Total deal value by current stage; updates with the selected filters.",
    )
    panel2 = dashboard_chart_panel(
        ws, "LEADS BY SOURCE", 14, 8, 30, 14,
        note="Lead volume by acquisition source in the selected view.",
    )
    panel3 = dashboard_chart_panel(
        ws, "MONTHLY LEAD TREND", 32, 1, 49, 14,
        note="Monthly lead creation; months outside the selected quarter are omitted.",
    )

    stage_chart = BarChart()
    stage_chart.type = "bar"
    stage_chart.style = 10
    stage_chart.add_data(Reference(chart_source, min_col=15, min_row=3, max_row=9), titles_from_data=True)
    stage_chart.set_categories(Reference(chart_source, min_col=14, min_row=4, max_row=9))
    stage_chart.y_axis.title = "Deal Stage"
    stage_chart.x_axis.title = "Deal Value (USD)"
    stage_chart.legend = None
    stage_chart = style_chart(stage_chart, title=None, width=16, height=7.5)
    ws.add_chart(stage_chart, panel1["chart_anchor"])

    source_chart = BarChart()
    source_chart.type = "col"
    source_chart.add_data(Reference(chart_source, min_col=18, min_row=3, max_row=8), titles_from_data=True)
    source_chart.set_categories(Reference(chart_source, min_col=17, min_row=4, max_row=8))
    source_chart.y_axis.title = "Leads"
    source_chart.x_axis.title = "Lead Source"
    source_chart.legend = None
    source_chart = style_chart(source_chart, title=None, width=14, height=7.2)
    ws.add_chart(source_chart, panel2["chart_anchor"])

    trend_chart = LineChart()
    trend_chart.add_data(Reference(chart_source, min_col=21, min_row=3, max_row=15), titles_from_data=True)
    trend_chart.set_categories(Reference(chart_source, min_col=20, min_row=4, max_row=15))
    trend_chart.y_axis.title = "Leads"
    trend_chart.x_axis.title = "Month (2026)"
    trend_chart.legend = None
    trend_chart.display_blanks = "gap"
    trend_chart = style_chart(trend_chart, title=None, width=32, height=8.4)
    ws.add_chart(trend_chart, panel3["chart_anchor"])

    insights = dashboard_insight_panel(
        ws,
        "INSIGHTS & NEXT ACTIONS",
        51,
        1,
        14,
        [
            ("Leading source", "Calculated from the selected source and period."),
            ("Follow-up priority", "Review open tasks that are past their due dates."),
            ("Pipeline context", "Open pipeline excludes Closed Won and Closed Lost deals."),
        ],
    )
    ws.cell(insights["items"]["Leading source"], 3).value = (
        '=IFERROR("Top source: "&INDEX(\'Sample Data\'!$Q$2:$Q$6,'
        'MATCH(MAX(\'Sample Data\'!$R$2:$R$6),\'Sample Data\'!$R$2:$R$6,0))'
        '&" ("&MAX(\'Sample Data\'!$R$2:$R$6)&" leads)","No matching leads")'
    )
    ws.cell(insights["items"]["Follow-up priority"], 3).value = (
        '=IF(M9>0,"Review "&M9&" overdue follow-ups","No overdue follow-ups in the selected view")'
    )
    ws.cell(insights["items"]["Pipeline context"], 3).value = (
        '="Open pipeline value: "&TEXT(G9,"$#,##0")'
    )

    for col in range(1, 15):
        ws.column_dimensions[get_column_letter(col)].width = 12.5
    for row in (13, 31, 50):
        ws.row_dimensions[row].height = 8
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 80
    ws.print_area = "A1:N55"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.35
    ws.page_margins.bottom = 0.35
    ws.protection.sheet = False

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    return wb

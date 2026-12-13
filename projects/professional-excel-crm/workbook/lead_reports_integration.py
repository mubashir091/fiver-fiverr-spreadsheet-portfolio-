"""Connect the first two lead reports to the Leads source table."""
from __future__ import annotations
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from workbook.leads_sheet import SOURCE_OPTIONS, STATUS_OPTIONS


def _count(first, last, dfrom, dto, owner, status=None, source=None, blank_source=False, source_ref=None):
    dates = f"'Leads'!$B${first}:$B${last}"
    ids = f"'Leads'!$A${first}:$A${last}"
    owners = f"'Leads'!$K${first}:$K${last}"
    sources = f"'Leads'!$J${first}:$J${last}"
    statuses = f"'Leads'!$L${first}:$L${last}"
    base = [dates, f'">="&IF({dfrom}="",DATE(1900,1,1),{dfrom})',
            dates, f'"<="&IF({dto}="",DATE(9999,12,31),{dto})', ids, '"<>"']
    extra = []
    if status is not None:
        extra += [statuses, f'"{status}"']
    if source is not None:
        extra += [sources, f'"{source}"']
    elif blank_source:
        extra += [sources, '""']
    elif source_ref is not None:
        extra += [sources, source_ref]
    def make(criteria):
        return "COUNTIFS(" + ",".join(criteria) + ")"
    return f'IF({owner}="All",{make(base + extra)},{make(base + extra + [owners, owner])})'


def connect_lead_reports(workbook: Workbook, *, leads_result: dict, reports_result: dict):
    """Wire report KPI cards and summary tables to the actual Leads register."""
    if "Leads" not in workbook.sheetnames or "Reports" not in workbook.sheetnames:
        raise ValueError("Leads and Reports worksheets are required.")
    if leads_result.get("table_name") != "tblLeads":
        raise ValueError("Lead reports require the approved tblLeads source table.")
    ws = reports_result["worksheet"]
    first, last = leads_result["first_data_row"], leads_result["last_data_row"]
    sections = reports_result["section_rows"]
    if not {"lead_pipeline_conversion", "lead_source_performance"}.issubset(sections):
        raise ValueError("Both lead report sections must be present.")
    results = {}

    # Report 1: status filter affects only the breakdown, never KPI denominators.
    start = sections["lead_pipeline_conversion"]
    df, dt, owner, status_filter = (f"$A${start+4}", f"$D${start+4}",
                                    f"$G${start+4}", f"$J${start+4}")
    def c1(status=None):
        return _count(first, last, df, dt, owner, status=status)
    metrics = {1: c1(), 3: c1("Qualified"), 6: c1("Converted"),
               9: f'IFERROR(({c1("Converted")})/({c1()}),0)',
               12: f'IFERROR(({c1("Qualified")})/({c1()}),0)'}
    for col, formula in metrics.items():
        cell = ws.cell(start + 8, col, "=" + formula)
        cell.number_format = "0.0%" if col in (9, 12) else "#,##0"
        cell.font = Font(name="Aptos", size=12, bold=True, color="123047")
    ws.cell(start + 1, 1).value = (
        "Date Added and Lead Owner define the cohort. Status filter changes only "
        "the status breakdown; it never changes the conversion denominator."
    )
    header = start + 11
    for idx, label in enumerate(STATUS_OPTIONS, 1):
        row = header + idx
        ws.cell(row, 1, label)
        ws.cell(row, 2, f'=IF(OR({status_filter}="All",{status_filter}=A{row}),{c1(label)},0)')
        ws.cell(row, 3, f'=IFERROR(B{row}/$A${start+8},0)')
        ws.cell(row, 3).number_format = "0.0%"
        ws.cell(row, 4, f'=COUNTIFS(\'Leads\'!$L${first}:$L${last},A{row},\'Leads\'!$A${first}:$A${last},"<>")')
    for row in range(header + 7, header + 9):
        for col in range(1, 5):
            ws.cell(row, col).value = None
    results["lead_pipeline_conversion"] = {
        "kpi_cells": tuple(f"{get_column_letter(c)}{start+8}" for c in metrics),
        "detail_range": f"A{header+1}:D{header+6}",
    }

    # Report 2: source-level totals use the same cohort rule and optional source filter.
    start = sections["lead_source_performance"]
    df, dt, source_filter, owner = (f"$A${start+4}", f"$D${start+4}",
                                    f"$G${start+4}", f"$J${start+4}")
    def c2(status=None):
        all_sources = _count(first, last, df, dt, owner, status=status)
        selected_source = _count(first, last, df, dt, owner, status=status, source_ref=source_filter)
        return f'IF({source_filter}="All",{all_sources},{selected_source})'
    metrics = {1: c2(), 3: c2("Qualified"), 6: c2("Converted"),
               9: f'IFERROR(({c2("Converted")})/({c2()}),0)',
               12: f'IFERROR(({c2("Qualified")})/({c2()}),0)'}
    for col, formula in metrics.items():
        cell = ws.cell(start + 8, col, "=" + formula)
        cell.number_format = "0.0%" if col in (9, 12) else "#,##0"
        cell.font = Font(name="Aptos", size=12, bold=True, color="123047")
    ws.cell(start + 1, 1).value = (
        "Date Added and Lead Owner define the cohort. Selecting a Lead Source "
        "narrows this report's KPI cohort; the table compares each configured source."
    )
    header = start + 11
    labels = list(SOURCE_OPTIONS) + ["Unspecified"]
    for idx, label in enumerate(labels, 1):
        row = header + idx
        ws.cell(row, 1, label)
        blank = label == "Unspecified"
        counts = [
            _count(first, last, df, dt, owner, source=None if blank else label, blank_source=blank),
            _count(first, last, df, dt, owner, status="Qualified", source=None if blank else label, blank_source=blank),
            _count(first, last, df, dt, owner, status="Converted", source=None if blank else label, blank_source=blank),
        ]
        for col, count in zip((2, 3, 4), counts):
            ws.cell(row, col, f'=IF(OR({source_filter}="All",{source_filter}=A{row}),{count},0)')
        ws.cell(row, 5, f"=IFERROR(D{row}/B{row},0)")
        ws.cell(row, 5).number_format = "0.0%"
        ws.cell(row, 6, f'=SUMIFS(\'Leads\'!$N${first}:$N${last},\'Leads\'!$J${first}:$J${last},IF(A{row}="Unspecified","",A{row}))')
        ws.cell(row, 7, f"=IFERROR(F{row}/B{row},0)")
        ws.cell(row, 6).number_format = '#,##0.00;[Red](#,##0.00);-'
        ws.cell(row, 7).number_format = '#,##0.00;[Red](#,##0.00);-'
    results["lead_source_performance"] = {
        "kpi_cells": tuple(f"{get_column_letter(c)}{start+8}" for c in metrics),
        "detail_range": f"A{header+1}:G{header+8}",
    }
    for key in results:
        start = sections[key]
        note_row = start + 20
        ws.cell(note_row, 1).value = (
            "LIVE REPORT: KPI values and detail rows calculate from the Leads register. "
            "Edit source records on Leads; report formulas do not change source records."
        )
    return results

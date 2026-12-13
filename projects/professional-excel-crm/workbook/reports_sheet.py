"""Nine-section CRM Reports worksheet scaffold.

The worksheet establishes independent report filters, summary cards, detail
tables, navigation and print ranges. KPI calculations and live detail extraction
are intentionally deferred until the integrated CRM source workbook is ready.
"""
from __future__ import annotations

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break
from openpyxl.workbook.defined_name import DefinedName

from template.design_system import (
    PALETTE, configure_print_layout, section_heading, setup_sheet,
    solid_fill, style_header, style_input_cell, style_note, title_block,
)

REPORTS = (
    {
        "key": "lead_pipeline_conversion",
        "title": "1. LEAD PIPELINE & CONVERSION",
        "description": "Lead volume, status distribution, overall conversion and qualification rates.",
        "filters": ("Date Added From", "Date Added To", "Lead Owner", "Lead Status"),
        "metrics": ("Total Leads", "Qualified Leads", "Converted Leads", "Conversion Rate", "Qualified Lead Rate"),
        "headers": ("Lead Status", "Lead Count", "Share of Cohort"),
    },
    {
        "key": "lead_source_performance",
        "title": "2. LEAD SOURCE PERFORMANCE",
        "description": "Compare lead-source volume, qualification quality, overall conversion and qualification rates.",
        "filters": ("Date Added From", "Date Added To", "Lead Source", "Lead Owner"),
        "metrics": ("Lead Count", "Qualified Leads", "Converted Leads", "Conversion Rate", "Qualified Lead Rate"),
        "headers": ("Lead Source", "Lead Count", "Qualified Leads", "Converted Leads", "Conversion Rate"),
    },
    {
        "key": "customer_directory",
        "title": "3. CUSTOMER DIRECTORY",
        "description": "Searchable customer listing with type, status and ownership filters.",
        "filters": ("Customer Type", "Customer Status", "Customer Owner", "Customer Since From"),
        "metrics": ("Total Customers", "Business Customers", "Individual Customers", "Active Customers"),
        "headers": ("Customer ID", "Customer Name / Company", "Customer Type", "Email", "Phone", "Customer Since", "Customer Status", "Customer Owner"),
    },
    {
        "key": "deals_pipeline",
        "title": "4. DEALS & PIPELINE",
        "description": "Open opportunities, stage mix, expected close dates and weighted forecast.",
        "filters": ("Deal Stage", "Deal Owner", "Expected Close From", "Expected Close To"),
        "metrics": ("Open Deals", "Open Pipeline Value", "Weighted Pipeline", "Average Deal Value"),
        "headers": ("Deal ID", "Deal Name", "Lead / Customer", "Deal Stage", "Deal Owner", "Deal Value", "Probability", "Weighted Value", "Expected Close"),
    },
    {
        "key": "won_lost_analysis",
        "title": "5. WON/LOST ANALYSIS",
        "description": "Closed outcomes, win rate and documented loss reasons.",
        "filters": ("Actual Close From", "Actual Close To", "Deal Owner", "Lost Reason"),
        "metrics": ("Closed Won", "Closed Lost", "Win Rate", "Closed Won Value"),
        "headers": ("Deal ID", "Deal Name", "Deal Owner", "Outcome", "Deal Value", "Actual Close Date", "Lost Reason"),
    },
    {
        "key": "sales_performance",
        "title": "6. SALES PERFORMANCE",
        "description": "Closed Won bookings by immutable Owner ID and Team ID snapshots at Actual Close Date; pending central persistence.",
        "filters": ("Actual Close From", "Actual Close To", "Owner", "Team"),
        "metrics": ("Closed Won Bookings", "Won Deals", "Average Won Deal", "Top Owner / Team"),
        "headers": ("Owner ID", "Owner", "Team ID", "Team", "Won Deals", "Closed Won Bookings", "Average Deal"),
    },
    {
        "key": "activities_engagement",
        "title": "7. ACTIVITIES & ENGAGEMENT",
        "description": "Calls, meetings, emails and other recorded customer interactions.",
        "filters": ("Activity Date From", "Activity Date To", "Activity Type", "Activity Owner"),
        "metrics": ("Total Activities", "Calls", "Meetings", "Emails"),
        "headers": ("Activity ID", "Activity Date", "Activity Type", "Subject", "Lead ID", "Customer ID", "Deal ID", "Activity Owner", "Outcome"),
    },
    {
        "key": "tasks_followups",
        "title": "8. TASKS & FOLLOW-UPS",
        "description": "Pending, overdue, due-today and completed follow-up work.",
        "filters": ("Due Date From", "Due Date To", "Assigned To", "Task Status"),
        "metrics": ("Open Tasks", "Overdue Tasks", "Due Today", "Completed Tasks"),
        "headers": ("Task ID", "Task Title", "Task Type", "Priority", "Due Date", "Assigned To", "Task Status", "Lead ID", "Customer ID", "Deal ID"),
    },
    {
        "key": "sales_targets",
        "title": "9. SALES TARGETS",
        "description": "Target versus actual using validated historical Owner/Team closure snapshots; pending central snapshot persistence.",
        "filters": ("Period Start", "Period End", "Target Owner", "Target Scope"),
        "metrics": ("Sales Target", "Actual Won Sales", "Achievement %", "Remaining Target"),
        "headers": ("Target ID", "Target Name", "Owner", "Scope", "Period Start", "Period End", "Sales Target", "Actual Won Sales", "Achievement %", "Remaining Target"),
    },
)

REPORT_GROUPS = (
    ("lead_pipeline_conversion", "lead_source_performance", "customer_directory"),
    ("deals_pipeline", "won_lost_analysis", "sales_performance"),
    ("activities_engagement", "tasks_followups", "sales_targets"),
)


def build_reports_sheet(workbook: Workbook, *, detail_rows: int = 8, report_keys=None):
    """Add the approved nine-section Reports worksheet without overwriting data."""
    if "Reports" in workbook.sheetnames:
        raise ValueError("Reports worksheet already exists; refusing to overwrite")
    if not isinstance(detail_rows, int) or detail_rows < 1:
        raise ValueError("detail_rows must be at least 1")

    selected_keys = tuple(report_keys) if report_keys is not None else tuple(r["key"] for r in REPORTS)
    known_keys = {r["key"] for r in REPORTS}
    if not selected_keys or len(selected_keys) != len(set(selected_keys)) or set(selected_keys) - known_keys:
        raise ValueError("report_keys must contain unique approved report keys")
    selected_reports = tuple(r for r in REPORTS if r["key"] in selected_keys)
    ws = workbook.create_sheet("Reports")
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 80
    ws.sheet_properties.tabColor = PALETTE["teal"]
    title_block(
        ws, "CRM REPORTS CENTRE",
        "NINE REUSABLE REPORTS  |  INDIVIDUAL FILTERS  |  PRINT-READY SECTIONS",
        14,
    )
    ws.merge_cells("A3:N3")
    ws["A3"] = (
        "Select a report link to jump to its section. Each report has its own "
        "filters, KPI summary, detail table and print range."
    )
    style_note(ws["A3"], emphasis=True)
    ws.row_dimensions[3].height = 28

    for idx, report in enumerate(selected_reports):
        cell = ws.cell(5, idx + 1, report["title"].split(". ", 1)[1])
        cell.hyperlink = f"#'Reports'!A{7 + idx * (detail_rows + 16)}"
        cell.style = "Hyperlink"
        cell.font = Font(name="Aptos", size=9, bold=True, color=PALETTE["blue"], underline="single")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[cell.column_letter].width = max(16, min(24, len(str(cell.value)) + 3))
    ws.merge_cells("J5:N5")
    ws["J5"] = "REPORT NAVIGATION  •  Select a section name"
    ws["J5"].font = Font(name="Aptos", size=9, bold=True, color=PALETTE["navy"])
    ws["J5"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[5].height = 32

    section_ranges = {}
    section_rows = {}
    report_tables = {}
    page_areas = []
    start_row = 7
    for report in selected_reports:
        key = report["key"]
        section_rows[key] = start_row
        section_heading(ws, start_row, 1, 14, report["title"], color=PALETTE["navy"])
        ws.row_dimensions[start_row].height = 25

        desc_row = start_row + 1
        ws.merge_cells(start_row=desc_row, start_column=1, end_row=desc_row, end_column=14)
        ws.cell(desc_row, 1, report["description"])
        style_note(ws.cell(desc_row, 1))
        ws.row_dimensions[desc_row].height = 23

        label_row, value_row = start_row + 3, start_row + 4
        filter_spans = ((1, 3), (4, 6), (7, 9), (10, 14))
        for index, (label, (left, right)) in enumerate(zip(report["filters"], filter_spans)):
            label_cell = ws.cell(label_row, left, label)
            label_cell.font = Font(name="Aptos", size=9, bold=True, color=PALETTE["navy"])
            label_cell.alignment = Alignment(vertical="center")
            if right > left + 1:
                ws.merge_cells(start_row=label_row, start_column=left, end_row=label_row, end_column=right)
            ws.merge_cells(start_row=value_row, start_column=left, end_row=value_row, end_column=right)
            value_cell = ws.cell(value_row, left, "All" if "From" not in label and "To" not in label and "Start" not in label and "End" not in label else "")
            style_input_cell(value_cell)
            value_cell.alignment = Alignment(horizontal="left", vertical="center")
            if any(word in label for word in ("Date", "Period Start", "Period End")):
                value_cell.number_format = "dd-mmm-yyyy"
        ws.row_dimensions[label_row].height = 18
        ws.row_dimensions[value_row].height = 23

        summary_row = start_row + 6
        section_heading(ws, summary_row, 1, 14, "REPORT SUMMARY", color=PALETTE["teal"])
        metric_label_row, metric_value_row = start_row + 7, start_row + 8
        metric_spans = (
            ((1, 2), (3, 5), (6, 8), (9, 11), (12, 14))
            if len(report["metrics"]) == 5
            else ((1, 3), (4, 6), (7, 9), (10, 14))
        )
        for metric, (left, right) in zip(report["metrics"], metric_spans):
            ws.merge_cells(start_row=metric_label_row, start_column=left, end_row=metric_label_row, end_column=right)
            label_cell = ws.cell(metric_label_row, left, metric)
            label_cell.font = Font(name="Aptos", size=9, bold=True, color=PALETTE["white"])
            label_cell.fill = solid_fill(PALETTE["navy"])
            label_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.merge_cells(start_row=metric_value_row, start_column=left, end_row=metric_value_row, end_column=right)
            value_cell = ws.cell(metric_value_row, left, "Pending source integration")
            value_cell.font = Font(name="Aptos", size=10, bold=True, color=PALETTE["muted"])
            value_cell.fill = solid_fill(PALETTE["soft_grey"])
            value_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[metric_label_row].height = 22
        ws.row_dimensions[metric_value_row].height = 28

        detail_heading_row = start_row + 10
        section_heading(ws, detail_heading_row, 1, 14, "DETAILED REPORT", color=PALETTE["navy"])
        header_row = start_row + 11
        for col, header in enumerate(report["headers"], 1):
            cell = ws.cell(header_row, col, header)
            style_header(cell)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for row in range(header_row + 1, header_row + detail_rows + 1):
            for col in range(1, len(report["headers"]) + 1):
                body = ws.cell(row, col)
                body.fill = solid_fill(PALETTE["soft_grey"])
                body.alignment = Alignment(vertical="center", wrap_text=True)
        table_name = "tblRpt" + "".join(part.title() for part in key.split("_"))
        from template.design_system import add_table
        add_table(
            ws, table_name,
            f"A{header_row}:{ws.cell(header_row, len(report['headers'])).column_letter}{header_row + detail_rows}",
        )
        report_tables[key] = table_name

        note_row = header_row + detail_rows + 2
        ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=14)
        note = ws.cell(note_row, 1)
        pending_notes = {
            "sales_performance": (
                "SOURCE CONNECTION PENDING: requires immutable Owner ID and Team ID snapshots "
                "persisted by the central CRM service at Actual Close Date, including audited corrections. "
                "The current Deal Owner display value is not a historical attribution source."
            ),
            "sales_targets": (
                "SOURCE CONNECTION PENDING: actual bookings require validated target period/scope and "
                "persisted Owner ID/Team ID closure snapshots. Do not calculate actuals from current "
                "Deal Owner names or current team membership."
            ),
        }
        note.value = pending_notes.get(key, (
            "SOURCE CONNECTION PENDING: this section is a reviewed layout scaffold. "
            "Live filters, KPI formulas and record extraction will be connected only "
            "after all source worksheets and historical attribution are integrated."
        ))
        style_note(note, emphasis=True)
        note.fill = solid_fill(PALETTE["warning"])
        note.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[note_row].height = 44 if key in {"sales_performance", "sales_targets"} else 32

        end_row = note_row
        section_ranges[key] = f"A{start_row}:N{end_row}"
        page_areas.append(section_ranges[key])
        workbook.defined_names.add(
            DefinedName(f"ReportArea_{''.join(part.title() for part in key.split('_'))}",
                        attr_text=f"'Reports'!$A${start_row}:$N${end_row}")
        )
        start_row = end_row + 3

    # Each report is a separate print-area segment and starts on its own page.
    ws.print_area = page_areas
    for report in selected_reports[:-1]:
        ws.row_breaks.append(Break(id=section_ranges[report["key"]].split(":")[1][2:] and
                                   int(section_ranges[report["key"]].split(":")[1][1:])))
    setup_sheet(ws, freeze=None, zoom=80, tab_color=PALETTE["teal"])
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.35
    ws.page_margins.bottom = 0.35
    ws.print_title_rows = "1:5"
    for col in range(1, 15):
        if ws.column_dimensions[get_column_letter(col)].width is None:
            ws.column_dimensions[ws.cell(1, col).column_letter].width = 14
    return {
        "worksheet": ws,
        "sections": tuple(report["key"] for report in selected_reports),
        "section_rows": section_rows,
        "section_ranges": section_ranges,
        "report_tables": report_tables,
        "print_areas": tuple(page_areas),
        "last_row": start_row - 1,
        "detail_rows": detail_rows,
    }

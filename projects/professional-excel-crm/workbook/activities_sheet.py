"""Build the first Activities worksheet presentation scaffold.

The worksheet provides an activity register and quick-entry layout. It does
not issue permanent IDs, save records, or update Lead/Customer summaries.
"""
from __future__ import annotations

from copy import copy

from openpyxl import Workbook
from openpyxl.utils.cell import coordinate_from_string
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font
from openpyxl.worksheet.datavalidation import DataValidation

from template.design_system import (
    PALETTE, section_heading, solid_fill, style_input_cell, style_note,
    title_block,
)
from template.workbook_templates import build_data_entry_template
from workbook.id_validation import add_duplicate_id_controls

HEADERS = (
    "Activity ID", "Activity Date", "Activity Time", "Activity Type", "Subject",
    "Activity Details", "Activity Status", "Direction", "Outcome", "Lead ID",
    "Customer ID", "Deal ID", "Task ID", "Contact ID", "Activity Owner",
    "Duration (Minutes)", "Created Date", "Last Updated Date",
)
INPUT_COLUMNS = (
    "Activity ID", 
    "Activity Date", "Activity Time", "Activity Type", "Subject",
    "Activity Details", "Activity Status", "Direction", "Outcome", "Lead ID",
    "Customer ID", "Deal ID", "Task ID", "Contact ID", "Activity Owner",
    "Duration (Minutes)",
)
SYSTEM_COLUMNS = ("Created Date", "Last Updated Date")
REQUIRED_COLUMNS = ("Activity Date", "Activity Type", "Subject", "Activity Status")
ACTIVITY_TYPES = (
    "Call", "Email", "Meeting", "Demo", "Proposal Sent", "Customer Visit",
    "Message", "Note", "Other",
)
ACTIVITY_STATUSES = ("Completed", "Planned", "Cancelled")
DIRECTIONS = ("Inbound", "Outbound", "Internal", "Not Applicable")
OUTCOMES = ("Connected", "No Answer", "Meeting Booked", "Follow-up Required", "Other")
COLUMN_WIDTHS = {
    "Activity ID": 13, "Activity Date": 15, "Activity Time": 13,
    "Activity Type": 18, "Subject": 26, "Activity Details": 34,
    "Activity Status": 16, "Direction": 16, "Outcome": 21,
    "Lead ID": 14, "Customer ID": 15, "Deal ID": 14, "Task ID": 14,
    "Contact ID": 14, "Activity Owner": 18, "Duration (Minutes)": 19,
    "Created Date": 15, "Last Updated Date": 18,
}


def _validation(ws, kind, formula1, cell_range, *, operator=None,
                formula2=None, allow_blank=True, message=None):
    kwargs = {"type": kind, "formula1": formula1, "allow_blank": allow_blank}
    if operator:
        kwargs["operator"] = operator
    if formula2 is not None:
        kwargs["formula2"] = formula2
    rule = DataValidation(**kwargs)
    rule.showErrorMessage = True
    rule.errorTitle = "Invalid activity entry"
    rule.error = message or "Enter a value allowed by the Activities rules."
    rule.showInputMessage = True
    rule.promptTitle = "Activities"
    rule.prompt = "Link each Activity to at least one valid Lead, Customer or Deal."
    ws.add_data_validation(rule)
    rule.add(cell_range)
    return rule


def _build_quick_entry_panel(ws):
    title_block(
        ws, "ACTIVITIES",
        "Record completed interactions and scheduled events. Tasks remain the place for work that still needs to be done.",
        len(HEADERS),
    )
    ws.merge_cells("A3:R3")
    ws["A3"] = (
        "Quick-entry layout only — permanent Activity ID allocation, controlled Save, "
        "relationship lookup and automatic Last Contact Date updates are not connected."
    )
    style_note(ws["A3"], emphasis=True)
    section_heading(ws, 4, 1, 18, "QUICK ACTIVITY ENTRY")

    fields = (
        ("Activity Date", "Activity Time", "Activity Type"),
        ("Subject", "Activity Status", "Direction"),
        ("Outcome", "Lead ID", "Customer ID"),
        ("Deal ID", "Task ID", "Activity Owner"),
        ("Contact ID", "Contact Name (auto)", "Duration (Minutes)"),
    )
    input_cells = {}
    for row_index, labels in enumerate(fields):
        label_row = 5 + row_index * 2
        value_row = label_row + 1
        for index, label in enumerate(labels):
            start_col = 1 + index * 6
            ws.merge_cells(start_row=label_row, start_column=start_col,
                           end_row=label_row, end_column=start_col + 2)
            ws.merge_cells(start_row=value_row, start_column=start_col,
                           end_row=value_row, end_column=start_col + 4)
            label_cell = ws.cell(label_row, start_col, label.upper())
            label_cell.font = Font(name="Aptos", size=8, bold=True, color=PALETTE["muted"])
            label_cell.alignment = Alignment(vertical="center", wrap_text=True)
            input_cell = ws.cell(value_row, start_col)
            style_input_cell(input_cell)
            protection = copy(input_cell.protection)
            protection.locked = False
            input_cell.protection = protection
            input_cell.comment = Comment(
                "Quick-entry field only. A controlled Save workflow is not yet connected.",
                "CRM",
            )
            input_cells[label] = input_cell.coordinate
        ws.row_dimensions[label_row].height = 17
        ws.row_dimensions[value_row].height = 23

    for field, fmt in (("Activity Date", "dd-mmm-yyyy"), ("Activity Time", "hh:mm")):
        ws[input_cells[field]].number_format = fmt
    ws[input_cells["Activity Type"]].comment = Comment(
        "Default choices mirror Settings. The combined Settings-backed dropdown integration is a separate step.",
        "CRM",
    )
    ws.merge_cells("A15:R15")
    ws["A15"] = (
        "Required link: enter at least one Lead ID, Customer ID or Deal ID. "
        "Task ID is optional and cannot replace the primary CRM-record link."
    )
    style_note(ws["A15"], emphasis=True)
    return input_cells


def build_activities_sheet(workbook: Workbook, *, rows: int = 25):
    """Add the approved 18-column Activities worksheet scaffold."""
    if "Activities" in workbook.sheetnames:
        raise ValueError("Workbook already contains an Activities worksheet; refusing to overwrite it.")
    if rows < 1:
        raise ValueError("rows must be at least 1")

    ws = workbook.create_sheet("Activities")
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 60
    ws.sheet_properties.tabColor = PALETTE["teal"]
    quick_entry_cells = _build_quick_entry_panel(ws)

    result = build_data_entry_template(
        ws,
        "ACTIVITY REGISTER",
        "One row per interaction or scheduled event. Repeated activities with the same record are valid.",
        HEADERS,
        rows=rows,
        input_columns=INPUT_COLUMNS,
        required_columns=REQUIRED_COLUMNS,
        table_name="tblActivities",
        instructions=(
            "Cream = editable input; grey = system-managed. Activity ID, Created Date and "
            "Last Updated Date are fixed system values supplied by the controlled workflow."
        ),
        column_widths=COLUMN_WIDTHS,
        start_row=16,
    )
    first, last = result["first_data_row"], result["last_data_row"]
    add_duplicate_id_controls(ws, column_letter="A", first_row=first, last_row=last, header_row=result["header_row"], entity_name="Activity")
    result["quick_entry_cells"] = quick_entry_cells

    for row in range(first, last + 1):
        for col in (2, 17, 18):
            ws.cell(row, col).number_format = "dd-mmm-yyyy"
        ws.cell(row, 3).number_format = "hh:mm"
        ws.cell(row, 16).number_format = "0"
        for col in (1, 10, 11, 12, 13, 14):
            ws.cell(row, col).number_format = "@"
        ws.row_dimensions[row].height = 32
        for col, header in enumerate(HEADERS, 1):
            cell = ws.cell(row, col)
            protection = copy(cell.protection)
            protection.locked = header not in INPUT_COLUMNS
            cell.protection = protection
            if header in ("Subject", "Activity Details"):
                cell.alignment = cell.alignment.copy(wrap_text=True, vertical="top")

    # Provisional lists; a following integration step replaces these with live Settings ranges.
    _validation(ws, "date", "DATE(1900,1,1)", f"B{first}:B{last}",
                operator="between", formula2="DATE(9999,12,31)", allow_blank=False)
    _validation(ws, "list", '"' + ",".join(ACTIVITY_TYPES) + '"',
                f"D{first}:D{last}", allow_blank=False)
    _validation(ws, "textLength", "1", f"E{first}:E{last}",
                operator="greaterThanOrEqual", allow_blank=False)
    _validation(ws, "list", '"' + ",".join(ACTIVITY_STATUSES) + '"',
                f"G{first}:G{last}", allow_blank=False)
    _validation(ws, "list", '"' + ",".join(DIRECTIONS) + '"', f"H{first}:H{last}")
    _validation(ws, "list", '"' + ",".join(OUTCOMES) + '"', f"I{first}:I{last}")
    _validation(
        ws, "custom", f'=OR($J{first}<>"",$K{first}<>"",$L{first}<>"")',
        f"J{first}:M{last}",
        message="An Activity must link to at least one Lead ID, Customer ID or Deal ID. Task ID alone is not enough.",
    )
    _validation(ws, "whole", "0", f"P{first}:P{last}", operator="greaterThanOrEqual")
    _validation(ws, "date", "DATE(1900,1,1)", f"Q{first}:R{last}",
                operator="between", formula2="DATE(9999,12,31)")

    # The quick-entry panel has matching provisional dropdowns and basic input checks.
    _validation(ws, "date", "DATE(1900,1,1)", quick_entry_cells["Activity Date"],
                operator="between", formula2="DATE(9999,12,31)")
    _validation(ws, "list", '"' + ",".join(ACTIVITY_TYPES) + '"', quick_entry_cells["Activity Type"])
    _validation(ws, "list", '"' + ",".join(ACTIVITY_STATUSES) + '"', quick_entry_cells["Activity Status"])
    _validation(ws, "list", '"' + ",".join(DIRECTIONS) + '"', quick_entry_cells["Direction"])
    _validation(ws, "list", '"' + ",".join(OUTCOMES) + '"', quick_entry_cells["Outcome"])
    # The quick-entry panel must enforce the same primary-record link rule as the register.
    primary_link_refs = []
    for field in ("Lead ID", "Customer ID", "Deal ID"):
        col_letter, row_number = coordinate_from_string(quick_entry_cells[field])
        primary_link_refs.append(f"${col_letter}${row_number}")
    quick_link_formula = "=OR(" + ",".join(f'{ref}<>""' for ref in primary_link_refs) + ")"
    for field in ("Lead ID", "Customer ID", "Deal ID", "Task ID"):
        _validation(
            ws, "custom", quick_link_formula, quick_entry_cells[field],
            message="Enter at least one Lead ID, Customer ID or Deal ID. Task ID alone is not enough.",
        )

    status_range = f"G{first}:G{last}"
    ws.conditional_formatting.add(
        status_range,
        FormulaRule(formula=[f'G{first}="Completed"'], fill=solid_fill(PALETTE["success"])),
    )
    ws.conditional_formatting.add(
        status_range,
        FormulaRule(formula=[f'G{first}="Planned"'], fill=solid_fill(PALETTE["warning"])),
    )
    ws.conditional_formatting.add(
        status_range,
        FormulaRule(formula=[f'G{first}="Cancelled"'], fill=solid_fill(PALETTE["soft_grey"])),
    )
    ws.conditional_formatting.add(
        f"B{first}:B{last}",
        FormulaRule(
            formula=[f'AND($G{first}="Completed",$B{first}>TODAY())'],
            fill=solid_fill(PALETTE["danger"]),
        ),
    )
    ws.conditional_formatting.add(
        f"B{first}:B{last}",
        FormulaRule(
            formula=[f'AND($G{first}="Planned",$B{first}<TODAY())'],
            fill=solid_fill(PALETTE["warning"]),
        ),
    )

    # Default to editable; users may optionally enable sheet protection in Excel.
    ws.protection.sheet = False
    ws.protection.autoFilter = False
    ws.protection.sort = False
    ws.protection.selectUnlockedCells = True

    note_row = last + 3
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=len(HEADERS))
    note = ws.cell(note_row, 1)
    note.value = (
        "IMPLEMENTATION BOUNDARY: This is the Activities layout and basic validation scaffold. "
        "It does not allocate Activity IDs, save records, validate linked IDs against source registers, "
        "update Lead/Customer Last Contact Date summaries, or track edits automatically. Created Date "
        "and Last Updated Date require fixed values from the controlled workflow; direct edits need "
        "a documented manual update until that workflow exists."
    )
    style_note(note, emphasis=True)
    note.fill = solid_fill(PALETTE["warning"])
    ws.row_dimensions[note_row].height = 50
    ws.print_area = f"A1:R{note_row}"
    ws.print_title_rows = "16:20"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = "66"  # ISO A2: larger sheet keeps all 18 columns legible
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    result.update({
        "worksheet": ws,
        "first_data_row": first,
        "last_data_row": last,
        "note_row": note_row,
        "table_name": "tblActivities",
        "system_columns": SYSTEM_COLUMNS,
    })
    return result

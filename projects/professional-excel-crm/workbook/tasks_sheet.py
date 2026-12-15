"""Build the approved Follow-ups & Tasks worksheet scaffold.

Tasks track future work; Activities record interactions. This builder creates
the editable register and entry panel only. Persistent IDs, record saving,
cross-register relationship resolution and summary updates belong to the
central CRM service and later workbook integrations.
"""
from __future__ import annotations

from copy import copy

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils.cell import coordinate_from_string

from template.design_system import (
    PALETTE, section_heading, solid_fill, style_input_cell, style_note,
    title_block,
)
from template.workbook_templates import build_data_entry_template
from workbook.id_validation import add_duplicate_id_controls

HEADERS = (
    "Task ID", "Task Title", "Task Details", "Task Type", "Task Status",
    "Priority", "Created Date", "Due Date", "Due Time", "Assigned To",
    "Lead ID", "Customer ID", "Deal ID", "Completion Activity ID",
    "Last Completed Date", "Completion Notes", "Reminder Date",
    "Last Updated Date",
)
INPUT_COLUMNS = (
    "Task ID", 
    "Task Title", "Task Details", "Task Type", "Task Status", "Priority",
    "Due Date", "Due Time", "Assigned To", "Lead ID", "Customer ID",
    "Deal ID", "Completion Activity ID", "Completion Notes", "Reminder Date",
)
SYSTEM_COLUMNS = ("Created Date", "Last Completed Date", "Last Updated Date")
REQUIRED_COLUMNS = ("Task Title", "Task Type", "Task Status", "Priority")
TASK_TYPES = (
    "Follow-up", "Call", "Email", "Meeting Preparation", "Send Proposal",
    "Internal Action", "Other",
)
TASK_STATUSES = ("To Do", "In Progress", "Waiting", "Completed", "Cancelled")
PRIORITIES = ("High", "Medium", "Low")
COLUMN_WIDTHS = {
    "Task ID": 13, "Task Title": 25, "Task Details": 32, "Task Type": 21,
    "Task Status": 16, "Priority": 12, "Created Date": 15, "Due Date": 15,
    "Due Time": 12, "Assigned To": 18, "Lead ID": 14, "Customer ID": 15,
    "Deal ID": 14, "Completion Activity ID": 22, "Last Completed Date": 19,
    "Completion Notes": 30, "Reminder Date": 16, "Last Updated Date": 18,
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
    rule.errorTitle = "Invalid Task entry"
    rule.error = message or "Enter a value allowed by the Follow-ups & Tasks rules."
    rule.showInputMessage = True
    rule.promptTitle = "Follow-ups & Tasks"
    rule.prompt = (
        "Tasks track work still to be done. Use Activities for the interaction "
        "history after contact takes place."
    )
    ws.add_data_validation(rule)
    rule.add(cell_range)
    return rule


def _build_quick_entry_panel(ws):
    title_block(
        ws, "FOLLOW-UPS & TASKS",
        "Track future actions, ownership, due dates and completion. Activities record what happened; Tasks record what remains to be done.",
        len(HEADERS),
    )
    ws.merge_cells("A3:R3")
    ws["A3"] = (
        "Quick-entry layout only — permanent Task ID allocation, controlled Save, "
        "workspace authorization and central record persistence are not connected."
    )
    style_note(ws["A3"], emphasis=True)
    section_heading(ws, 4, 1, 18, "QUICK TASK ENTRY")

    fields = (
        ("Task Title", "Task Type", "Task Status"),
        ("Priority", "Due Date", "Due Time"),
        ("Assigned To", "Lead ID", "Customer ID"),
        ("Deal ID", "Completion Activity ID", "Completion Notes"),
        ("Reminder Date", "Task Details", "Created Date"),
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
            protection.locked = label == "Created Date"
            input_cell.protection = protection
            input_cell.comment = Comment(
                "System-managed preview field. The controlled CRM workflow supplies fixed Created Date values."
                if label == "Created Date"
                else "Quick-entry field only. A controlled Save workflow is not yet connected.",
                "CRM",
            )
            input_cells[label] = input_cell.coordinate
        ws.row_dimensions[label_row].height = 17
        ws.row_dimensions[value_row].height = 23

    for field in ("Due Date", "Reminder Date", "Created Date"):
        ws[input_cells[field]].number_format = "dd-mmm-yyyy"
    ws[input_cells["Due Time"]].number_format = "hh:mm"
    ws[input_cells["Task Details"]].alignment = Alignment(vertical="top", wrap_text=True)
    ws.merge_cells("A15:R15")
    ws["A15"] = (
        "CRM link rule: at least one Lead, Customer or Deal is required for normal Tasks. "
        "Internal Action may be unlinked. Completion Activity ID is optional and must refer "
        "to a Completed Activity linked back to this Task."
    )
    style_note(ws["A15"], emphasis=True)
    return input_cells


def build_tasks_sheet(workbook: Workbook, *, rows: int = 25):
    """Add the approved 18-column Follow-ups & Tasks worksheet scaffold."""
    if "Follow-ups & Tasks" in workbook.sheetnames:
        raise ValueError("Workbook already contains a Follow-ups & Tasks worksheet; refusing to overwrite it.")
    if rows < 1:
        raise ValueError("rows must be at least 1")

    ws = workbook.create_sheet("Follow-ups & Tasks")
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 60
    ws.sheet_properties.tabColor = "D97706"
    quick_entry_cells = _build_quick_entry_panel(ws)

    result = build_data_entry_template(
        ws,
        "TASK REGISTER",
        "One row per action. Use filters to review open, overdue, due-today, waiting, completed and cancelled Tasks.",
        HEADERS,
        rows=rows,
        input_columns=INPUT_COLUMNS,
        required_columns=REQUIRED_COLUMNS,
        table_name="tblTasks",
        instructions=(
            "Cream = editable input; grey = system-managed. Task ID, Created Date, "
            "Last Completed Date and Last Updated Date are fixed values supplied by the controlled workflow."
        ),
        column_widths=COLUMN_WIDTHS,
        start_row=16,
    )
    first, last = result["first_data_row"], result["last_data_row"]
    add_duplicate_id_controls(ws, column_letter="A", first_row=first, last_row=last, header_row=result["header_row"], entity_name="Task")
    result["quick_entry_cells"] = quick_entry_cells

    for row in range(first, last + 1):
        for col in (7, 8, 15, 17, 18):
            ws.cell(row, col).number_format = "dd-mmm-yyyy"
        ws.cell(row, 9).number_format = "hh:mm"
        for col in (1, 11, 12, 13, 14):
            ws.cell(row, col).number_format = "@"
        ws.row_dimensions[row].height = 32
        for col, header in enumerate(HEADERS, 1):
            cell = ws.cell(row, col)
            protection = copy(cell.protection)
            protection.locked = header not in INPUT_COLUMNS
            cell.protection = protection
            if header in ("Task Title", "Task Details", "Completion Notes"):
                cell.alignment = cell.alignment.copy(wrap_text=True, vertical="top")

    # Provisional lists are replaced by active Settings-backed options in integration.
    _validation(ws, "textLength", "1", f"B{first}:B{last}",
                operator="greaterThanOrEqual", allow_blank=False)
    _validation(ws, "list", '"' + ",".join(TASK_TYPES) + '"',
                f"D{first}:D{last}", allow_blank=False)
    _validation(ws, "list", '"' + ",".join(TASK_STATUSES) + '"',
                f"E{first}:E{last}", allow_blank=False)
    _validation(ws, "list", '"' + ",".join(PRIORITIES) + '"',
                f"F{first}:F{last}", allow_blank=False)
    _validation(ws, "date", "DATE(1900,1,1)", f"G{first}:G{last}",
                operator="between", formula2="DATE(9999,12,31)")
    _validation(ws, "date", "DATE(1900,1,1)", f"H{first}:H{last}",
                operator="between", formula2="DATE(9999,12,31)")
    _validation(ws, "date", "DATE(1900,1,1)", f"O{first}:O{last}",
                operator="between", formula2="DATE(9999,12,31)")
    _validation(ws, "date", "DATE(1900,1,1)", f"Q{first}:Q{last}",
                operator="between", formula2="DATE(9999,12,31)")
    _validation(ws, "date", "DATE(1900,1,1)", f"R{first}:R{last}",
                operator="between", formula2="DATE(9999,12,31)")
    _validation(ws, "time", "TIME(0,0,0)", f"I{first}:I{last}",
                operator="between", formula2="TIME(23,59,59)")
    _validation(
        ws, "custom", f'=OR($H{first}<>"",$I{first}="")', f"I{first}:I{last}",
        message="Due Time requires a Due Date.",
    )
    # Internal Action may be unlinked; other Task Types require one CRM record.
    relationship_formula = (
        f'=OR($D{first}="Internal Action",$K{first}<>"",$L{first}<>"",$M{first}<>"")'
    )
    _validation(
        ws, "custom", relationship_formula, f"K{first}:M{last}",
        message="Link a normal Task to at least one Lead ID, Customer ID or Deal ID. Internal Action may be unlinked.",
    )

    # Quick-entry panel controls mirror the provisional register choices.
    for field, values in (
        ("Task Type", TASK_TYPES), ("Task Status", TASK_STATUSES), ("Priority", PRIORITIES),
    ):
        _validation(ws, "list", '"' + ",".join(values) + '"', quick_entry_cells[field])
    _validation(ws, "date", "DATE(1900,1,1)", quick_entry_cells["Due Date"],
                operator="between", formula2="DATE(9999,12,31)")
    _validation(ws, "date", "DATE(1900,1,1)", quick_entry_cells["Reminder Date"],
                operator="between", formula2="DATE(9999,12,31)")
    _validation(ws, "time", "TIME(0,0,0)", quick_entry_cells["Due Time"],
                operator="between", formula2="TIME(23,59,59)")
    quick_link_refs = []
    for field in ("Lead ID", "Customer ID", "Deal ID"):
        col_letter, row_number = coordinate_from_string(quick_entry_cells[field])
        quick_link_refs.append("$" + col_letter + "$" + str(row_number))
    quick_link_formula = (
        f'=OR({quick_entry_cells["Task Type"]}="Internal Action",'
        + ",".join(f'{ref}<>""' for ref in quick_link_refs) + ')'
    )
    for field in ("Lead ID", "Customer ID", "Deal ID"):
        _validation(
            ws, "custom", quick_link_formula, quick_entry_cells[field],
            message="Link a normal Task to at least one Lead ID, Customer ID or Deal ID. Internal Action may be unlinked.",
        )

    # Keep open, due-today, overdue and high-priority states distinguishable.
    status_range = f"E{first}:E{last}"
    for status, color in (
        ("To Do", PALETTE["blue"]), ("In Progress", PALETTE["warning"]),
        ("Waiting", "7C3AED"), ("Completed", PALETTE["success"]),
        ("Cancelled", PALETTE["soft_grey"]),
    ):
        ws.conditional_formatting.add(
            status_range,
            FormulaRule(formula=[f'E{first}="{status}"'], fill=solid_fill(color)),
        )
    ws.conditional_formatting.add(
        f"H{first}:H{last}",
        FormulaRule(
            formula=[f'AND($H{first}<TODAY(),$H{first}<>"",OR($E{first}="To Do",$E{first}="In Progress",$E{first}="Waiting"))'],
            fill=solid_fill(PALETTE["danger"]),
        ),
    )
    ws.conditional_formatting.add(
        f"H{first}:H{last}",
        FormulaRule(
            formula=[f'AND($H{first}=TODAY(),OR($E{first}="To Do",$E{first}="In Progress",$E{first}="Waiting"))'],
            fill=solid_fill(PALETTE["warning"]),
        ),
    )
    ws.conditional_formatting.add(
        f"B{first}:B{last}",
        FormulaRule(formula=[f'AND($H{first}="",$E{first}<>"Completed",$E{first}<>"Cancelled")'],
                    fill=solid_fill(PALETTE["soft_grey"])),
    )
    ws.conditional_formatting.add(
        f"F{first}:F{last}",
        FormulaRule(formula=[f'F{first}="High"'], fill=solid_fill(PALETTE["danger"])),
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
        "IMPLEMENTATION BOUNDARY: This is the Tasks layout and basic validation scaffold. "
        "It does not allocate Task IDs, save records, resolve Lead/Customer/Deal/Activity links against "
        "source registers, validate Completion Activity back-links, update Next Follow-up Date summaries, "
        "send reminders or track edits automatically. The central service remains authoritative; workbook "
        "dropdowns are convenience controls only."
    )
    style_note(note, emphasis=True)
    note.fill = solid_fill(PALETTE["warning"])
    ws.row_dimensions[note_row].height = 52
    ws.print_area = f"A1:R{note_row}"
    ws.print_title_rows = "16:20"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = "66"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    result.update({
        "worksheet": ws,
        "first_data_row": first,
        "last_data_row": last,
        "note_row": note_row,
        "table_name": "tblTasks",
        "system_columns": SYSTEM_COLUMNS,
    })
    return result

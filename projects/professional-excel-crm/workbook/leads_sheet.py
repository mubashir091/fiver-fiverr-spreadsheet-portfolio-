"""Build the first Leads worksheet presentation and validation scaffold.

This is not a live record-creation workflow: permanent IDs, save/convert actions,
and Activity/Task-derived dates require the approved central service integration.
"""
from __future__ import annotations

from copy import copy

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font
from openpyxl.worksheet.datavalidation import DataValidation

from template.design_system import (
    PALETTE,
    section_heading,
    solid_fill,
    style_formula_cell,
    style_input_cell,
    style_note,
    style_status,
    title_block,
)
from template.workbook_templates import build_data_entry_template
from workbook.id_validation import add_duplicate_id_controls

HEADERS = (
    "Lead ID", "Date Added", "First Name", "Last Name", "Job Title", "Company",
    "Email", "Phone", "Website", "Lead Source", "Lead Owner", "Status",
    "Priority", "Estimated Value", "Qualification Notes", "Last Contact Date",
    "Next Follow-up Date", "Customer ID", "Conversion Date", "Lost Reason",
    "Last Updated Date",
)
INPUT_COLUMNS = (
    "Lead ID", 
    "Date Added", "First Name", "Last Name", "Job Title", "Company", "Email",
    "Phone", "Website", "Lead Source", "Lead Owner", "Status", "Priority",
    "Estimated Value", "Qualification Notes", "Lost Reason",
)
CALCULATED_COLUMNS = ("Last Contact Date", "Next Follow-up Date")
SYSTEM_COLUMNS = ("Customer ID", "Conversion Date", "Last Updated Date")
REQUIRED_COLUMNS = ("Date Added", "Lead Source", "Status", "Priority")
SOURCE_OPTIONS = ("Website", "Referral", "Social Media", "Email", "Phone", "Event", "Other")
STATUS_OPTIONS = ("New", "Contacted", "Qualified", "Unqualified", "Converted", "Lost")
PRIORITY_OPTIONS = ("High", "Medium", "Low")
LOST_REASON_OPTIONS = ("No Response", "Not a Fit", "Budget", "Chose Competitor", "Timing", "Other")
COLUMN_WIDTHS = {
    "Lead ID": 10, "Date Added": 11, "First Name": 11, "Last Name": 11,
    "Job Title": 12, "Company": 14, "Email": 17, "Phone": 11, "Website": 15,
    "Lead Source": 12, "Lead Owner": 12, "Status": 11, "Priority": 9,
    "Estimated Value": 12, "Qualification Notes": 18, "Last Contact Date": 13,
    "Next Follow-up Date": 14, "Customer ID": 11, "Conversion Date": 12,
    "Lost Reason": 13, "Last Updated Date": 13,
}


def _validation(ws, kind, formula1, cell_range, *, operator=None, formula2=None,
                allow_blank=True, title="Invalid lead entry", message=None):
    kwargs = {"type": kind, "formula1": formula1, "allow_blank": allow_blank}
    if operator:
        kwargs["operator"] = operator
    if formula2 is not None:
        kwargs["formula2"] = formula2
    rule = DataValidation(**kwargs)
    rule.showErrorMessage = True
    rule.errorTitle = title
    rule.error = message or "Enter a value allowed by the Leads worksheet rules."
    rule.showInputMessage = True
    rule.promptTitle = "Leads"
    rule.prompt = "Use the approved values and keep system-managed fields unchanged."
    ws.add_data_validation(rule)
    rule.add(cell_range)
    return rule


def _build_quick_entry_panel(ws):
    title_block(
        ws,
        "LEAD MANAGEMENT",
        "Capture and qualify prospects. Keep each lead as one record in the register below.",
        len(HEADERS),
    )
    ws.merge_cells("A3:U3")
    ws["A3"] = (
        "Quick intake layout only — the controlled Save action and permanent Lead ID "
        "allocation will be connected through the CRM service. This panel does not submit records."
    )
    style_note(ws["A3"], emphasis=True)
    section_heading(ws, 4, 1, 20, "QUICK LEAD INTAKE")

    fields = (
        ("First Name", "Last Name", "Company", "Email", "Phone"),
        ("Lead Source", "Lead Owner", "Status", "Priority", "Estimated Value"),
    )
    input_cells = {}
    for field_row, labels in enumerate(fields):
        label_row = 5 + field_row * 2
        value_row = label_row + 1
        for index, label in enumerate(labels):
            start_col = 1 + index * 4
            label_start, label_end = start_col, start_col + 1
            input_start, input_end = start_col + 2, start_col + 3
            ws.merge_cells(start_row=label_row, start_column=label_start,
                           end_row=label_row, end_column=label_end)
            ws.merge_cells(start_row=value_row, start_column=input_start,
                           end_row=value_row, end_column=input_end)
            label_cell = ws.cell(label_row, label_start, label.upper())
            label_cell.font = Font(name="Aptos", size=8, bold=True, color=PALETTE["muted"])
            label_cell.alignment = Alignment(vertical="center", wrap_text=True)
            input_cell = ws.cell(value_row, input_start)
            style_input_cell(input_cell)
            input_cell.protection = copy(input_cell.protection)
            input_cell.protection = input_cell.protection.copy(locked=False)
            input_cell.comment = Comment(
                "Intake-panel field only. A controlled Save workflow is not yet connected.",
                "CRM",
            )
            input_cells[label] = input_cell.coordinate
        ws.row_dimensions[label_row].height = 18
        ws.row_dimensions[value_row].height = 25

    ws["K8"].comment = Comment(
        "Default choices for this review scaffold. Production dropdowns will resolve through Settings.",
        "CRM",
    )
    ws["G8"].comment = Comment(
        "Owner selection will be connected to workspace-scoped Settings identities.",
        "CRM",
    )
    ws["S8"].number_format = '#,##0.00;[Red](#,##0.00);-'
    ws["S8"].comment = Comment(
        "Display format follows the workbook reporting currency after Settings integration.",
        "CRM",
    )
    return input_cells


def build_leads_sheet(workbook: Workbook, *, rows: int = 25):
    """Add the approved 21-column Leads worksheet scaffold without overwriting."""
    if "Leads" in workbook.sheetnames:
        raise ValueError("Workbook already contains a Leads worksheet; refusing to overwrite it.")
    if rows < 1:
        raise ValueError("rows must be at least 1")

    ws = workbook.create_sheet("Leads")
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 60
    ws.sheet_properties.tabColor = PALETTE["blue"]
    quick_entry_cells = _build_quick_entry_panel(ws)

    result = build_data_entry_template(
        ws,
        "LEAD REGISTER",
        "One row per prospect. Use filters to review ownership, status, priority and follow-up.",
        HEADERS,
        rows=rows,
        input_columns=INPUT_COLUMNS,
        formula_columns=CALCULATED_COLUMNS,
        required_columns=REQUIRED_COLUMNS,
        table_name="tblLeads",
        instructions=(
            "Cream = editable input; blue = calculated from Activities/Tasks; grey = system-managed. "
            "Lead ID is editable; duplicate current IDs are flagged."
        ),
        column_widths=COLUMN_WIDTHS,
        start_row=9,
    )
    first, last = result["first_data_row"], result["last_data_row"]
    add_duplicate_id_controls(ws, column_letter="A", first_row=first, last_row=last, header_row=result["header_row"], entity_name="Lead")
    legend_row = result["header_row"] - 1
    for cell_range in (
        f"A{legend_row}:C{legend_row}",
        f"D{legend_row}:F{legend_row}",
        f"G{legend_row}:I{legend_row}",
    ):
        ws.merge_cells(cell_range)
    ws.cell(legend_row, 1, "EDITABLE INPUT")
    style_input_cell(ws.cell(legend_row, 1))
    ws.cell(legend_row, 4, "CALCULATED FIELD")
    style_formula_cell(ws.cell(legend_row, 4))
    ws.cell(legend_row, 7, "* REQUIRED FIELD")
    ws.cell(legend_row, 7).font = Font(name="Aptos", size=9, bold=True, color="9A3412")
    ws.cell(legend_row, 7).alignment = Alignment(vertical="center")
    ws.row_dimensions[legend_row].height = 22
    ws.row_dimensions[result["header_row"]].height = 34
    result["quick_entry_cells"] = quick_entry_cells

    # Format dates, monetary values and text identifiers without coercing phone numbers.
    for row in range(first, last + 1):
        for col in (2, 16, 17, 19, 21):
            ws.cell(row, col).number_format = "dd-mmm-yyyy"
        ws.cell(row, 14).number_format = '#,##0.00;[Red](#,##0.00);-'
        for col in (1, 7, 8, 9, 18):
            ws.cell(row, col).number_format = "@"
        ws.row_dimensions[row].height = 28
        for col in range(1, len(HEADERS) + 1):
            cell = ws.cell(row, col)
            protection = copy(cell.protection)
            protection.locked = HEADERS[col - 1] not in INPUT_COLUMNS
            cell.protection = protection

    # Data validation uses the approved default labels pending live Settings linkage.
    _validation(ws, "date", "DATE(1900,1,1)", f"B{first}:B{last}",
                operator="between", formula2="DATE(9999,12,31)", allow_blank=False)
    _validation(ws, "list", '"' + ",".join(SOURCE_OPTIONS) + '"',
                f"J{first}:J{last}", allow_blank=False)
    _validation(ws, "list", '"' + ",".join(STATUS_OPTIONS) + '"',
                f"L{first}:L{last}", allow_blank=False)
    _validation(ws, "list", '"' + ",".join(PRIORITY_OPTIONS) + '"',
                f"M{first}:M{last}", allow_blank=False)
    _validation(ws, "decimal", "0", f"N{first}:N{last}",
                operator="greaterThanOrEqual")
    _validation(ws, "list", '"' + ",".join(LOST_REASON_OPTIONS) + '"',
                f"T{first}:T{last}")
    _validation(
        ws, "custom", f'=COUNTA($C{first}:$D{first},$F{first})>0',
        f"C{first}:F{last}", allow_blank=True,
        message="Enter at least a first name, last name, or company for each lead.",
    )
    _validation(
        ws, "custom",
        f'=OR($L{first}<>"Lost",LEN(TRIM($T{first}))>0)',
        f"L{first}:L{last}",
        message="A Lost lead must have a Lost Reason.",
    )
    _validation(
        ws, "custom",
        f'=OR($L{first}<>"Lost",LEN(TRIM(T{first}))>0)',
        f"T{first}:T{last}",
        message="A Lost lead must have a Lost Reason.",
    )
    _validation(
        ws, "custom",
        f'=OR($L{first}<>"Converted",AND($R{first}<>"",$S{first}<>""))',
        f"L{first}:L{last}",
        message="A Converted lead must be linked to a Customer and have a Conversion Date.",
    )

    # The intake panel uses the same provisional dropdown choices as the register.
    _validation(ws, "list", '"' + ",".join(SOURCE_OPTIONS) + '"',
                quick_entry_cells["Lead Source"])
    _validation(ws, "list", '"' + ",".join(STATUS_OPTIONS) + '"',
                quick_entry_cells["Status"])
    _validation(ws, "list", '"' + ",".join(PRIORITY_OPTIONS) + '"',
                quick_entry_cells["Priority"])
    _validation(ws, "decimal", "0", quick_entry_cells["Estimated Value"],
                operator="greaterThanOrEqual")

    # Semantic formatting reflects real values; formulas and source dates remain unimplemented.
    status_range = f"L{first}:L{last}"
    ws.conditional_formatting.add(
        status_range,
        FormulaRule(formula=[f'L{first}="Converted"'], fill=solid_fill(PALETTE["success"])),
    )
    ws.conditional_formatting.add(
        status_range,
        FormulaRule(formula=[f'L{first}="Lost"'], fill=solid_fill(PALETTE["danger"])),
    )
    ws.conditional_formatting.add(
        status_range,
        FormulaRule(formula=[f'L{first}="Qualified"'], fill=solid_fill(PALETTE["pale_teal"])),
    )
    ws.conditional_formatting.add(
        f"Q{first}:Q{last}",
        FormulaRule(formula=[f'AND(Q{first}<TODAY(),Q{first}<>"",L{first}<>"Converted",L{first}<>"Lost")'],
                    fill=solid_fill(PALETTE["danger"])),
    )

    # The table remains a structured Excel Table. Input cells are editable;
    # calculated and system-managed columns are protected.
    # Default to editable; users may optionally enable sheet protection in Excel.
    ws.protection.sheet = False
    ws.protection.autoFilter = False
    ws.protection.sort = False
    ws.protection.selectUnlockedCells = True

    note_row = last + 3
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=len(HEADERS))
    note = ws.cell(note_row, 1)
    note.value = (
        "IMPLEMENTATION BOUNDARY: This is the Leads layout and validation stage. "
        "Permanent ID allocation, saving from the intake panel, controlled conversion, "
        "duplicate review, Last Contact Date and Next Follow-up Date are not yet connected. "
        "Those require the central CRM service and the Customers, Activities and Tasks workflows. "
        "Default dropdown labels will be linked to Settings in a later integration stage."
    )
    style_note(note, emphasis=True)
    note.fill = solid_fill(PALETTE["warning"])
    ws.row_dimensions[note_row].height = 42
    ws.print_area = f"A1:U{note_row}"
    ws.print_title_rows = "9:13"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    result.update({
        "worksheet": ws,
        "first_data_row": first,
        "last_data_row": last,
        "note_row": note_row,
        "table_name": "tblLeads",
        "system_columns": SYSTEM_COLUMNS,
    })
    return result

"""Build the first Customers worksheet presentation and validation scaffold.

This is not a live record-creation or Lead conversion workflow. Permanent IDs,
duplicate review, conversion, and Activity/Task-derived dates require the
approved central CRM service integration.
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
    title_block,
)
from template.workbook_templates import build_data_entry_template
from workbook.id_validation import add_duplicate_id_controls

HEADERS = (
    "Customer ID", "Date Added", "Origin Lead ID", "First Name", "Last Name",
    "Job Title", "Company", "Customer Type", "Email", "Phone", "Website",
    "Customer Since", "Customer Status", "Customer Owner", "Last Contact Date",
    "Next Follow-up Date", "Customer Notes", "Last Updated Date",
)
INPUT_COLUMNS = (
    "Customer ID", 
    "Date Added", "First Name", "Last Name", "Job Title", "Company",
    "Customer Type", "Email", "Phone", "Website", "Customer Since",
    "Customer Status", "Customer Owner", "Customer Notes",
)
CALCULATED_COLUMNS = ("Last Contact Date", "Next Follow-up Date")
SYSTEM_COLUMNS = ("Origin Lead ID", "Last Updated Date")
REQUIRED_COLUMNS = ("Date Added", "Customer Type", "Customer Since", "Customer Status")
CUSTOMER_TYPE_OPTIONS = ("Individual", "Business")
CUSTOMER_STATUS_OPTIONS = ("Active", "Inactive", "On Hold")
COLUMN_WIDTHS = {
    "Customer ID": 12, "Date Added": 12, "Origin Lead ID": 14,
    "First Name": 13, "Last Name": 13, "Job Title": 14, "Company": 18,
    "Customer Type": 14, "Email": 20, "Phone": 13, "Website": 17,
    "Customer Since": 15, "Customer Status": 15, "Customer Owner": 15,
    "Last Contact Date": 16, "Next Follow-up Date": 17,
    "Customer Notes": 25, "Last Updated Date": 16,
}


def _validation(ws, kind, formula1, cell_range, *, operator=None, formula2=None,
                allow_blank=True, title="Invalid customer entry", message=None):
    kwargs = {"type": kind, "formula1": formula1, "allow_blank": allow_blank}
    if operator:
        kwargs["operator"] = operator
    if formula2 is not None:
        kwargs["formula2"] = formula2
    rule = DataValidation(**kwargs)
    rule.showErrorMessage = True
    rule.errorTitle = title
    rule.error = message or "Enter a value allowed by the Customers worksheet rules."
    rule.showInputMessage = True
    rule.promptTitle = "Customers"
    rule.prompt = "Follow the Individual/Business identity rules and keep system fields unchanged."
    ws.add_data_validation(rule)
    rule.add(cell_range)
    return rule


def _build_quick_entry_panel(ws):
    title_block(
        ws,
        "CUSTOMER MANAGEMENT",
        "Maintain one current profile per customer. Keep detailed interactions in Activities and tasks in Follow-ups & Tasks.",
        len(HEADERS),
    )
    ws.merge_cells("A3:R3")
    ws["A3"] = (
        "Quick intake layout only — permanent Customer ID allocation and the controlled "
        "Save/Lead conversion workflow will be connected through the CRM service. This panel does not submit records."
    )
    style_note(ws["A3"], emphasis=True)
    section_heading(ws, 4, 1, 16, "QUICK CUSTOMER INTAKE")

    fields = (
        ("Customer Type", "First Name", "Last Name", "Company"),
        ("Email", "Phone", "Customer Status", "Customer Owner"),
    )
    input_cells = {}
    for field_row, labels in enumerate(fields):
        label_row = 5 + field_row * 2
        value_row = label_row + 1
        for index, label in enumerate(labels):
            start_col = 1 + index * 4
            ws.merge_cells(start_row=label_row, start_column=start_col,
                           end_row=label_row, end_column=start_col + 1)
            ws.merge_cells(start_row=value_row, start_column=start_col + 2,
                           end_row=value_row, end_column=start_col + 3)
            label_cell = ws.cell(label_row, start_col, label.upper())
            label_cell.font = Font(name="Aptos", size=8, bold=True, color=PALETTE["muted"])
            label_cell.alignment = Alignment(vertical="center", wrap_text=True)
            input_cell = ws.cell(value_row, start_col + 2)
            style_input_cell(input_cell)
            protection = copy(input_cell.protection)
            protection.locked = False
            input_cell.protection = protection
            input_cell.comment = Comment(
                "Intake-panel field only. A controlled Save workflow is not yet connected.",
                "CRM",
            )
            input_cells[label] = input_cell.coordinate
        ws.row_dimensions[label_row].height = 18
        ws.row_dimensions[value_row].height = 25

    ws[input_cells["Customer Type"]].comment = Comment(
        "Default choices are Individual and Business. Production values will resolve through Settings.",
        "CRM",
    )
    ws[input_cells["Customer Status"]].comment = Comment(
        "Default choices are Active, Inactive and On Hold. Production values will resolve through Settings.",
        "CRM",
    )
    ws[input_cells["Customer Owner"]].comment = Comment(
        "Owner selection will resolve through the shared workspace-scoped Owners table.",
        "CRM",
    )
    return input_cells


def build_customers_sheet(workbook: Workbook, *, rows: int = 25):
    """Add the approved 18-column Customers worksheet scaffold without overwriting."""
    if "Customers" in workbook.sheetnames:
        raise ValueError("Workbook already contains a Customers worksheet; refusing to overwrite it.")
    if rows < 1:
        raise ValueError("rows must be at least 1")

    ws = workbook.create_sheet("Customers")
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 70
    ws.sheet_properties.tabColor = PALETTE["teal"]
    quick_entry_cells = _build_quick_entry_panel(ws)

    result = build_data_entry_template(
        ws,
        "CUSTOMER REGISTER",
        "One row per customer. Use filters to review type, status, ownership and follow-up.",
        HEADERS,
        rows=rows,
        input_columns=INPUT_COLUMNS,
        formula_columns=CALCULATED_COLUMNS,
        required_columns=REQUIRED_COLUMNS,
        table_name="tblCustomers",
        instructions=(
            "Cream = editable input; blue = calculated from Activities/Tasks; grey = system-managed. "
            "Customer ID is editable; duplicate current IDs are flagged. Origin Lead ID remains system-managed."
        ),
        column_widths=COLUMN_WIDTHS,
        start_row=9,
    )
    first, last = result["first_data_row"], result["last_data_row"]
    add_duplicate_id_controls(ws, column_letter="A", first_row=first, last_row=last, header_row=result["header_row"], entity_name="Customer")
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

    for row in range(first, last + 1):
        for col in (2, 12, 15, 16, 18):
            ws.cell(row, col).number_format = "dd-mmm-yyyy"
        for col in (1, 3, 9, 10, 11):
            ws.cell(row, col).number_format = "@"
        ws.row_dimensions[row].height = 28
        for col in range(1, len(HEADERS) + 1):
            cell = ws.cell(row, col)
            protection = copy(cell.protection)
            protection.locked = HEADERS[col - 1] not in INPUT_COLUMNS
            cell.protection = protection

    # Default labels mirror Settings; live Settings-backed ranges are a later integration.
    _validation(ws, "date", "DATE(1900,1,1)", f"B{first}:B{last}",
                operator="between", formula2="DATE(9999,12,31)", allow_blank=False)
    _validation(ws, "list", '"' + ",".join(CUSTOMER_TYPE_OPTIONS) + '"',
                f"H{first}:H{last}", allow_blank=False)
    _validation(ws, "date", "DATE(1900,1,1)", f"L{first}:L{last}",
                operator="between", formula2="DATE(9999,12,31)", allow_blank=False)
    _validation(ws, "list", '"' + ",".join(CUSTOMER_STATUS_OPTIONS) + '"',
                f"M{first}:M{last}", allow_blank=False)

    identity_formula = (
        f'=AND(OR($H{first}<>"Business",$G{first}<>""),'
        f'OR($H{first}<>"Individual",COUNTA($D{first}:$E{first})>0))'
    )
    _validation(
        ws, "custom", identity_formula, f"H{first}:H{last}",
        message="Business customers need a Company; Individual customers need a First or Last Name.",
    )
    _validation(
        ws, "custom", identity_formula, f"D{first}:E{last}",
        message="Do not remove the last required name from an Individual customer.",
    )
    _validation(
        ws, "custom", identity_formula, f"G{first}:G{last}",
        message="Do not remove the Company from a Business customer.",
    )

    # Quick-intake dropdowns mirror the current Settings defaults.
    _validation(ws, "list", '"' + ",".join(CUSTOMER_TYPE_OPTIONS) + '"',
                quick_entry_cells["Customer Type"])
    _validation(ws, "list", '"' + ",".join(CUSTOMER_STATUS_OPTIONS) + '"',
                quick_entry_cells["Customer Status"])

    status_range = f"M{first}:M{last}"
    ws.conditional_formatting.add(
        status_range,
        FormulaRule(formula=[f'M{first}="Active"'], fill=solid_fill(PALETTE["success"])),
    )
    ws.conditional_formatting.add(
        status_range,
        FormulaRule(formula=[f'M{first}="Inactive"'], fill=solid_fill(PALETTE["soft_grey"])),
    )
    ws.conditional_formatting.add(
        status_range,
        FormulaRule(formula=[f'M{first}="On Hold"'], fill=solid_fill(PALETTE["warning"])),
    )
    ws.conditional_formatting.add(
        f"P{first}:P{last}",
        FormulaRule(
            formula=[f'AND(P{first}<TODAY(),P{first}<>"",M{first}<>"Inactive")'],
            fill=solid_fill(PALETTE["danger"]),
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
        "IMPLEMENTATION BOUNDARY: This is the Customers layout and validation stage. "
        "Permanent ID allocation, saving from the intake panel, duplicate-match review, "
        "Lead conversion, Last Contact Date and Next Follow-up Date are not yet connected. "
        "Those require the central CRM service and the Leads, Activities and Tasks workflows. "
        "Customer Owner will resolve through the shared Settings Owners table in a later integration."
    )
    style_note(note, emphasis=True)
    note.fill = solid_fill(PALETTE["warning"])
    ws.row_dimensions[note_row].height = 42
    ws.print_area = f"A1:R{note_row}"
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
        "table_name": "tblCustomers",
        "system_columns": SYSTEM_COLUMNS,
    })
    return result

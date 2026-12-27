"""Build the first Deals & Pipeline worksheet presentation scaffold.

Stage probability, weighted forecast formulas, validated Lead/Customer links,
and persistent closure-attribution snapshots require the Settings and central
CRM service integrations. They are deliberately not fabricated here.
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
    "Deal ID", "Deal Name", "Deal Description", "Lead ID", "Customer ID",
    "Date Created", "Deal Owner", "Deal Stage", "Stage Probability",
    "Deal Value", "Weighted Forecast Value", "Expected Close Date",
    "Actual Close Date", "Lost Reason", "Next Step", "Last Updated Date",
)
INPUT_COLUMNS = (
    "Deal ID", 
    "Deal Name", "Deal Description", "Lead ID", "Customer ID", "Date Created",
    "Deal Owner", "Deal Stage", "Deal Value", "Expected Close Date",
    "Actual Close Date", "Lost Reason", "Next Step",
)
CALCULATED_COLUMNS = ("Stage Probability", "Weighted Forecast Value")
SYSTEM_COLUMNS = ("Last Updated Date",)
REQUIRED_COLUMNS = ("Deal Name", "Date Created", "Deal Stage", "Deal Value")
STAGE_OPTIONS = (
    "Discovery", "Qualified", "Proposal", "Negotiation", "Closed Won", "Closed Lost",
)
LOST_REASON_OPTIONS = ("Other",)
COLUMN_WIDTHS = {
    "Deal ID": 12, "Deal Name": 22, "Deal Description": 28,
    "Lead ID": 13, "Customer ID": 14, "Date Created": 14,
    "Deal Owner": 16, "Deal Stage": 16, "Stage Probability": 17,
    "Deal Value": 16, "Weighted Forecast Value": 21,
    "Expected Close Date": 18, "Actual Close Date": 17,
    "Lost Reason": 18, "Next Step": 25, "Last Updated Date": 17,
}


def _validation(ws, kind, formula1, cell_range, *, operator=None, formula2=None,
                allow_blank=True, title="Invalid deal entry", message=None):
    kwargs = {"type": kind, "formula1": formula1, "allow_blank": allow_blank}
    if operator:
        kwargs["operator"] = operator
    if formula2 is not None:
        kwargs["formula2"] = formula2
    rule = DataValidation(**kwargs)
    rule.showErrorMessage = True
    rule.errorTitle = title
    rule.error = message or "Enter a value allowed by the Deals & Pipeline rules."
    rule.showInputMessage = True
    rule.promptTitle = "Deals & Pipeline"
    rule.prompt = "Choose a valid Lead or Customer link and follow the stage closure rules."
    ws.add_data_validation(rule)
    rule.add(cell_range)
    return rule


def _build_quick_entry_panel(ws):
    title_block(
        ws,
        "DEALS & PIPELINE",
        "Track opportunities separately from Leads and Customers. One Lead or Customer may have multiple Deals.",
        len(HEADERS),
    )
    ws.merge_cells("A3:P3")
    ws["A3"] = (
        "Quick intake layout only — the controlled Save action, permanent Deal ID allocation, "
        "relationship lookup and closure attribution will be connected through the CRM service. "
        "This panel does not submit records."
    )
    style_note(ws["A3"], emphasis=True)
    section_heading(ws, 4, 1, 16, "QUICK DEAL INTAKE")

    fields = (
        ("Deal Name", "Lead ID", "Customer ID", "Deal Stage"),
        ("Deal Value", "Expected Close Date", "Deal Owner", "Next Step"),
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

    ws[input_cells["Deal Stage"]].comment = Comment(
        "Default stages mirror Settings. The live Settings-backed stage list is a later integration.",
        "CRM",
    )
    ws[input_cells["Deal Owner"]].comment = Comment(
        "Owner selection will resolve through the shared workspace-scoped Owners table.",
        "CRM",
    )
    ws[input_cells["Deal Value"]].number_format = '#,##0.00;[Red](#,##0.00);-'
    return input_cells


def build_deals_sheet(workbook: Workbook, *, rows: int = 25):
    """Add the approved 16-column Deals & Pipeline worksheet scaffold."""
    if "Deals & Pipeline" in workbook.sheetnames:
        raise ValueError("Workbook already contains a Deals & Pipeline worksheet; refusing to overwrite it.")
    if rows < 1:
        raise ValueError("rows must be at least 1")

    ws = workbook.create_sheet("Deals & Pipeline")
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 65
    ws.sheet_properties.tabColor = PALETTE["blue"]
    quick_entry_cells = _build_quick_entry_panel(ws)

    result = build_data_entry_template(
        ws,
        "DEAL REGISTER",
        "One row per opportunity. Use filters to review stage, owner, value and expected close date.",
        HEADERS,
        rows=rows,
        input_columns=INPUT_COLUMNS,
        formula_columns=CALCULATED_COLUMNS,
        required_columns=REQUIRED_COLUMNS,
        table_name="tblDeals",
        instructions=(
            "Cream = editable input; blue = calculated from Settings; grey = system-managed. "
            "Deal ID is editable; duplicate current IDs are flagged."
        ),
        column_widths=COLUMN_WIDTHS,
        start_row=9,
    )
    first, last = result["first_data_row"], result["last_data_row"]
    add_duplicate_id_controls(ws, column_letter="A", first_row=first, last_row=last, header_row=result["header_row"], entity_name="Deal")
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
        for col in (6, 12, 13, 16):
            ws.cell(row, col).number_format = "dd-mmm-yyyy"
        for col in (1, 4, 5):
            ws.cell(row, col).number_format = "@"
        for col in (9,):
            ws.cell(row, col).number_format = "0.0%"
        for col in (10, 11):
            ws.cell(row, col).number_format = '#,##0.00;[Red](#,##0.00);-'
        ws.row_dimensions[row].height = 28
        for col in range(1, len(HEADERS) + 1):
            cell = ws.cell(row, col)
            protection = copy(cell.protection)
            protection.locked = HEADERS[col - 1] not in INPUT_COLUMNS
            cell.protection = protection

    # Default labels mirror Settings. Live Settings-backed ranges are a later integration.
    _validation(ws, "textLength", "1", f"B{first}:B{last}",
                operator="greaterThanOrEqual", allow_blank=False)
    _validation(ws, "date", "DATE(1900,1,1)", f"F{first}:F{last}",
                operator="between", formula2="DATE(9999,12,31)", allow_blank=False)
    _validation(ws, "list", '"' + ",".join(STAGE_OPTIONS) + '"',
                f"H{first}:H{last}", allow_blank=False)
    _validation(ws, "decimal", "0", f"J{first}:J{last}",
                operator="greaterThanOrEqual", allow_blank=False)
    _validation(ws, "date", "DATE(1900,1,1)", f"L{first}:M{last}",
                operator="between", formula2="DATE(9999,12,31)")
    _validation(ws, "list", '"' + ",".join(LOST_REASON_OPTIONS) + '"',
                f"N{first}:N{last}")
    relationship_formula = f'=OR($D{first}<>"",$E{first}<>"")'
    _validation(
        ws, "custom", relationship_formula, f"D{first}:E{last}",
        message="A Deal must be linked to at least one valid Lead ID or Customer ID.",
    )

    stage_formula = (
        f'=IF($H{first}="Closed Won",AND($M{first}<>"",$N{first}=""),'
        f'IF($H{first}="Closed Lost",AND($M{first}<>"",LEN(TRIM($N{first}))>0),'
        f'AND($L{first}<>"",$M{first}="",$N{first}="")))'
    )
    for cell_range in (
        f"H{first}:H{last}", f"L{first}:L{last}",
        f"M{first}:M{last}", f"N{first}:N{last}",
    ):
        _validation(
            ws, "custom", stage_formula, cell_range,
            message=(
                "Open Deals need Expected Close Date and no Actual Close Date/Lost Reason. "
                "Closed Won needs Actual Close Date and no Lost Reason. "
                "Closed Lost needs Actual Close Date and a Lost Reason."
            ),
        )

    # Quick-intake controls use the same provisional choices as the register.
    _validation(ws, "list", '"' + ",".join(STAGE_OPTIONS) + '"',
                quick_entry_cells["Deal Stage"])
    _validation(ws, "decimal", "0", quick_entry_cells["Deal Value"],
                operator="greaterThanOrEqual")
    _validation(ws, "date", "DATE(1900,1,1)", quick_entry_cells["Expected Close Date"],
                operator="between", formula2="DATE(9999,12,31)")

    # Closed outcomes and overdue expected close dates are visually distinct.
    stage_range = f"H{first}:H{last}"
    ws.conditional_formatting.add(
        stage_range,
        FormulaRule(formula=[f'H{first}="Closed Won"'], fill=solid_fill(PALETTE["success"])),
    )
    ws.conditional_formatting.add(
        stage_range,
        FormulaRule(formula=[f'H{first}="Closed Lost"'], fill=solid_fill(PALETTE["danger"])),
    )
    ws.conditional_formatting.add(
        f"L{first}:L{last}",
        FormulaRule(
            formula=[f'AND(L{first}<TODAY(),L{first}<>"",H{first}<>"Closed Won",H{first}<>"Closed Lost")'],
            fill=solid_fill(PALETTE["danger"]),
        ),
    )
    ws.conditional_formatting.add(
        f"L{first}:L{last}",
        FormulaRule(
            formula=[f'AND(L{first}<F{first},L{first}<>"",F{first}<>"")'],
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
        "IMPLEMENTATION BOUNDARY: This is the Deals layout and validation stage. "
        "Stage Probability and Weighted Forecast Value are not yet connected to Settings. "
        "Lead/Customer IDs are not yet checked against source registers; duplicate review and "
        "controlled stage transitions are not connected. Closure-time Owner/Team attribution "
        "uses the existing service prototype, but durable snapshot history and corrections must "
        "be persisted by the future central CRM service. No automatic Sales Target actuals are enabled here."
    )
    style_note(note, emphasis=True)
    note.fill = solid_fill(PALETTE["warning"])
    ws.row_dimensions[note_row].height = 48
    ws.print_area = f"A1:P{note_row}"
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
        "table_name": "tblDeals",
        "system_columns": SYSTEM_COLUMNS,
    })
    return result

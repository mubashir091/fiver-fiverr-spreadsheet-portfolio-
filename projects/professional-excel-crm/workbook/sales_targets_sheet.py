"""Build the approved 16-column Sales Targets worksheet.

This first workbook stage provides the real table layout, input validation and
editable/calculated/system-field styling. Deal-driven actuals and target status
are intentionally deferred until the Deals worksheet and closure-attribution
source are implemented; no misleading standalone formulas are inserted here.
"""
from __future__ import annotations

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font
from openpyxl.worksheet.datavalidation import DataValidation

from template.design_system import PALETTE, solid_fill, style_note
from template.workbook_templates import build_data_entry_template
from workbook.id_validation import add_duplicate_id_controls

HEADERS = (
    "Target ID", "Target Name", "Target Owner", "Target Scope", "Period Type",
    "Period Start Date", "Period End Date", "Sales Target", "Won Deals Target",
    "Actual Won Sales", "Actual Won Deals", "Sales Achievement %",
    "Remaining Sales Target", "Remaining Deals Target", "Target Status",
    "Last Updated Date",
)
INPUT_COLUMNS = (
    "Target ID", 
    "Target Name", "Target Owner", "Target Scope", "Period Type",
    "Period Start Date", "Period End Date", "Sales Target", "Won Deals Target",
)
CALCULATED_COLUMNS = (
    "Actual Won Sales", "Actual Won Deals", "Sales Achievement %",
    "Remaining Sales Target", "Remaining Deals Target", "Target Status",
)
SYSTEM_COLUMNS = ("Last Updated Date",)
REQUIRED_COLUMNS = (
    "Target Name", "Target Owner", "Target Scope", "Period Type",
    "Period Start Date", "Period End Date", "Sales Target",
)
COLUMN_WIDTHS = {
    "Target ID": 14, "Target Name": 23, "Target Owner": 21,
    "Target Scope": 15, "Period Type": 15, "Period Start Date": 17,
    "Period End Date": 17, "Sales Target": 17, "Won Deals Target": 17,
    "Actual Won Sales": 18, "Actual Won Deals": 17,
    "Sales Achievement %": 19, "Remaining Sales Target": 20,
    "Remaining Deals Target": 20, "Target Status": 17,
    "Last Updated Date": 18,
}


def _validation(ws, kind, formula1, cell_range, *, operator=None, formula2=None):
    kwargs = {"type": kind, "formula1": formula1, "allow_blank": True}
    if operator:
        kwargs["operator"] = operator
    if formula2 is not None:
        kwargs["formula2"] = formula2
    rule = DataValidation(**kwargs)
    rule.showErrorMessage = True
    rule.errorTitle = "Invalid Sales Target entry"
    rule.error = "Enter a value allowed by the Sales Targets rules."
    rule.showInputMessage = True
    rule.promptTitle = "Sales Targets"
    rule.prompt = "Use the approved period, scope, date and positive-value rules."
    ws.add_data_validation(rule)
    rule.add(cell_range)
    return rule


def build_sales_targets_sheet(workbook: Workbook, *, rows: int = 25):
    """Add the Sales Targets table to an existing workbook without overwriting."""
    if "Sales Targets" in workbook.sheetnames:
        raise ValueError("Workbook already contains a Sales Targets worksheet; refusing to overwrite it.")
    if rows < 1:
        raise ValueError("rows must be at least 1")

    ws = workbook.create_sheet("Sales Targets")
    result = build_data_entry_template(
        ws,
        "SALES TARGETS",
        "Track individual and team goals against eligible Closed Won Deal Value (bookings), not cash collected or accounting revenue.",
        HEADERS,
        rows=rows,
        input_columns=INPUT_COLUMNS,
        formula_columns=CALCULATED_COLUMNS,
        required_columns=REQUIRED_COLUMNS,
        table_name="tblSalesTargets",
        instructions=(
            "Enter target details in cream cells. Blue fields are populated by the trusted CRM report service; "
            "grey fields are system-managed. Actuals use validated Deals and the latest historical closure snapshots."
        ),
        column_widths=COLUMN_WIDTHS,
    )
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 70
    ws.sheet_properties.tabColor = PALETTE["teal"]

    first = result["first_data_row"]
    last = result["last_data_row"]
    add_duplicate_id_controls(ws, column_letter="A", first_row=first, last_row=last, header_row=result["header_row"], entity_name="Sales Target")
    for row in range(first, last + 1):
        ws.cell(row, 6).number_format = "dd-mmm-yyyy"
        ws.cell(row, 7).number_format = "dd-mmm-yyyy"
        for col in (8, 10, 13):
            ws.cell(row, col).number_format = '#,##0.00;[Red](#,##0.00);-'
        ws.cell(row, 12).number_format = "0.0%"
        ws.cell(row, 16).number_format = "dd-mmm-yyyy"

    for col in range(1, len(HEADERS) + 1):
        ws.cell(result["header_row"], col).comment = Comment(
            f"{HEADERS[col - 1]} — "
            + ("CRM-calculated; manual editing is not permitted."
               if HEADERS[col - 1] in CALCULATED_COLUMNS else
               "System-managed; do not type or change this value."
               if HEADERS[col - 1] in SYSTEM_COLUMNS else
               "User input. Follow the worksheet validation and CRM instructions."),
            "CRM",
        )

    _validation(ws, "textLength", "1", f"B{first}:C{last}",
                operator="greaterThanOrEqual")
    _validation(ws, "list", '"Individual,Team"', f"D{first}:D{last}")
    _validation(ws, "list", '"Monthly,Quarterly,Annual,Custom"', f"E{first}:E{last}")
    _validation(ws, "date", "DATE(1900,1,1)", f"F{first}:G{last}",
                operator="between", formula2="DATE(9999,12,31)")
    _validation(ws, "custom",
                f'=OR($F{first}="", $G{first}="", $F{first}<=$G{first})',
                f"F{first}:G{last}")
    _validation(ws, "decimal", "0", f"H{first}:H{last}",
                operator="greaterThan", formula2="0")
    _validation(ws, "whole", "1", f"I{first}:I{last}", operator="greaterThanOrEqual")

    # Calculated/system columns stay locked. Input columns remain editable.
    for row in range(first, last + 1):
        for col in (10, 11, 12, 13, 14, 15, 16):
            ws.cell(row, col).protection = ws.cell(row, col).protection.copy(locked=True)
        for col in range(1, 10):
            ws.cell(row, col).protection = ws.cell(row, col).protection.copy(locked=False)

    ws["D4"] = "SYSTEM-MANAGED FIELD"
    ws["D4"].fill = solid_fill(PALETTE["soft_grey"])
    ws["D4"].font = Font(name="Aptos", size=9, bold=True, color=PALETTE["ink"])

    # The worksheet is protected only to guard system/calculated fields.
    # Filtering and sorting remain allowed.
    # Default to editable; users may optionally enable sheet protection in Excel.
    ws.protection.sheet = False
    ws.protection.autoFilter = False
    ws.protection.sort = False
    ws.protection.selectUnlockedCells = True

    # Status colours are semantic and will become active when status calculations
    # are connected to the Deals/closure source in a later integration stage.
    status_range = f"O{first}:O{last}"
    ws.conditional_formatting.add(
        status_range,
        FormulaRule(formula=[f'O{first}="Achieved"'], fill=solid_fill(PALETTE["success"])),
    )
    ws.conditional_formatting.add(
        status_range,
        FormulaRule(formula=[f'O{first}="Missed"'], fill=solid_fill(PALETTE["danger"])),
    )
    ws.conditional_formatting.add(
        status_range,
        FormulaRule(formula=[f'O{first}="In Progress"'], fill=solid_fill(PALETTE["warning"])),
    )

    note_row = last + 3
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=len(HEADERS))
    note = ws.cell(note_row, 1)
    note.value = (
        "REPORT-GENERATION NOTE: Actual Won Sales, Actual Won Deals, achievement, remaining targets and "
        "status are populated when the trusted CRM report service generates this workbook from validated Deals, "
        "stable Settings identities and persisted closure-attribution snapshots. This worksheet alone is not a live database connection."
    )
    style_note(note, emphasis=True)
    note.fill = solid_fill(PALETTE["warning"])
    ws.row_dimensions[note_row].height = 34
    ws.print_area = f"A1:P{note_row}"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "1:5"

    result.update({"worksheet": ws, "first_data_row": first, "last_data_row": last,
                   "note_row": note_row})
    return result

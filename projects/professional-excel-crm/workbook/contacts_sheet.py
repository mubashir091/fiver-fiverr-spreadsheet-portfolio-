"""Build the approved Contacts worksheet presentation and validation scaffold.

The Customer ID selector, Activity name lookup, and controlled record-save
workflow are intentionally connected in separate integration steps.
"""
from __future__ import annotations

from copy import copy

from openpyxl import Workbook
from openpyxl.utils import get_column_letter

from template.design_system import PALETTE, style_note
from template.workbook_templates import build_data_entry_template
from workbook.id_validation import add_duplicate_id_controls

HEADERS = (
    "Contact ID", "Customer ID", "First Name", "Last Name",
    "Job Title", "Email", "Phone", "Website",
)
INPUT_COLUMNS = HEADERS
REQUIRED_COLUMNS = ("Customer ID",)
SYSTEM_COLUMNS = ()
COLUMN_WIDTHS = {
    "Contact ID": 13, "Customer ID": 14, "First Name": 15,
    "Last Name": 15, "Job Title": 18, "Email": 25,
    "Phone": 17, "Website": 24,
}


def build_contacts_sheet(workbook: Workbook, *, rows: int = 25) -> dict:
    """Add the approved eight-column Contacts register without overwriting."""
    if "Contacts" in workbook.sheetnames:
        raise ValueError("Workbook already contains a Contacts worksheet; refusing to overwrite it.")
    if rows < 1:
        raise ValueError("rows must be at least 1")

    ws = workbook.create_sheet("Contacts")
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 85
    ws.sheet_properties.tabColor = PALETTE["teal"]

    result = build_data_entry_template(
        ws,
        "CONTACT MANAGEMENT",
        "One person per row, linked to a Customer ID. A customer may have multiple contacts.",
        HEADERS,
        rows=rows,
        input_columns=INPUT_COLUMNS,
        required_columns=REQUIRED_COLUMNS,
        table_name="tblContacts",
        instructions=(
            "All eight fields are editable. Contact IDs must be unique among current Contacts records; "
            "duplicate IDs are flagged in red. Customer ID must refer to an existing Customers record."
        ),
        column_widths=COLUMN_WIDTHS,
        start_row=1,
    )

    first, last = result["first_data_row"], result["last_data_row"]
    add_duplicate_id_controls(
        ws, column_letter="A", first_row=first, last_row=last,
        header_row=result["header_row"], entity_name="Contact",
    )

    for row in range(first, last + 1):
        for col in range(1, len(HEADERS) + 1):
            cell = ws.cell(row, col)
            protection = copy(cell.protection)
            protection.locked = False
            cell.protection = protection
        for col in (1, 2, 7, 8):
            ws.cell(row, col).number_format = "@"
        ws.row_dimensions[row].height = 25

    ws.protection.sheet = False
    ws.protection.autoFilter = False
    ws.protection.sort = False
    ws.protection.selectUnlockedCells = True

    note_row = last + 3
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=len(HEADERS))
    note = ws.cell(note_row, 1)
    note.value = (
        "IMPLEMENTATION BOUNDARY: This stage creates the Contacts register and duplicate-ID controls. "
        "The Customer ID dropdown, automatic Contact name display in Activities, and controlled central "
        "record-save workflow will be connected and tested in separate integration steps."
    )
    style_note(note, emphasis=True)
    ws.row_dimensions[note_row].height = 42
    ws.print_area = f"A1:{get_column_letter(len(HEADERS))}{note_row}"

    result.update({
        "worksheet": ws, "first_data_row": first, "last_data_row": last,
        "note_row": note_row, "table_name": "tblContacts",
        "system_columns": SYSTEM_COLUMNS,
    })
    return result

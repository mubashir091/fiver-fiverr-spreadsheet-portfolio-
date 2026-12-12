import pandas as pd

from openpyxl.styles import (
    Font,
    PatternFill,
    Alignment,
    Border,
    Side
)

from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

from design_system import (
    PALETTE, add_table as add_design_table, apply_workbook_theme, setup_sheet,
    style_header, style_title,
)


# ==========================================
# PROFESSIONAL EXCEL FORMATTING
# ==========================================

HEADER_COLOR = PALETTE["blue"]
WHITE = PALETTE["white"]
LIGHT_BLUE = PALETTE["pale_blue"]
DARK_TEXT = PALETTE["ink"]


def format_worksheet(ws):

    # Shared portfolio styling for data-table sheets.
    for cell in ws[1]:
        style_header(cell)

    ws.row_dimensions[1].height = 28

    # Column widths
    for column_cells in ws.columns:

        max_length = max(
            len(str(cell.value or ""))
            for cell in column_cells
        )

        column_letter = get_column_letter(
            column_cells[0].column
        )

        ws.column_dimensions[column_letter].width = min(
            max_length + 4,
            40
        )

    # Shared worksheet defaults preserve the selected freeze-pane position.
    setup_sheet(ws, freeze="A2", zoom=90, tab_color=PALETTE["blue"])

    # Filter
    if ws.max_row > 1:
        ws.auto_filter.ref = ws.dimensions

    # General cell alignment
    for row in ws.iter_rows(min_row=2):

        for cell in row:
            cell.alignment = Alignment(vertical="center")

    # Validation messages must remain fully readable in Excel and print/PDF.
    if ws.title == "Validation Report":
        widths = {"A": 12, "B": 22, "C": 32, "D": 16, "E": 18, "F": 58}
        for column, width in widths.items():
            ws.column_dimensions[column].width = width
        for row in range(2, ws.max_row + 1):
            message = str(ws.cell(row, 6).value or "")
            ws.cell(row, 6).alignment = Alignment(vertical="center", wrap_text=True)
            ws.row_dimensions[row].height = max(24, 15 * ((len(message) + 57) // 58))


def add_excel_table(ws, table_name):

    if ws.max_row < 2 or ws.max_column < 1:
        return

    return add_design_table(ws, table_name, ws.dimensions)


def write_dataframe(writer, dataframe, sheet_name, table_name):

    dataframe = pd.DataFrame(dataframe).copy()

    dataframe.to_excel(
        writer,
        index=False,
        sheet_name=sheet_name
    )

    ws = writer.sheets[sheet_name]

    format_worksheet(ws)

    add_excel_table(ws, table_name)

    # Format dates consistently
    for column in ws.columns:

        header = str(column[0].value).strip().lower()

        if header == "date":

            for cell in column[1:]:
                cell.number_format = "dd-mmm-yyyy"

    return ws


# ==========================================
# SUMMARY WORKSHEET
# ==========================================

def create_summary_sheet(writer, summary):

    ws = writer.book.create_sheet("Summary")

    ws.append([
        "CUSTOMER DATABASE CLEANING REPORT"
    ])

    ws.merge_cells("A1:B1")

    title = ws["A1"]

    style_title(title, font_size=15, alignment="center")

    ws.row_dimensions[1].height = 35

    ws.append(["Metric", "Result"])

    for cell in ws[2]:
        style_header(cell)

    for label, value in summary.items():

        ws.append([
            label,
            value
        ])

    # Highlight metric rows
    for row in range(3, ws.max_row + 1):

        ws.cell(row, 1).font = Font(
            name="Aptos",
            bold=True,
            color=DARK_TEXT
        )

        ws.cell(row, 2).font = Font(
            name="Aptos",
            color=DARK_TEXT
        )

        ws.cell(row, 2).alignment = Alignment(
            horizontal="center"
        )

        if row % 2 == 0:

            for cell in ws[row]:

                cell.fill = PatternFill(
                    start_color=LIGHT_BLUE,
                    end_color=LIGHT_BLUE,
                    fill_type="solid"
                )

    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 22

    setup_sheet(ws, freeze="A3", zoom=90, tab_color=PALETTE["teal"])


# ==========================================
# MAIN WORKBOOK GENERATOR
# ==========================================

def create_excel_file(
    data,
    output_path,
    raw_data=None,
    validation_report=None,
    summary=None
):

    cleaned_data = pd.DataFrame(data)

    raw_data = (
        pd.DataFrame(raw_data)
        if raw_data is not None
        else cleaned_data.copy()
    )

    validation_report = (
        pd.DataFrame(validation_report)
        if validation_report is not None
        else pd.DataFrame(
            columns=[
                "Row Number",
                "Customer Name",
                "Email",
                "City",
                "Issues"
            ]
        )
    )

    summary = summary or {}

    with pd.ExcelWriter(
        output_path,
        engine="openpyxl"
    ) as writer:

        # 1. Original records
        write_dataframe(
            writer,
            raw_data,
            "Raw Data",
            "RawCustomerData"
        )

        # 2. Cleaned records
        write_dataframe(
            writer,
            cleaned_data,
            "Cleaned Data",
            "CleanedCustomerData"
        )

        # 3. Validation results
        write_dataframe(
            writer,
            validation_report,
            "Validation Report",
            "ValidationResults"
        )

        # 4. Summary
        create_summary_sheet(
            writer,
            summary
        )

        # Apply shared workbook defaults after project-specific formatting.
        # Existing freeze panes, values, formulas and validation remain intact.
        apply_workbook_theme(
            writer.book,
            data_sheets=("Raw Data", "Cleaned Data", "Validation Report"),
            report_sheets=("Summary",),
            print_settings={
                "Raw Data": {"orientation": "landscape", "repeat_rows": "1:1"},
                "Cleaned Data": {"orientation": "landscape", "repeat_rows": "1:1"},
                "Validation Report": {
                    "orientation": "landscape",
                    "repeat_rows": "1:1",
                },
                "Summary": {
                    "orientation": "portrait",
                    "fit_to_width": 1,
                    "fit_to_height": 1,
                },
            },
        )

        # Set active sheet
        writer.book.active = 3

    return output_path
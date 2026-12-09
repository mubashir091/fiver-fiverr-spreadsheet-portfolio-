"""Reusable visual design components for portfolio Excel workbooks.

The toolkit standardizes visual hierarchy and usability while leaving each
project's formulas, data model, charts, validations and workflow untouched.
"""

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.table import Table, TableStyleInfo


PALETTE = {
    "navy": "17365D",
    "blue": "4472C4",
    "teal": "0F766E",
    "ink": "263445",
    "muted": "64748B",
    "white": "FFFFFF",
    "canvas": "F4F7FB",
    "pale_blue": "EAF2F8",
    "pale_teal": "E6F4F1",
    "border": "D7E0EA",
    "success": "DCFCE7",
    "warning": "FEF3C7",
    "danger": "FEE2E2",
}

FONT_NAME = "Aptos"
DISPLAY_FONT = "Aptos Display"
TABLE_STYLE = "TableStyleMedium2"


def solid_fill(color):
    return PatternFill(fill_type="solid", fgColor=color)


def style_title(cell, font_size=20, alignment="left"):
    """Apply the standard dark title treatment to an existing title cell."""
    cell.font = Font(name=DISPLAY_FONT, size=font_size, bold=True,
                     color=PALETTE["white"])
    cell.fill = solid_fill(PALETTE["navy"])
    cell.alignment = Alignment(horizontal=alignment, vertical="center",
                                wrap_text=True)


def style_subtitle(cell):
    cell.font = Font(name=FONT_NAME, size=10, italic=True,
                     color=PALETTE["muted"])
    cell.alignment = Alignment(vertical="center", wrap_text=True)


def style_header(cell, color=None):
    """Style one table/header cell; does not change its value."""
    color = color or PALETTE["blue"]
    cell.font = Font(name=FONT_NAME, size=10, bold=True,
                     color=PALETTE["white"])
    cell.fill = solid_fill(color)
    cell.alignment = Alignment(horizontal="center", vertical="center",
                                wrap_text=True)
    cell.border = Border(bottom=Side(style="thin", color=PALETTE["border"]))


def style_section(cell, color=None):
    cell.font = Font(name=FONT_NAME, size=10, bold=True,
                     color=PALETTE["white"])
    cell.fill = solid_fill(color or PALETTE["teal"])
    cell.alignment = Alignment(vertical="center", wrap_text=True)


def title_block(ws, title, subtitle, end_column, title_row=1,
                subtitle_row=2, alignment="left"):
    """Create a consistent merged title/subtitle block."""
    if end_column < 1:
        raise ValueError("end_column must be at least 1")

    title_range = (f"A{title_row}:{_column_letter(end_column)}{title_row}")
    subtitle_range = (
        f"A{subtitle_row}:{_column_letter(end_column)}{subtitle_row}"
    )
    if title_range not in {str(r) for r in ws.merged_cells.ranges}:
        ws.merge_cells(title_range)
    if subtitle_range not in {str(r) for r in ws.merged_cells.ranges}:
        ws.merge_cells(subtitle_range)

    title_cell = ws.cell(title_row, 1, title)
    subtitle_cell = ws.cell(subtitle_row, 1, subtitle)
    style_title(title_cell, alignment=alignment)
    style_subtitle(subtitle_cell)
    ws.row_dimensions[title_row].height = 38
    ws.row_dimensions[subtitle_row].height = 24
    return title_cell, subtitle_cell


def section_heading(ws, row, start_col, end_col, label, color=None):
    """Write and style a section label across a row."""
    if start_col < 1 or end_col < start_col:
        raise ValueError("Invalid section column range")
    if end_col > start_col:
        ws.merge_cells(start_row=row, start_column=start_col,
                       end_row=row, end_column=end_col)
    cell = ws.cell(row, start_col, label)
    style_section(cell, color=color)
    ws.row_dimensions[row].height = max(ws.row_dimensions[row].height or 0, 23)
    return cell


def style_table_header(ws, row, start_col, end_col, color=None):
    for col in range(start_col, end_col + 1):
        style_header(ws.cell(row, col), color=color)
    ws.row_dimensions[row].height = max(ws.row_dimensions[row].height or 0, 28)


def add_table(ws, table_name, reference=None, style_name=TABLE_STYLE):
    """Add a styled Excel table, or update the style of an existing one."""
    if reference is None:
        if ws.max_row < 2 or ws.max_column < 1:
            return None
        reference = f"A1:{_column_letter(ws.max_column)}{ws.max_row}"

    for existing in ws.tables.values():
        if existing.displayName == table_name:
            existing.ref = reference
            existing.tableStyleInfo = TableStyleInfo(
                name=style_name, showFirstColumn=False,
                showLastColumn=False, showRowStripes=True,
                showColumnStripes=False)
            return existing

    table = Table(displayName=table_name, ref=reference)
    table.tableStyleInfo = TableStyleInfo(
        name=style_name, showFirstColumn=False,
        showLastColumn=False, showRowStripes=True,
        showColumnStripes=False)
    ws.add_table(table)
    return table


def kpi_card(ws, label_range, value_range, label, formula,
             accent=None, number_format="0"):
    """Create a two-row KPI card using merged label and value ranges."""
    ws.merge_cells(label_range)
    ws.merge_cells(value_range)
    label_cell = ws[label_range.split(":")[0]]
    value_cell = ws[value_range.split(":")[0]]

    accent = accent or PALETTE["teal"]
    label_cell.value = str(label).upper()
    label_cell.fill = solid_fill(accent)
    label_cell.font = Font(name=FONT_NAME, size=9, bold=True,
                           color=PALETTE["white"])
    label_cell.alignment = Alignment(horizontal="center", vertical="center",
                                      wrap_text=True)
    value_cell.value = formula
    value_cell.fill = solid_fill(PALETTE["pale_blue"])
    value_cell.font = Font(name=DISPLAY_FONT, size=17, bold=True,
                           color=PALETTE["navy"])
    value_cell.alignment = Alignment(horizontal="center", vertical="center")
    value_cell.number_format = number_format
    ws.row_dimensions[label_cell.row].height = 23
    ws.row_dimensions[value_cell.row].height = 34
    return label_cell, value_cell


def setup_sheet(ws, freeze="A2", zoom=90, tab_color=None):
    """Apply safe worksheet defaults without touching cell content."""
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = zoom
    if freeze:
        ws.freeze_panes = freeze
    if tab_color:
        ws.sheet_properties.tabColor = tab_color


def apply_workbook_theme(wb, dashboard_sheets=(), data_sheets=(),
                         report_sheets=(), guide_sheets=()):
    """Apply safe global presentation defaults to an existing workbook.

    This function deliberately does not alter cell values, formulas, chart
    definitions, data validations, conditional formatting or table ranges.
    """
    groups = (
        (dashboard_sheets, PALETTE["teal"]),
        (data_sheets, PALETTE["blue"]),
        (report_sheets, PALETTE["navy"]),
        (guide_sheets, PALETTE["muted"]),
    )
    for ws in wb.worksheets:
        setup_sheet(ws, freeze=None, zoom=90)
        for names, color in groups:
            if ws.title in names:
                ws.sheet_properties.tabColor = color
                break
        for table in ws.tables.values():
            table.tableStyleInfo = TableStyleInfo(
                name=TABLE_STYLE, showFirstColumn=False,
                showLastColumn=False, showRowStripes=True,
                showColumnStripes=False)
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.page_margins.left = 0.25
        ws.page_margins.right = 0.25
        ws.page_margins.top = 0.5
        ws.page_margins.bottom = 0.5
    return wb


def _column_letter(number):
    from openpyxl.utils import get_column_letter
    return get_column_letter(number)

"""Reusable, Excel-first visual design system for portfolio workbooks.

Presentation helpers only: they do not create business logic, formulas,
validation rules, source data, or project-specific calculations.
"""
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter

PALETTE = {
    "navy": "17365D", "blue": "4472C4", "teal": "0F766E",
    "ink": "263445", "muted": "64748B", "white": "FFFFFF",
    "canvas": "F4F7FB", "pale_blue": "EAF2F8", "pale_teal": "E6F4F1",
    "border": "D7E0EA", "success": "DCFCE7", "warning": "FEF3C7",
    "danger": "FEE2E2", "input": "FFF8E7", "formula": "EEF2FF",
    "soft_grey": "F1F5F9",
}
FONT_NAME = "Aptos"
DISPLAY_FONT = "Aptos Display"
TABLE_STYLE = "TableStyleMedium2"
CHART_SERIES = ("17365D", "4472C4", "0F766E", "D97706", "7C3AED", "64748B")


def solid_fill(color):
    return PatternFill(fill_type="solid", fgColor=color)


def _merge_once(ws, cell_range):
    if cell_range not in {str(r) for r in ws.merged_cells.ranges}:
        ws.merge_cells(cell_range)


def style_title(cell, font_size=20, alignment="left"):
    cell.font = Font(name=DISPLAY_FONT, size=font_size, bold=True, color=PALETTE["white"])
    cell.fill = solid_fill(PALETTE["navy"])
    cell.alignment = Alignment(horizontal=alignment, vertical="center", wrap_text=True)


def style_subtitle(cell):
    cell.font = Font(name=FONT_NAME, size=10, italic=True, color=PALETTE["muted"])
    cell.alignment = Alignment(vertical="center", wrap_text=True)


def style_header(cell, color=None):
    cell.font = Font(name=FONT_NAME, size=10, bold=True, color=PALETTE["white"])
    cell.fill = solid_fill(color or PALETTE["blue"])
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = Border(bottom=Side(style="thin", color=PALETTE["border"]))


def style_section(cell, color=None):
    cell.font = Font(name=FONT_NAME, size=10, bold=True, color=PALETTE["white"])
    cell.fill = solid_fill(color or PALETTE["teal"])
    cell.alignment = Alignment(vertical="center", wrap_text=True)


def style_input_cell(cell):
    """Visually identify a user-editable input; does not unlock/protect it."""
    cell.fill = solid_fill(PALETTE["input"])
    cell.font = Font(name=FONT_NAME, size=10, color=PALETTE["ink"])
    cell.border = Border(bottom=Side(style="hair", color=PALETTE["border"]))
    cell.alignment = Alignment(vertical="center", wrap_text=True)


def style_formula_cell(cell):
    """Visually identify a calculated cell; does not add or change formulas."""
    cell.fill = solid_fill(PALETTE["formula"])
    cell.font = Font(name=FONT_NAME, size=10, color=PALETTE["navy"])
    cell.alignment = Alignment(vertical="center", wrap_text=True)


def style_note(cell, emphasis=False):
    cell.font = Font(name=FONT_NAME, size=9, italic=not emphasis,
                     bold=emphasis, color=PALETTE["muted"])
    cell.alignment = Alignment(vertical="top", wrap_text=True)


def style_status(cell, status):
    """Apply semantic status colour for success, warning, danger, or neutral."""
    key = str(status).strip().lower()
    color = {
        "success": PALETTE["success"], "complete": PALETTE["success"],
        "warning": PALETTE["warning"], "pending": PALETTE["warning"],
        "danger": PALETTE["danger"], "overdue": PALETTE["danger"],
        "neutral": PALETTE["soft_grey"],
    }.get(key, PALETTE["soft_grey"])
    cell.fill = solid_fill(color)
    cell.font = Font(name=FONT_NAME, size=10, color=PALETTE["ink"])
    cell.alignment = Alignment(vertical="center", wrap_text=True)


def title_block(ws, title, subtitle, end_column, title_row=1,
                subtitle_row=2, alignment="left"):
    if end_column < 1:
        raise ValueError("end_column must be at least 1")
    end = get_column_letter(end_column)
    title_range = f"A{title_row}:{end}{title_row}"
    subtitle_range = f"A{subtitle_row}:{end}{subtitle_row}"
    _merge_once(ws, title_range)
    _merge_once(ws, subtitle_range)
    title_cell = ws.cell(title_row, 1, title)
    subtitle_cell = ws.cell(subtitle_row, 1, subtitle)
    style_title(title_cell, alignment=alignment)
    style_subtitle(subtitle_cell)
    ws.row_dimensions[title_row].height = 38
    ws.row_dimensions[subtitle_row].height = 24
    return title_cell, subtitle_cell


def section_heading(ws, row, start_col, end_col, label, color=None):
    if start_col < 1 or end_col < start_col:
        raise ValueError("Invalid section column range")
    if end_col > start_col:
        _merge_once(ws, f"{get_column_letter(start_col)}{row}:{get_column_letter(end_col)}{row}")
    cell = ws.cell(row, start_col, label)
    style_section(cell, color)
    ws.row_dimensions[row].height = max(ws.row_dimensions[row].height or 0, 23)
    return cell


def style_table_header(ws, row, start_col, end_col, color=None):
    if start_col < 1 or end_col < start_col:
        raise ValueError("Invalid table header column range")
    for col in range(start_col, end_col + 1):
        style_header(ws.cell(row, col), color)
    ws.row_dimensions[row].height = max(ws.row_dimensions[row].height or 0, 28)


def add_table(ws, table_name, reference=None, style_name=TABLE_STYLE):
    """Add or restyle an Excel table. Caller owns header uniqueness and range."""
    if reference is None:
        if ws.max_row < 2 or ws.max_column < 1:
            return None
        reference = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    for existing in ws.tables.values():
        if existing.displayName == table_name:
            existing.ref = reference
            existing.tableStyleInfo = TableStyleInfo(
                name=style_name, showFirstColumn=False, showLastColumn=False,
                showRowStripes=True, showColumnStripes=False)
            return existing
    table = Table(displayName=table_name, ref=reference)
    table.tableStyleInfo = TableStyleInfo(
        name=style_name, showFirstColumn=False, showLastColumn=False,
        showRowStripes=True, showColumnStripes=False)
    ws.add_table(table)
    return table


def kpi_card(ws, label_range, value_range, label, formula,
             accent=None, number_format="0"):
    _merge_once(ws, label_range)
    _merge_once(ws, value_range)
    label_cell = ws[label_range.split(":")[0]]
    value_cell = ws[value_range.split(":")[0]]
    accent = accent or PALETTE["teal"]
    label_cell.value = str(label).upper()
    label_cell.fill = solid_fill(accent)
    label_cell.font = Font(name=FONT_NAME, size=9, bold=True, color=PALETTE["white"])
    label_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    value_cell.value = formula
    value_cell.fill = solid_fill(PALETTE["pale_blue"])
    value_cell.font = Font(name=DISPLAY_FONT, size=17, bold=True, color=PALETTE["navy"])
    value_cell.alignment = Alignment(horizontal="center", vertical="center")
    value_cell.number_format = number_format
    ws.row_dimensions[label_cell.row].height = 23
    ws.row_dimensions[value_cell.row].height = 34
    return label_cell, value_cell


def dashboard_header(ws, title, subtitle, end_column):
    return title_block(ws, title, subtitle, end_column)


def data_entry_header(ws, title, subtitle, end_column):
    return title_block(ws, title, subtitle, end_column)


def report_header(ws, title, subtitle, end_column):
    return title_block(ws, title, subtitle, end_column)


def form_header(ws, title, subtitle, end_column):
    return title_block(ws, title, subtitle, end_column)


def setup_sheet(ws, freeze="A2", zoom=90, tab_color=None):
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = zoom
    if freeze:
        ws.freeze_panes = freeze
    if tab_color:
        ws.sheet_properties.tabColor = tab_color


def apply_workbook_theme(wb, dashboard_sheets=(), data_sheets=(),
                         report_sheets=(), guide_sheets=()):
    """Apply safe global defaults; preserve values, formulas and workbook logic."""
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
                name=TABLE_STYLE, showFirstColumn=False, showLastColumn=False,
                showRowStripes=True, showColumnStripes=False)
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.page_margins.left = 0.25
        ws.page_margins.right = 0.25
        ws.page_margins.top = 0.5
        ws.page_margins.bottom = 0.5
    return wb

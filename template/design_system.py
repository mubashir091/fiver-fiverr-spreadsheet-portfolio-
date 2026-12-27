"""Reusable, Excel-first visual design system for portfolio workbooks.

Presentation helpers only: they do not create business logic, formulas,
validation rules, source data, or project-specific calculations.
"""
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
from openpyxl.drawing.text import CharacterProperties, Font as DrawingFont
from openpyxl.drawing.line import LineProperties
from openpyxl.chart.shapes import GraphicalProperties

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
        "completed": PALETTE["success"], "approved": PALETTE["success"],
        "warning": PALETTE["warning"], "pending": PALETTE["warning"],
        "in progress": PALETTE["warning"], "danger": PALETTE["danger"],
        "overdue": PALETTE["danger"], "failed": PALETTE["danger"],
        "rejected": PALETTE["danger"], "error": PALETTE["danger"],
        "neutral": PALETTE["soft_grey"], "not started": PALETTE["soft_grey"],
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


def dashboard_layout(ws, title, subtitle, end_column, kpi_labels,
                     first_kpi_col=1, kpi_row=4, chart_section="PERFORMANCE"):
    """Create a reusable title/KPI/chart-section scaffold and return its ranges."""
    if not kpi_labels:
        raise ValueError("At least one KPI label is required")
    if end_column < 1 or first_kpi_col < 1:
        raise ValueError("end_column and first_kpi_col must be at least 1")
    last_kpi_col = first_kpi_col + (len(kpi_labels) - 1) * 3 + 1
    if last_kpi_col > end_column:
        raise ValueError("Not enough columns for KPI cards with spacer columns")
    title_block(ws, title, subtitle, end_column)
    cards = []
    for index, label in enumerate(kpi_labels):
        start = first_kpi_col + index * 3
        end = start + 1
        label_range = f"{get_column_letter(start)}{kpi_row}:{get_column_letter(end)}{kpi_row}"
        value_range = f"{get_column_letter(start)}{kpi_row + 1}:{get_column_letter(end)}{kpi_row + 2}"
        kpi_card(ws, label_range, value_range, label, None)
        cards.append({"label_range": label_range, "value_range": value_range})
    section_row = kpi_row + 4
    section_heading(ws, section_row, 1, end_column, chart_section)
    return {"kpis": cards, "chart_section_row": section_row,
            "chart_start_row": section_row + 1}


def data_entry_layout(ws, title, subtitle, headers, end_column=None,
                      header_row=5, instructions=None):
    """Create a reusable data-entry title, instruction and table-header scaffold."""
    if not headers:
        raise ValueError("At least one column header is required")
    if header_row < 4:
        raise ValueError("header_row must leave room for the title and subtitle")
    end_column = end_column or len(headers)
    if len(headers) > end_column:
        raise ValueError("end_column cannot be smaller than the header count")
    title_block(ws, title, subtitle, end_column)
    if instructions:
        _merge_once(ws, f"A3:{get_column_letter(end_column)}3")
        ws.cell(3, 1, instructions)
        style_note(ws.cell(3, 1))
    for col, label in enumerate(headers, 1):
        ws.cell(header_row, col, label)
        style_header(ws.cell(header_row, col))
    ws.row_dimensions[header_row].height = 28
    return {"header_row": header_row, "first_data_row": header_row + 1,
            "last_column": len(headers)}


def report_layout(ws, title, subtitle, end_column, sections):
    """Create a report title, executive-summary area and named section bands."""
    if not sections:
        raise ValueError("At least one report section is required")
    title_block(ws, title, subtitle, end_column)
    section_heading(ws, 4, 1, end_column, "EXECUTIVE SUMMARY")
    _merge_once(ws, f"A5:{get_column_letter(end_column)}6")
    style_note(ws.cell(5, 1))
    section_rows = {}
    row = 8
    for name in sections:
        section_heading(ws, row, 1, end_column, name)
        section_rows[name] = row
        row += 4
    return {"summary_range": f"A5:{get_column_letter(end_column)}6",
            "sections": section_rows}


def form_layout(ws, title, subtitle, fields, end_column=6, input_start_col=2):
    """Create a guided form with labelled, visually distinct input areas."""
    if not fields:
        raise ValueError("At least one form field is required")
    if end_column < 2:
        raise ValueError("end_column must leave room for a label and input")
    if input_start_col < 2 or input_start_col > end_column:
        raise ValueError("input_start_col must be between column 2 and end_column")
    title_block(ws, title, subtitle, end_column)
    section_heading(ws, 4, 1, end_column, "FORM DETAILS")
    field_rows = {}
    for row, field in enumerate(fields, 5):
        label = str(field).strip()
        if not label:
            raise ValueError("Form field labels cannot be blank")
        label_cell = ws.cell(row, 1, label)
        label_cell.font = Font(name=FONT_NAME, size=10, bold=True,
                               color=PALETTE["ink"])
        if input_start_col < end_column:
            _merge_once(ws, f"{get_column_letter(input_start_col)}{row}:"
                            f"{get_column_letter(end_column)}{row}")
        input_cell = ws.cell(row, input_start_col)
        style_input_cell(input_cell)
        field_rows[label] = row
    return {"field_rows": field_rows, "first_field_row": 5,
            "last_field_row": 4 + len(fields)}



def style_chart(chart, title=None, series_colors=None, width=18, height=9,
                legend_position="b"):
    """Apply consistent portfolio chart colours, title, sizing, and legend placement."""
    colors = tuple(series_colors or CHART_SERIES)
    if not colors:
        raise ValueError("At least one chart series colour is required")
    if width <= 0 or height <= 0:
        raise ValueError("Chart width and height must be positive")

    chart.style = 10
    if title is not None:
        chart.title = title
        try:
            title_paragraph = chart.title.tx.rich.p[0]
            title_paragraph.defRPr = CharacterProperties(
                sz=1400, b=True, solidFill=PALETTE["navy"],
                latin=DrawingFont(typeface=DISPLAY_FONT),
            )
        except (AttributeError, IndexError, TypeError):
            pass
    chart.width = width
    chart.height = height
    if chart.legend is not None:
        chart.legend.position = legend_position

    for index, series in enumerate(chart.series):
        color = colors[index % len(colors)]
        properties = getattr(series, "graphicalProperties", None)
        if properties is not None:
            properties.solidFill = color
            if properties.line is None:
                properties.line = LineProperties(solidFill=color)
            else:
                properties.line.solidFill = color
        marker = getattr(series, "marker", None)
        if marker is not None:
            marker.symbol = "circle"
            marker.size = 6
            marker_properties = getattr(marker, "graphicalProperties", None)
            if marker_properties is None:
                marker.graphicalProperties = GraphicalProperties(
                    solidFill=color, ln=LineProperties(solidFill=color)
                )
            else:
                marker_properties.solidFill = color
                if marker_properties.line is None:
                    marker_properties.line = LineProperties(solidFill=color)
                else:
                    marker_properties.line.solidFill = color
    return chart


def configure_print_layout(ws, orientation="portrait", repeat_rows=None,
                           print_area=None, fit_to_width=1, fit_to_height=0,
                           paper_size="A4"):
    """Set a predictable print layout for one worksheet without changing its data."""
    orientation = str(orientation).strip().lower()
    if orientation not in {"portrait", "landscape"}:
        raise ValueError("orientation must be 'portrait' or 'landscape'")
    if fit_to_width < 1 or fit_to_height < 0:
        raise ValueError("fit_to_width must be positive and fit_to_height non-negative")
    ws.page_setup.orientation = orientation
    ws.page_setup.paperSize = (
        ws.PAPERSIZE_A4 if str(paper_size).upper() == "A4" else paper_size
    )
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = fit_to_width
    ws.page_setup.fitToHeight = fit_to_height
    ws.print_area = print_area or ws.dimensions
    if repeat_rows:
        ws.print_title_rows = repeat_rows
    return ws


def setup_sheet(ws, freeze="A2", zoom=90, tab_color=None):
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = zoom
    if freeze:
        ws.freeze_panes = freeze
    if tab_color:
        ws.sheet_properties.tabColor = tab_color


def apply_workbook_theme(wb, dashboard_sheets=(), data_sheets=(),
                         report_sheets=(), guide_sheets=(), print_settings=None):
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
        # Keep chart styling consistent across every workbook using this system.
        for chart in getattr(ws, "_charts", []):
            style_chart(
                chart,
                width=getattr(chart, "width", 18) or 18,
                height=getattr(chart, "height", 9) or 9,
                legend_position=getattr(getattr(chart, "legend", None), "position", "b") or "b",
            )
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.page_margins.left = 0.25
        ws.page_margins.right = 0.25
        ws.page_margins.top = 0.5
        ws.page_margins.bottom = 0.5
        settings = (print_settings or {}).get(ws.title)
        if settings:
            configure_print_layout(ws, **settings)
    return wb


def dashboard_filter_band(ws, filters, start_row=4, start_col=1, end_col=None):
    """Create a labelled filter band with real Excel dropdown controls.

    Each filter is a mapping entry of label -> sequence of allowed display
    values. The first option is selected by default. Dropdown selection alone
    does not filter source data; project formulas or pivot connections must
    explicitly consume the returned value cells.
    """
    if not filters:
        raise ValueError("At least one dashboard filter is required")
    if start_row < 3 or start_col < 1:
        raise ValueError("Invalid dashboard filter-band position")
    labels = list(filters.items())
    required_end = start_col + len(labels) * 3 - 2
    end_col = end_col or required_end
    if required_end > end_col:
        raise ValueError("Not enough columns for the requested dashboard filters")

    section_heading(ws, start_row, start_col, end_col, "FILTERS")
    results = {}
    for index, (label, raw_options) in enumerate(labels):
        options = [str(item).strip() for item in raw_options]
        if not label or not options or any(not item for item in options):
            raise ValueError("Filter labels and options must be non-empty")
        if len(set(options)) != len(options):
            raise ValueError(f"Filter options must be unique: {label}")
        if "All" not in options:
            options.insert(0, "All")
        formula = '"' + ",".join(options) + '"'
        if len(formula) > 255:
            raise ValueError(f"Inline dropdown options exceed Excel's 255-character limit: {label}")

        col = start_col + index * 3
        label_ref = f"{get_column_letter(col)}{start_row + 1}:{get_column_letter(col + 1)}{start_row + 1}"
        value_ref = f"{get_column_letter(col)}{start_row + 2}:{get_column_letter(col + 1)}{start_row + 2}"
        _merge_once(ws, label_ref)
        _merge_once(ws, value_ref)
        label_cell = ws.cell(start_row + 1, col, str(label).strip())
        style_note(label_cell, emphasis=True)
        value_cell = ws.cell(start_row + 2, col, "All")
        style_input_cell(value_cell)
        value_cell.protection = value_cell.protection.copy(locked=False)
        validation = DataValidation(type="list", formula1=formula, allow_blank=False)
        validation.errorTitle = "Invalid filter"
        validation.error = "Choose one of the available filter options."
        validation.showErrorMessage = True
        validation.promptTitle = "Dashboard filter"
        validation.prompt = "Choose a value to update connected dashboard calculations."
        validation.showInputMessage = True
        ws.add_data_validation(validation)
        validation.add(value_ref.split(":")[0])
        results[str(label)] = {
            "label_range": label_ref,
            "value_range": value_ref,
            "cell": value_ref.split(":")[0],
            "options": tuple(options),
        }
    return {"section_row": start_row, "filters": results}


def dashboard_chart_panel(ws, title, start_row, start_col, end_row, end_col,
                          note=None):
    """Prepare a consistent dashboard chart panel and return its chart anchor.

    The caller inserts and styles a real Excel chart at the returned anchor.
    This helper deliberately does not invent chart data or calculations.
    """
    if start_row < 1 or start_col < 1 or end_row <= start_row + 1 or end_col < start_col:
        raise ValueError("Chart panel must leave at least one row below its heading")
    heading_ref = (f"{get_column_letter(start_col)}{start_row}:"
                   f"{get_column_letter(end_col)}{start_row}")
    _merge_once(ws, heading_ref)
    heading = ws.cell(start_row, start_col, str(title).strip())
    if not str(title).strip():
        raise ValueError("Chart panel title cannot be blank")
    style_section(heading, color=PALETTE["navy"])
    ws.row_dimensions[start_row].height = 23
    body_start = start_row + 1
    if note:
        note_ref = (f"{get_column_letter(start_col)}{body_start}:"
                    f"{get_column_letter(end_col)}{body_start}")
        _merge_once(ws, note_ref)
        note_cell = ws.cell(body_start, start_col, str(note))
        style_note(note_cell)
        body_start += 1
    for row in range(body_start, end_row + 1):
        for col in range(start_col, end_col + 1):
            cell = ws.cell(row, col)
            cell.fill = solid_fill(PALETTE["canvas"])
            # Keep the panel quiet: draw only its outer edge, not a dense
            # worksheet-like grid behind the chart object.
            cell.border = Border(
                left=Side(style="thin", color=PALETTE["border"]) if col == start_col else Side(),
                right=Side(style="thin", color=PALETTE["border"]) if col == end_col else Side(),
                top=Side(style="thin", color=PALETTE["border"]) if row == body_start else Side(),
                bottom=Side(style="thin", color=PALETTE["border"]) if row == end_row else Side(),
            )
    return {
        "title_range": heading_ref,
        "chart_anchor": f"{get_column_letter(start_col)}{body_start}",
        "bounds": (start_row, start_col, end_row, end_col),
    }


def dashboard_insight_panel(ws, title, start_row, start_col, end_col, items):
    """Create a concise insight/action area below charts or KPI summaries."""
    if not items:
        raise ValueError("At least one insight or action item is required")
    if start_row < 1 or start_col < 1 or end_col < start_col:
        raise ValueError("Invalid dashboard insight-panel position")
    section_heading(ws, start_row, start_col, end_col, title, color=PALETTE["teal"])
    rows = {}
    row = start_row + 1
    for label, description in items:
        if not str(label).strip() or not str(description).strip():
            raise ValueError("Insight labels and descriptions must be non-empty")
        label_ref = (f"{get_column_letter(start_col)}{row}:"
                     f"{get_column_letter(min(start_col + 1, end_col))}{row}")
        value_start = min(start_col + 2, end_col)
        value_ref = (f"{get_column_letter(value_start)}{row}:"
                     f"{get_column_letter(end_col)}{row}")
        _merge_once(ws, label_ref)
        if value_start < end_col:
            _merge_once(ws, value_ref)
        label_cell = ws.cell(row, start_col, str(label).strip())
        label_cell.font = Font(name=FONT_NAME, size=10, bold=True, color=PALETTE["ink"])
        value_cell = ws.cell(row, value_start, str(description).strip())
        style_note(value_cell)
        rows[str(label)] = row
        ws.row_dimensions[row].height = 30
        row += 1
    return {"section_row": start_row, "items": rows, "last_row": row - 1}

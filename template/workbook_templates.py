"""Reusable, structured workbook templates built on the shared design system.

These helpers add useful worksheet structure while leaving business formulas,
source records, and project-specific validation rules under caller control.
"""
import re

from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

from .design_system import (
    PALETTE,
    add_table,
    configure_print_layout,
    dashboard_layout,
    kpi_card,
    section_heading,
    setup_sheet,
    solid_fill,
    style_formula_cell,
    style_header,
    style_input_cell,
    style_note,
    title_block,
)


def _headers_index(headers):
    cleaned = [str(value).strip() for value in headers]
    if not cleaned or any(not value for value in cleaned):
        raise ValueError("Headers must be non-empty")
    folded = [value.casefold() for value in cleaned]
    if len(folded) != len(set(folded)):
        raise ValueError("Headers must be unique, ignoring case")
    return cleaned, set(cleaned)


def _validate_columns(headers, *groups):
    for group in groups:
        unknown = set(group or ()) - set(headers)
        if unknown:
            raise ValueError(f"Unknown column names: {', '.join(sorted(unknown))}")


def build_data_entry_template(
    ws,
    title,
    subtitle,
    headers,
    *,
    rows=25,
    input_columns=None,
    formula_columns=(),
    required_columns=(),
    table_name=None,
    instructions="Enter records in the highlighted cells. Calculated columns are shaded blue.",
    column_widths=None,
    start_row=1,
):
    """Build a formatted, filterable record-entry table with a clear cell legend.

    No formulas, IDs, protection rules, or business validations are invented.
    The caller supplies which columns are editable/calculated and may add its
    own formulas, validations, and protection after this presentation scaffold.
    """
    headers, header_set = _headers_index(headers)
    if not isinstance(start_row, int) or start_row < 1:
        raise ValueError("start_row must be a positive integer")
    if rows < 1:
        raise ValueError("rows must be at least 1")
    formula_columns = tuple(formula_columns or ())
    input_columns = tuple(input_columns if input_columns is not None
                          else [name for name in headers if name not in formula_columns])
    required_columns = tuple(required_columns or ())
    _validate_columns(headers, input_columns, formula_columns, required_columns)
    if set(input_columns) & set(formula_columns):
        raise ValueError("A column cannot be both editable and calculated")
    if not set(required_columns).issubset(input_columns):
        raise ValueError("Required columns must be editable input columns")

    header_row = start_row + 4
    last_col = len(headers)
    last_row = header_row + rows
    title_block(ws, title, subtitle, last_col, title_row=start_row, subtitle_row=start_row + 1)
    ws.merge_cells(start_row=start_row + 2, start_column=1, end_row=start_row + 2, end_column=last_col)
    ws.cell(start_row + 2, 1, instructions)
    style_note(ws.cell(start_row + 2, 1))
    ws.cell(start_row + 3, 1, "EDITABLE INPUT")
    style_input_cell(ws.cell(start_row + 3, 1))
    ws.cell(start_row + 3, 2, "CALCULATED FIELD")
    style_formula_cell(ws.cell(start_row + 3, 2))
    ws.cell(start_row + 3, 3, "* REQUIRED FIELD")
    ws.cell(start_row + 3, 3).font = Font(name="Aptos", size=9, bold=True, color="9A3412")

    for col, header in enumerate(headers, 1):
        cell = ws.cell(header_row, col, header)
        style_header(cell)
        if header in required_columns:
            cell.font = Font(name="Aptos", size=10, bold=True, color="FEE2E2")
            cell.comment = Comment("Required field. Complete this value for each record.", "Portfolio")
        for row in range(header_row + 1, last_row + 1):
            body = ws.cell(row, col)
            if header in input_columns:
                style_input_cell(body)
            elif header in formula_columns:
                style_formula_cell(body)
            else:
                body.fill = solid_fill(PALETTE["soft_grey"])

        requested_width = (column_widths or {}).get(header)
        ws.column_dimensions[get_column_letter(col)].width = (
            requested_width if requested_width is not None
            else max(13, min(30, len(header) + 5))
        )

    if table_name:
        if not re.match(r"^[A-Za-z_][A-Za-z0-9_.]*$", table_name):
            raise ValueError("table_name must be a valid Excel table name")
        for other_ws in ws.parent.worksheets:
            if table_name in other_ws.tables and other_ws is not ws:
                raise ValueError(f"Table name already exists in workbook: {table_name}")
        add_table(ws, table_name,
                  f"A{header_row}:{get_column_letter(last_col)}{last_row}")

    setup_sheet(ws, freeze=f"A{header_row + 1}", zoom=85,
                tab_color=PALETTE["blue"])
    configure_print_layout(
        ws, orientation="landscape", repeat_rows=f"{start_row}:{header_row}",
        print_area=f"A{start_row}:{get_column_letter(last_col)}{last_row}",
    )
    return {
        "header_row": header_row,
        "first_data_row": header_row + 1,
        "last_data_row": last_row,
        "last_column": last_col,
        "table_name": table_name,
        "input_columns": input_columns,
        "formula_columns": formula_columns,
        "required_columns": required_columns,
    }


def build_report_template(
    ws,
    title,
    subtitle,
    end_column,
    summary_metrics,
    sections,
    *,
    period_label="Reporting period",
):
    """Build a printable report with KPI summary cards and structured sections.

    Each metric is a mapping with label, value/formula, and optional
    number_format/accent. Each section is a mapping with title and optional
    description, headers, table_name, and rows, or a simple title string.
    """
    if end_column < 2:
        raise ValueError("end_column must be at least 2")
    if not summary_metrics:
        raise ValueError("At least one summary metric is required")
    if not sections:
        raise ValueError("At least one report section is required")
    if len(summary_metrics) > end_column // 2:
        raise ValueError("Not enough columns for the requested summary cards")

    title_block(ws, title, subtitle, end_column)
    section_heading(ws, 4, 1, end_column, "EXECUTIVE SUMMARY")
    ws.cell(5, 1, period_label)
    ws.merge_cells(start_row=5, start_column=1, end_row=5, end_column=end_column)
    style_note(ws.cell(5, 1), emphasis=True)
    ws.cell(5, 1).alignment = Alignment(horizontal="left", vertical="center",
                                         wrap_text=False)

    card_count = len(summary_metrics)
    card_width = max(2, end_column // card_count)
    card_rows = []
    for index, metric in enumerate(summary_metrics):
        if not isinstance(metric, dict) or not str(metric.get("label", "")).strip():
            raise ValueError("Each summary metric needs a non-empty label")
        start_col = 1 + index * card_width
        end_card_col = end_column if index == card_count - 1 else min(end_column, start_col + card_width - 1)
        if end_card_col - start_col + 1 < 2:
            raise ValueError("Each summary card needs at least two columns")
        label_range = f"{get_column_letter(start_col)}6:{get_column_letter(end_card_col)}6"
        value_range = f"{get_column_letter(start_col)}7:{get_column_letter(end_card_col)}8"
        kpi_card(
            ws, label_range, value_range, metric["label"],
            metric.get("value", metric.get("formula", "")),
            accent=metric.get("accent", PALETTE["teal"]),
            number_format=metric.get("number_format", "0"),
        )
        card_rows.append({"label_range": label_range, "value_range": value_range})

    section_rows = {}
    table_ranges = {}
    row = 10
    for section in sections:
        spec = {"title": section} if isinstance(section, str) else dict(section)
        heading = str(spec.get("title", "")).strip()
        if not heading or heading in section_rows:
            raise ValueError("Report section titles must be non-empty and unique")
        section_rows[heading] = row
        section_heading(ws, row, 1, end_column, heading, color=PALETTE["navy"])
        row += 1
        description = str(spec.get("description", "")).strip()
        if description:
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=end_column)
            ws.cell(row, 1, description)
            style_note(ws.cell(row, 1))
            row += 1
        headers = spec.get("headers")
        if headers:
            headers, _ = _headers_index(headers)
            if len(headers) > end_column:
                raise ValueError(f"Too many columns in report section: {heading}")
            for col, label in enumerate(headers, 1):
                style_header(ws.cell(row, col))
                ws.cell(row, col, label)
            header_row = row
            row += 1
            data_rows = int(spec.get("rows", 5))
            if data_rows < 1:
                raise ValueError("Report table rows must be at least 1")
            for body_row in range(row, row + data_rows):
                for col in range(1, len(headers) + 1):
                    ws.cell(body_row, col).fill = solid_fill(PALETTE["soft_grey"])
            table_name = spec.get("table_name")
            if table_name:
                add_table(
                    ws, table_name,
                    f"A{header_row}:{get_column_letter(len(headers))}{row + data_rows - 1}",
                )
            table_ranges[heading] = (
                header_row, row, row + data_rows - 1, len(headers)
            )
            row += data_rows
        row += 2

    ws.column_dimensions["A"].width = max(20, min(30, end_column * 3))
    setup_sheet(ws, freeze=None, zoom=85, tab_color=PALETTE["navy"])
    configure_print_layout(
        ws, orientation="landscape", repeat_rows="1:4",
        print_area=f"A1:{get_column_letter(end_column)}{row - 1}",
    )
    return {
        "summary_cards": card_rows,
        "section_rows": section_rows,
        "table_ranges": table_ranges,
        "last_row": row - 1,
    }


def build_form_template(
    ws,
    title,
    subtitle,
    fields,
    *,
    end_column=6,
    input_start_col=2,
    instructions="Complete the required fields marked with *. Use the notes beside each field when provided.",
):
    """Build a grouped guided form with required cues and optional dropdowns.

    Field dictionaries support: label, required, group, help, default, options,
    and type (text, date, whole, decimal). Validation is only added when the
    field definition supplies a supported type or explicit options.
    """
    if not fields:
        raise ValueError("At least one form field is required")
    if end_column < 2 or input_start_col < 2 or input_start_col > end_column:
        raise ValueError("Invalid form column layout")

    title_block(ws, title, subtitle, end_column)
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=end_column)
    ws.cell(3, 1, instructions)
    style_note(ws.cell(3, 1))
    section_heading(ws, 4, 1, end_column, "FORM DETAILS")

    field_rows = {}
    validations = {}
    row = 5
    current_group = None
    for raw_field in fields:
        spec = {"label": raw_field} if isinstance(raw_field, str) else dict(raw_field)
        label = str(spec.get("label", "")).strip()
        if not label or label in field_rows:
            raise ValueError("Form field labels must be non-empty and unique")
        group = str(spec.get("group", "")).strip()
        if group and group != current_group:
            section_heading(ws, row, 1, end_column, group, color=PALETTE["blue"])
            row += 1
            current_group = group

        required = bool(spec.get("required", False))
        display_label = f"{label} *" if required else label
        label_cell = ws.cell(row, 1, display_label)
        label_cell.font = Font(name="Aptos", size=10, bold=True,
                               color="9A3412" if required else PALETTE["ink"])
        label_cell.alignment = label_cell.alignment.copy(vertical="center", wrap_text=True)

        if input_start_col < end_column:
            ws.merge_cells(
                start_row=row, start_column=input_start_col,
                end_row=row, end_column=end_column,
            )
        input_cell = ws.cell(row, input_start_col)
        if "default" in spec:
            input_cell.value = spec["default"]
        style_input_cell(input_cell)
        input_cell.protection = input_cell.protection.copy(locked=False)
        input_cell.comment = Comment(
            "Required field." if required else "Optional field.",
            "Portfolio",
        )
        field_rows[label] = row

        options = spec.get("options")
        field_type = str(spec.get("type", "")).lower()
        validation = None
        if options:
            values = [str(value).strip() for value in options]
            if not values or any(not value for value in values) or len(set(values)) != len(values):
                raise ValueError(f"Options must be non-empty and unique for {label}")
            formula = '"' + ",".join(values) + '"'
            if len(formula) > 255:
                raise ValueError(f"Dropdown options exceed Excel's 255-character limit for {label}")
            validation = DataValidation(type="list", formula1=formula,
                                         allow_blank=not required)
        elif field_type == "text":
            validation = DataValidation(type="textLength", operator="greaterThanOrEqual",
                                        formula1="1", allow_blank=not required)
        elif field_type == "date":
            validation = DataValidation(type="date", operator="between",
                                        formula1="DATE(1900,1,1)",
                                        formula2="DATE(9999,12,31)",
                                        allow_blank=not required)
        elif field_type == "whole":
            validation = DataValidation(type="whole", operator="greaterThanOrEqual",
                                        formula1="0", allow_blank=not required)
        elif field_type == "decimal":
            validation = DataValidation(type="decimal", operator="greaterThanOrEqual",
                                        formula1="0", allow_blank=not required)
        if validation is not None:
            validation.showErrorMessage = True
            validation.errorTitle = "Check this entry"
            validation.error = "Enter a value that matches the field requirements."
            ws.add_data_validation(validation)
            validation.add(input_cell.coordinate)
            validations[label] = validation.type

        help_text = str(spec.get("help", "")).strip()
        if help_text:
            help_row = row + 1
            if input_start_col < end_column:
                ws.merge_cells(start_row=help_row, start_column=input_start_col,
                               end_row=help_row, end_column=end_column)
            help_cell = ws.cell(help_row, input_start_col, help_text)
            style_note(help_cell)
            row += 1
        ws.row_dimensions[row].height = 25
        row += 2

    setup_sheet(ws, freeze=None, zoom=90, tab_color=PALETTE["teal"])
    configure_print_layout(
        ws, orientation="portrait", fit_to_width=1, fit_to_height=0,
        print_area=f"A1:{get_column_letter(end_column)}{row - 1}",
    )
    return {
        "field_rows": field_rows,
        "validations": validations,
        "first_field_row": min(field_rows.values()),
        "last_field_row": max(field_rows.values()),
        "last_row": row - 1,
    }

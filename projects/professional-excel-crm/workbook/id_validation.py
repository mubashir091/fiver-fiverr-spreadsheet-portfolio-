"""Workbook-native duplicate-ID validation and highlighting helpers."""

from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation


def add_duplicate_id_controls(
    worksheet,
    *,
    column_letter: str,
    first_row: int,
    last_row: int,
    header_row: int,
    entity_name: str,
) -> None:
    """Warn on typed duplicate IDs and highlight duplicates after paste/import.

    Excel data validation can be bypassed by some paste operations. Conditional
    formatting is therefore the persistent detection layer for duplicate values
    in the current register range.

    Use explicit opaque ARGB colors for the conditional-formatting differential
    style. The shared design helper emitted a transparent alpha channel here,
    which did not reliably highlight both matching IDs in the styled CRM table.
    """
    if first_row < 1 or last_row < first_row:
        raise ValueError("A valid ID data range is required.")
    if not column_letter or not column_letter.isalpha():
        raise ValueError("column_letter must be an Excel column label.")

    cell_range = f"{column_letter}{first_row}:{column_letter}{last_row}"
    first_cell = f"{column_letter}{first_row}"
    full_range = f"${column_letter}${first_row}:${column_letter}${last_row}"
    unique_formula = f'=OR({first_cell}="",COUNTIF({full_range},{first_cell})=1)'

    validation = DataValidation(type="custom", formula1=unique_formula, allow_blank=True)
    validation.errorStyle = "stop"
    validation.showErrorMessage = True
    validation.errorTitle = "Duplicate ID"
    validation.error = (
        f"This {entity_name} ID is already used by another current record. "
        "Enter a unique ID. An ID may be reused after its previous record is deleted."
    )
    validation.showInputMessage = True
    validation.promptTitle = f"{entity_name} ID"
    validation.prompt = (
        "IDs must be unique among current records. Pasted duplicates may be accepted "
        "by Excel but will be highlighted in red."
    )
    worksheet.add_data_validation(validation)
    validation.add(cell_range)

    duplicate_formula = f'AND({first_cell}<>"",COUNTIF({full_range},{first_cell})>1)'
    duplicate_fill = PatternFill(fill_type="solid", fgColor="FFFFC7CE")
    duplicate_font = Font(color="FF9C0006")
    worksheet.conditional_formatting.add(
        cell_range,
        FormulaRule(
            formula=[duplicate_formula],
            fill=duplicate_fill,
            font=duplicate_font,
        ),
    )
    worksheet.cell(header_row, ord(column_letter.upper()) - 64).comment = Comment(
        f"{entity_name} IDs are editable. Each ID must be unique among records "
        "currently in this worksheet. If a record is deleted, its ID may be reused. "
        "Excel may accept duplicates pasted from another range; duplicate IDs are "
        "highlighted red so they can be corrected.",
        "CRM",
    )

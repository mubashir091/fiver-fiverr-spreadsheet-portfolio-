"""Connect Activities to valid Contacts and preview the selected person's name."""
from __future__ import annotations

from copy import copy

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

from template.design_system import style_formula_cell


CONTACT_ID_COLUMN_FORMULA = "Contacts!$A:$A"
CONTACT_CUSTOMER_ID_COLUMN_FORMULA = "Contacts!$B:$B"


def _add_list_validation(ws, target: str) -> DataValidation:
    rule = DataValidation(type="list", formula1="=ContactIDOptions", allow_blank=True)
    rule.errorStyle = "stop"
    rule.showErrorMessage = True
    rule.errorTitle = "Choose an existing Contact"
    rule.error = "Select a Contact ID from the Contacts worksheet."
    rule.showInputMessage = True
    rule.promptTitle = "Contact relationship"
    rule.prompt = (
        "Choose a Contact ID. Enter the Activity's Customer ID first; "
        "the selected Contact must belong to that Customer."
    )
    ws.add_data_validation(rule)
    rule.add(target)
    return rule


def connect_activities_to_contacts(
    workbook: Workbook,
    *,
    activities_result: dict,
    contacts_result: dict,
) -> dict:
    """Add Contact ID dropdowns, Customer-match checks and an automatic name preview."""
    if "Activities" not in workbook.sheetnames or "Contacts" not in workbook.sheetnames:
        raise ValueError("Activities and Contacts must both exist in the same workbook.")

    activities_ws = activities_result.get("worksheet")
    contacts_ws = contacts_result.get("worksheet")
    if (
        activities_ws is None
        or activities_ws.title != "Activities"
        or activities_result.get("table_name") != "tblActivities"
    ):
        raise ValueError("activities_result must reference the approved tblActivities worksheet.")
    if (
        contacts_ws is None
        or contacts_ws.title != "Contacts"
        or contacts_result.get("table_name") != "tblContacts"
    ):
        raise ValueError("contacts_result must reference the approved tblContacts worksheet.")
    if activities_ws.tables.get("tblActivities") is None or contacts_ws.tables.get("tblContacts") is None:
        raise ValueError("Both approved CRM tables must exist before connecting Activities to Contacts.")

    quick = activities_result.get("quick_entry_cells")
    required_quick_fields = {"Contact ID", "Contact Name (auto)", "Customer ID"}
    if not isinstance(quick, dict) or not required_quick_fields <= set(quick):
        raise ValueError("Activities quick-entry panel must expose Contact ID, Contact Name and Customer ID cells.")

    first = activities_result["first_data_row"]
    last = activities_result["last_data_row"]
    contact_first = contacts_result["first_data_row"]
    contact_last = contacts_result["last_data_row"]

    # Use a direct worksheet range for Data Validation compatibility. Dynamic
    # FILTER() names can produce empty dropdowns in Excel mobile and other clients.
    contact_id_options_formula = f"'Contacts'!$A${contact_first}:$A${contact_last}"
    defined_formulas = {
        "ContactIDOptions": contact_id_options_formula,
        "ContactIDColumn": CONTACT_ID_COLUMN_FORMULA,
        "ContactCustomerIDColumn": CONTACT_CUSTOMER_ID_COLUMN_FORMULA,
    }
    for name, formula in defined_formulas.items():
        if name in workbook.defined_names:
            del workbook.defined_names[name]
        workbook.defined_names.add(DefinedName(name, attr_text=formula))

    contact_ids = f'INDIRECT("\'Contacts\'!$A${contact_first}:$A${contact_last}")'
    contact_customers = f'INDIRECT("\'Contacts\'!$B${contact_first}:$B${contact_last}")'
    register_range = f"N{first}:N{last}"
    _add_list_validation(activities_ws, register_range)
    _add_list_validation(activities_ws, quick["Contact ID"])

    # A Contact is valid only when its Customer ID matches the Activity's Customer ID.
    register_match = (
        f'=OR($N{first}="",COUNTIFS({contact_ids},$N{first},'
        f'{contact_customers},$K{first})>0)'
    )
    match_rule = DataValidation(type="custom", formula1=register_match, allow_blank=True)
    match_rule.errorStyle = "stop"
    match_rule.showErrorMessage = True
    match_rule.errorTitle = "Contact and Customer do not match"
    match_rule.error = "Choose a Contact that belongs to the Customer linked to this Activity."
    match_rule.showInputMessage = True
    match_rule.promptTitle = "Matching Customer required"
    match_rule.prompt = "Enter the Customer ID first, then choose one of that Customer's Contacts."
    activities_ws.add_data_validation(match_rule)
    match_rule.add(register_range)

    mismatch_formula = (
        f'AND($N{first}<>"",COUNTIFS({contact_ids},$N{first},'
        f'{contact_customers},$K{first})=0)'
    )
    activities_ws.conditional_formatting.add(
        register_range,
        FormulaRule(
            formula=[mismatch_formula],
            fill=PatternFill(fill_type="solid", fgColor="FFFFC7CE"),
            font=Font(color="FF9C0006"),
        ),
    )

    contact_col, contact_row = quick["Contact ID"][0], int(quick["Contact ID"][1:])
    customer_col, customer_row = quick["Customer ID"][0], int(quick["Customer ID"][1:])
    quick_match_formula = (
        f'=OR({contact_col}{contact_row}="",COUNTIFS({contact_ids},'
        f'{contact_col}{contact_row},{contact_customers},{customer_col}{customer_row})>0)'
    )
    quick_match = DataValidation(type="custom", formula1=quick_match_formula, allow_blank=True)
    quick_match.errorStyle = "stop"
    quick_match.showErrorMessage = True
    quick_match.errorTitle = "Contact and Customer do not match"
    quick_match.error = "Choose a Contact that belongs to the Customer entered in this panel."
    activities_ws.add_data_validation(quick_match)
    quick_match.add(quick["Contact ID"])

    quick_mismatch_formula = (
        f'AND({contact_col}{contact_row}<>"",COUNTIFS({contact_ids},'
        f'{contact_col}{contact_row},{contact_customers},{customer_col}{customer_row})=0)'
    )
    activities_ws.conditional_formatting.add(
        quick["Contact ID"],
        FormulaRule(
            formula=[quick_mismatch_formula],
            fill=PatternFill(fill_type="solid", fgColor="FFFFC7CE"),
            font=Font(color="FF9C0006"),
        ),
    )

    # Keep the approved 18-column register; show the person's name in the quick-entry preview.
    name_cell = activities_ws[quick["Contact Name (auto)"]]
    name_cell.value = (
        f'=IFERROR(TRIM(INDEX(Contacts!$C:$C,MATCH({contact_col}{contact_row},'
        f'Contacts!$A:$A,0))&" "&INDEX(Contacts!$D:$D,MATCH({contact_col}{contact_row},'
        f'Contacts!$A:$A,0))),"")'
    )
    style_formula_cell(name_cell)
    protection = copy(name_cell.protection)
    protection.locked = True
    name_cell.protection = protection
    name_cell.comment = Comment(
        "Automatically displays the selected Contact's First Name and Last Name. "
        "The Activity register stores Contact ID; this preview does not add an unapproved register column.",
        "CRM",
    )
    activities_ws.cell(activities_result["header_row"], 14).comment = Comment(
        "Optional relationship. Select a Contact ID from the dropdown. The Contact must belong "
        "to the Customer ID linked to this Activity. Mismatched pasted values are highlighted red.",
        "CRM",
    )
    activities_ws["A3"] = (
        "Activities now includes a Contact ID selector. Select the Activity's Customer ID first; "
        "the Contact must belong to that Customer. The quick-entry panel previews the selected person's name."
    )
    activities_ws["A3"].comment = None

    note_row = activities_result.get("note_row")
    if note_row:
        activities_ws.cell(note_row, 1).value = (
            "IMPLEMENTATION BOUNDARY: Contact IDs are selected from the Contacts register. "
            "A Contact must belong to the Activity's linked Customer; invalid pasted/mismatched links "
            "are highlighted red. The quick-entry panel displays the selected person's name automatically. "
            "The workbook still does not allocate permanent Activity IDs, save records or update Last Contact Date."
        )

    return {
        "defined_names": tuple(defined_formulas),
        "validation_ranges": (register_range, quick["Contact ID"]),
        "relationship_validation_range": register_range,
        "quick_entry_name_preview": quick["Contact Name (auto)"],
        "mismatch_formula": mismatch_formula,
        "source_table": "tblContacts",
    }

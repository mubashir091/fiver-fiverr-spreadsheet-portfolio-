"""Connect the Contacts register to valid Customer IDs in the Customers table."""
from __future__ import annotations

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation


CUSTOMER_ID_OPTIONS_FORMULA = (
    '=IFERROR(FILTER(tblCustomers[Customer ID],tblCustomers[Customer ID]<>""),"")'
)


def connect_contacts_to_customers(
    workbook: Workbook,
    *,
    customers_result: dict,
    contacts_result: dict,
) -> dict:
    """Add a live Customer ID dropdown and a pasted-invalid-ID warning to Contacts."""
    expected = (
        ("Customers", "tblCustomers", customers_result),
        ("Contacts", "tblContacts", contacts_result),
    )
    for sheet_name, table_name, result in expected:
        if sheet_name not in workbook.sheetnames:
            raise ValueError(f"{sheet_name} worksheet is required for Contacts relationships.")
        ws = result.get("worksheet")
        if ws is None or ws.title != sheet_name or result.get("table_name") != table_name:
            raise ValueError(f"Relationship integration requires the approved {table_name} source.")

    customer_ws = customers_result["worksheet"]
    contacts_ws = contacts_result["worksheet"]
    customer_table = customer_ws.tables.get("tblCustomers")
    contacts_table = contacts_ws.tables.get("tblContacts")
    if customer_table is None or contacts_table is None:
        raise ValueError("Both approved CRM tables must exist before connecting Contacts.")

    # Reuse the workbook-level name so the dropdown grows with the Customers table.
    if "CustomerIDOptions" in workbook.defined_names:
        del workbook.defined_names["CustomerIDOptions"]
    workbook.defined_names.add(
        DefinedName("CustomerIDOptions", attr_text=CUSTOMER_ID_OPTIONS_FORMULA)
    )

    first = contacts_result["first_data_row"]
    last = contacts_result["last_data_row"]
    customer_first = customers_result["first_data_row"]
    customer_last = customers_result["last_data_row"]
    target = f"B{first}:B{last}"

    validation = DataValidation(
        type="list",
        formula1="=CustomerIDOptions",
        allow_blank=False,
    )
    validation.errorStyle = "stop"
    validation.showErrorMessage = True
    validation.errorTitle = "Choose an existing Customer"
    validation.error = "Select a Customer ID that exists in the Customers worksheet."
    validation.showInputMessage = True
    validation.promptTitle = "Customer relationship"
    validation.prompt = (
        "Choose an existing Customer ID. One customer can have multiple Contacts. "
        "Pasted values are checked separately and invalid links are highlighted."
    )
    contacts_ws.add_data_validation(validation)
    validation.add(target)

    # Data validation can be bypassed by paste; this catches missing/deleted Customer IDs.
    invalid_formula = (
        f'AND(B{first}<>"",COUNTIF(CustomerIDOptions,B{first})=0)'
    )
    contacts_ws.conditional_formatting.add(
        target,
        FormulaRule(
            formula=[invalid_formula],
            fill=PatternFill(fill_type="solid", fgColor="FFFFC7CE"),
            font=Font(color="FF9C0006"),
        ),
    )
    contacts_ws.cell(contacts_result["header_row"], 2).comment = Comment(
        "Required relationship. Select an existing Customer ID from the dropdown. "
        "A Customer may have multiple Contacts. Pasted invalid IDs are highlighted red.",
        "CRM",
    )
    contacts_ws["A3"] = (
        "All eight fields are editable. Select a valid Customer ID from the dropdown; "
        "one Customer may have multiple Contacts. Duplicate Contact IDs and invalid Customer links are flagged."
    )
    note_row = contacts_result.get("note_row")
    if note_row:
        contacts_ws.cell(note_row, 1).value = (
            "IMPLEMENTATION BOUNDARY: Contacts now has a live Customer ID dropdown sourced from the "
            "Customers register, plus red highlighting for invalid pasted/deleted Customer IDs. "
            "The Activity Contact ID dropdown and automatic person-name display are the next separate integration."
        )

    return {
        "defined_name": "CustomerIDOptions",
        "validation_range": target,
        "invalid_link_formula": invalid_formula,
        "source_table": "tblCustomers",
        "customer_source_range": f"A{customer_first}:A{customer_last}",
    }

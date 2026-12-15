"""Generate a sample-data workbook to review Activities → Contacts integration."""
from datetime import date, time
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
import sys

from openpyxl import Workbook

PROJECT_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_ROOT))

from workbook.activities_contacts_integration import connect_activities_to_contacts  # noqa: E402
from workbook.activities_settings_integration import connect_activities_sheet_to_settings  # noqa: E402
from workbook.activities_sheet import build_activities_sheet  # noqa: E402
from workbook.contacts_relationships_integration import connect_contacts_to_customers  # noqa: E402
from workbook.contacts_sheet import build_contacts_sheet  # noqa: E402
from workbook.customers_sheet import build_customers_sheet  # noqa: E402
from workbook.settings_sheet import build_settings_sheet  # noqa: E402


def normalize_and_verify_defined_names(workbook: Workbook, target: Path) -> None:
    """Remove invalid leading '=' characters and verify the saved OOXML names."""
    for defined_name in workbook.defined_names.values():
        if defined_name.attr_text and defined_name.attr_text.startswith("="):
            defined_name.attr_text = defined_name.attr_text[1:]

    normalize_and_verify_defined_names(workbook, target)

    namespace = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with ZipFile(target) as archive:
        root = ET.fromstring(archive.read("xl/workbook.xml"))
    names = root.findall(".//x:definedName", namespace)
    invalid = [
        node.attrib.get("name", "(unnamed)")
        for node in names
        if (node.text or "").startswith("=")
    ]
    if invalid:
        raise RuntimeError(
            "Invalid defined-name formulas still begin with '=': " + ", ".join(invalid)
        )
    required = {
        "CustomerIDOptions", "ActivityTypeOptions", "ActivityStatusOptions",
        "ActivityDirectionOptions", "ActivityOutcomeOptions", "ActivityOwnerOptions",
        "ContactIDOptions", "ContactIDColumn", "ContactCustomerIDColumn",
    }
    present = {node.attrib.get("name") for node in names}
    missing = sorted(required - present)
    if missing:
        raise RuntimeError("Required CRM defined names are missing: " + ", ".join(missing))


def main() -> None:
    output = Path("review-output")
    output.mkdir(parents=True, exist_ok=True)

    workbook = Workbook()
    workbook.remove(workbook.active)
    settings = build_settings_sheet(workbook)
    customers = build_customers_sheet(workbook, rows=12)
    contacts = build_contacts_sheet(workbook, rows=12)
    activities = build_activities_sheet(workbook, rows=12)

    customer_rows = [
        ("CUST-0001", date(2026, 1, 10), None, "Amina", "Khan", "Founder",
         "Northstar Studio", "Business", "amina@example.com", "0300-1111111",
         "https://northstar.example", date(2026, 1, 10), "Active", "M. Ali",
         None, None, "Sample business customer", date(2026, 1, 10)),
        ("CUST-0002", date(2026, 2, 5), None, "Omar", "Sheikh", "Operations Manager",
         "Harbor & Pine", "Business", "omar@example.com", "0300-2222222",
         "https://harborpine.example", date(2026, 2, 5), "Active", "S. Ahmed",
         None, None, "Sample business customer", date(2026, 2, 5)),
        ("CUST-0003", date(2026, 3, 1), None, "Sara", "Malik", "Consultant",
         "", "Individual", "sara@example.com", "0300-3333333",
         "", date(2026, 3, 1), "Active", "M. Ali",
         None, None, "Sample individual customer", date(2026, 3, 1)),
    ]
    for offset, values in enumerate(customer_rows):
        row = customers["first_data_row"] + offset
        for col, value in enumerate(values, 1):
            customers["worksheet"].cell(row, col, value)

    contact_rows = [
        ("CONT-0001", "CUST-0001", "Amina", "Khan", "Founder",
         "amina@example.com", "0300-1111111", "https://northstar.example"),
        ("CONT-0002", "CUST-0001", "Bilal", "Ahmed", "Finance Lead",
         "bilal@example.com", "0300-1111112", "https://northstar.example"),
        ("CONT-0003", "CUST-0002", "Omar", "Sheikh", "Operations Manager",
         "omar@example.com", "0300-2222222", "https://harborpine.example"),
        ("CONT-0004", "CUST-0003", "Sara", "Malik", "Consultant",
         "sara@example.com", "0300-3333333", ""),
    ]
    for offset, values in enumerate(contact_rows):
        row = contacts["first_data_row"] + offset
        for col, value in enumerate(values, 1):
            contacts["worksheet"].cell(row, col, value)

    activity_rows = [
        ("ACT-0001", date(2026, 12, 1), time(10, 0), "Call", "Introductory call",
         "Discussed service needs.", "Completed", "Outbound", "Connected", None,
         "CUST-0001", None, None, "CONT-0001", "M. Ali", 15, date(2026, 12, 1), date(2026, 12, 1)),
        ("ACT-0002", date(2026, 12, 2), time(11, 30), "Meeting", "Finance discussion",
         "Reviewed next steps.", "Completed", "Inbound", "Meeting Booked", None,
         "CUST-0001", None, None, "CONT-0002", "M. Ali", 30, date(2026, 12, 2), date(2026, 12, 2)),
        ("ACT-0003", date(2026, 12, 3), time(14, 0), "Email", "Project update",
         "Sent a short progress update.", "Completed", "Outbound", "Connected", None,
         "CUST-0002", None, None, "CONT-0003", "S. Ahmed", 5, date(2026, 12, 3), date(2026, 12, 3)),
        ("ACT-0004", date(2026, 12, 4), time(9, 0), "Call", "Mismatch demonstration",
         "Intentional test row: Contact CONT-0001 belongs to CUST-0001, not CUST-0002.",
         "Planned", "Outbound", "Other", None, "CUST-0002", None, None,
         "CONT-0001", "S. Ahmed", 10, date(2026, 12, 4), date(2026, 12, 4)),
    ]
    for offset, values in enumerate(activity_rows):
        row = activities["first_data_row"] + offset
        for col, value in enumerate(values, 1):
            activities["worksheet"].cell(row, col, value)

    quick = activities["quick_entry_cells"]
    activities["worksheet"][quick["Customer ID"]] = "CUST-0001"
    activities["worksheet"][quick["Contact ID"]] = "CONT-0002"

    connect_contacts_to_customers(
        workbook, customers_result=customers, contacts_result=contacts
    )
    connect_activities_sheet_to_settings(
        workbook, activities_result=activities, settings_result=settings
    )
    integration = connect_activities_to_contacts(
        workbook, activities_result=activities, contacts_result=contacts
    )

    workbook.active = workbook.sheetnames.index("Activities")
    target = output / "CRM_Activities_Contacts_Review.xlsx"
    workbook.save(target)
    print(f"Generated: {target}")
    print(f"Sheets: {workbook.sheetnames}")
    print(f"Sample Customers: {len(customer_rows)}")
    print(f"Sample Contacts: {len(contact_rows)}")
    print(f"Sample Activities: {len(activity_rows)}")
    print(f"Contact ID dropdowns: {integration['validation_ranges']}")
    print(f"Automatic Contact name preview: {integration['quick_entry_name_preview']}")
    print("ACT-0004 is intentionally mismatched to demonstrate the red warning.")


if __name__ == "__main__":
    main()

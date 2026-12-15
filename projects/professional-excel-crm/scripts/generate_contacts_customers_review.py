"""Generate a sample-data workbook to review Contacts → Customers dropdowns."""
from datetime import date
from pathlib import Path
import sys

from openpyxl import Workbook

PROJECT_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_ROOT))

from workbook.contacts_relationships_integration import connect_contacts_to_customers  # noqa: E402
from workbook.contacts_sheet import build_contacts_sheet  # noqa: E402
from workbook.customers_sheet import build_customers_sheet  # noqa: E402


def main() -> None:
    output = Path("review-output")
    output.mkdir(parents=True, exist_ok=True)

    workbook = Workbook()
    workbook.remove(workbook.active)
    customers = build_customers_sheet(workbook, rows=12)
    contacts = build_contacts_sheet(workbook, rows=12)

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

    result = connect_contacts_to_customers(
        workbook, customers_result=customers, contacts_result=contacts
    )
    workbook.active = workbook.sheetnames.index("Contacts")
    target = output / "CRM_Contacts_Customers_Relationship_Review.xlsx"
    workbook.save(target)
    print(f"Generated: {target}")
    print(f"Sheets: {workbook.sheetnames}")
    print(f"Sample Customers: {len(customer_rows)}")
    print(f"Sample Contacts: {len(contact_rows)}")
    print("CUST-0001 is intentionally linked to two Contacts to verify one-to-many relationships.")
    print(f"Customer ID dropdown: {result['validation_range']} → {result['defined_name']}")


if __name__ == "__main__":
    main()

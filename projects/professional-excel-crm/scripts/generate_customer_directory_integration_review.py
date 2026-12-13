"""Generate a combined Customers + Customer Directory review workbook."""
from pathlib import Path
import sys
from datetime import date

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from openpyxl import Workbook
from workbook.customers_sheet import build_customers_sheet
from workbook.reports_sheet import build_reports_sheet
from workbook.customer_directory_integration import connect_customer_directory

def main():
    output = ROOT / "review-output"
    output.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    wb.remove(wb.active)
    customers = build_customers_sheet(wb, rows=20)
    reports = build_reports_sheet(wb, detail_rows=20, report_keys=("customer_directory",))
    connected = connect_customer_directory(wb, customers_result=customers, reports_result=reports)
    ws = customers["worksheet"]
    records = [
        ("C-001", date(2026, 12, 1), "Ava", "Khan", "Northwind Ltd", "Business", "ava@example.test", "Active", "Alex", date(2026, 12, 1)),
        ("C-002", date(2026, 12, 2), "Noah", "Ali", "", "Individual", "noah@example.test", "Active", "Alex", date(2026, 12, 2)),
        ("C-003", date(2026, 12, 3), "Mia", "Raza", "Bluebird Co", "Business", "mia@example.test", "Inactive", "Blair", date(2026, 12, 3)),
        ("C-004", date(2026, 11, 28), "Leo", "Ahmed", "", "Individual", "leo@example.test", "On Hold", "Blair", date(2026, 11, 29)),
        ("C-005", date(2026, 12, 5), "Zara", "Iqbal", "Cedar Works", "Business", "zara@example.test", "Active", "Blair", date(2026, 12, 5)),
        ("C-006", date(2026, 12, 6), "Omar", "Shah", "", "Individual", "omar@example.test", "Active", "Alex", date(2026, 12, 6)),
    ]
    for row, record in enumerate(records, customers["first_data_row"]):
        cid, added, first, last, company, kind, email, status, owner, since = record
        values = {1: cid, 2: added, 4: first, 5: last, 7: company, 8: kind, 9: email, 12: since, 13: status, 14: owner}
        for col, value in values.items():
            ws.cell(row, col, value)
    wb.active = wb.sheetnames.index("Reports")
    target = output / "CRM_Customer_Directory_Integrated_Review.xlsx"
    wb.save(target)
    print(f"Generated: {target}")
    print(f"Connected report: {connected['source_table']}")
    print(f"Customer rows: {customers['first_data_row']}:{customers['last_data_row']}")

if __name__ == "__main__":
    main()

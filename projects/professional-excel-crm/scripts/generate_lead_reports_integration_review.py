"""Generate the combined Leads + Reports workbook for integration review."""
from pathlib import Path
from datetime import date
import sys
from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from workbook.leads_sheet import build_leads_sheet
from workbook.lead_reports_integration import connect_lead_reports
from workbook.reports_sheet import REPORT_GROUPS, build_reports_sheet


def main():
    output = ROOT / "review-output"
    output.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    workbook.remove(workbook.active)
    leads = build_leads_sheet(workbook, rows=25)
    reports = build_reports_sheet(workbook, detail_rows=8, report_keys=REPORT_GROUPS[0][:2])
    connected = connect_lead_reports(workbook, leads_result=leads, reports_result=reports)

    # Synthetic review-only records make the formula outputs and filters inspectable.
    sample = [
        ("L-001", date(2026, 12, 1), "Website", "Alex", "New", 1200),
        ("L-002", date(2026, 12, 2), "Referral", "Blair", "Contacted", 900),
        ("L-003", date(2026, 12, 3), "Website", "Alex", "Qualified", 1800),
        ("L-004", date(2026, 12, 4), "Email", "Blair", "Unqualified", 500),
        ("L-005", date(2026, 12, 5), "Referral", "Alex", "Converted", 2200),
        ("L-006", date(2026, 12, 6), "Other", "Blair", "Lost", 700),
        ("L-007", date(2026, 12, 7), "", "Alex", "Converted", 1500),
        ("L-008", date(2026, 12, 8), "Social Media", "Blair", "Qualified", 1100),
    ]
    leads_ws = leads["worksheet"]
    for row, record in enumerate(sample, leads["first_data_row"]):
        lead_id, added, source, owner, status, value = record
        leads_ws.cell(row, 1, lead_id)
        leads_ws.cell(row, 2, added)
        leads_ws.cell(row, 10, source)
        leads_ws.cell(row, 11, owner)
        leads_ws.cell(row, 12, status)
        leads_ws.cell(row, 14, value)
    workbook.active = workbook.sheetnames.index("Reports")
    target = output / "CRM_Lead_Reports_Integrated_Review.xlsx"
    workbook.save(target)
    print(f"Generated: {target}")
    print(f"Sheets: {workbook.sheetnames}")
    print(f"Lead source table: {leads['table_name']} ({leads['first_data_row']}:{leads['last_data_row']})")
    print(f"Connected report groups: {', '.join(connected)}")


if __name__ == "__main__":
    main()

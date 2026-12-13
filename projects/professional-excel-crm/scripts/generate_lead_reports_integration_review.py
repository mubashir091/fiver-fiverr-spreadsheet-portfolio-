"""Generate the combined Leads + Reports workbook for integration review."""
from pathlib import Path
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
    workbook.active = workbook.sheetnames.index("Reports")
    target = output / "CRM_Lead_Reports_Integrated_Review.xlsx"
    workbook.save(target)
    print(f"Generated: {target}")
    print(f"Sheets: {workbook.sheetnames}")
    print(f"Lead source table: {leads['table_name']} ({leads['first_data_row']}:{leads['last_data_row']})")
    print(f"Connected report groups: {', '.join(connected)}")


if __name__ == "__main__":
    main()

"""Generate a review workbook for Sales Performance and Sales Targets."""
from datetime import date
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from openpyxl import Workbook
from core.attribution import ClosureAttribution
from workbook.historical_sales_reports_integration import connect_historical_sales_reports
from workbook.reports_sheet import build_reports_sheet
from workbook.sales_targets_sheet import build_sales_targets_sheet


def main():
    output = ROOT / "review-output"
    output.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    wb.remove(wb.active)
    sales = build_sales_targets_sheet(wb, rows=10)
    reports = build_reports_sheet(
        wb, detail_rows=10,
        report_keys=("sales_performance", "sales_targets"),
    )
    today = date.today()
    owners = [{
        "Workspace ID": "WS-DEMO", "Owner ID": "OWN-001", "Owner Name": "Alex Morgan",
        "Active Status": "Active", "Start Date": "2025-01-01", "End Date": "",
    }, {
        "Workspace ID": "WS-DEMO", "Owner ID": "OWN-002", "Owner Name": "Jamie Lee",
        "Active Status": "Active", "Start Date": "2025-01-01", "End Date": "",
    }]
    teams = [{
        "Workspace ID": "WS-DEMO", "Team ID": "TEAM-01", "Team Name": "North",
        "Active Status": "Active",
    }, {
        "Workspace ID": "WS-DEMO", "Team ID": "TEAM-02", "Team Name": "South",
        "Active Status": "Active",
    }]
    stages = [
        {"Stage Key": "discovery", "Stage Name": "Discovery", "Stage Category": "Open"},
        {"Stage Key": "closed_won", "Stage Name": "Closed Won", "Stage Category": "Won"},
        {"Stage Key": "closed_lost", "Stage Name": "Closed Lost", "Stage Category": "Lost"},
    ]
    deals = [
        {"Workspace ID": "WS-DEMO", "Deal ID": "DEAL-0001", "Deal Stage": "Closed Won",
         "Actual Close Date": "2026-12-05", "Deal Value": 5000},
        {"Workspace ID": "WS-DEMO", "Deal ID": "DEAL-0002", "Deal Stage": "Closed Won",
         "Actual Close Date": "2026-12-08", "Deal Value": 2500},
        {"Workspace ID": "WS-DEMO", "Deal ID": "DEAL-0003", "Deal Stage": "Discovery",
         "Actual Close Date": "", "Deal Value": 9000},
    ]
    # These represent the latest immutable snapshots returned by the central
    # repository, not the full append-only history.
    snapshots = [
        ClosureAttribution("WS-DEMO", "DEAL-0001", date(2026, 12, 5), "OWN-001", "TEAM-01"),
        ClosureAttribution("WS-DEMO", "DEAL-0002", date(2026, 12, 8), "OWN-002", "TEAM-02"),
    ]
    target = {
        "Target ID": "TGT-0001", "Target Name": "December Team Goal",
        "Target Owner": "North", "Target Scope": "Team", "Period Type": "Monthly",
        "Period Start Date": "2026-12-01", "Period End Date": "2026-12-31",
        "Sales Target": 6000, "Won Deals Target": 1,
    }
    target_row = sales["first_data_row"]
    for col, key in ((1, "Target ID"), (2, "Target Name"), (3, "Target Owner"),
                     (4, "Target Scope"), (5, "Period Type"), (6, "Period Start Date"),
                     (7, "Period End Date"), (8, "Sales Target"), (9, "Won Deals Target")):
        sales["worksheet"].cell(target_row, col, target[key])
    connected = connect_historical_sales_reports(
        wb, reports_result=reports, sales_targets_result=sales,
        deals_records=deals, targets_records=[target], closure_snapshots=snapshots,
        workspace_id="WS-DEMO", owners=owners, teams=teams, stage_settings=stages,
        reporting_currency="USD", today=today,
    )
    wb.active = wb.sheetnames.index("Reports")
    target_path = output / "CRM_Historical_Sales_Reports_Review.xlsx"
    wb.save(target_path)
    print(f"Generated: {target_path}")
    print(f"Sales Performance groups: {len(connected['sales_performance'])}")
    print(f"Sales Targets calculated: {len(connected['sales_targets'])}")
    print(f"Warnings: {len(connected['warnings'])}")


if __name__ == "__main__":
    main()

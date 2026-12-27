"""Generate combined Settings + Deals + Reports review workbook."""
from pathlib import Path
import sys
from datetime import date

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from openpyxl import Workbook
from workbook.settings_sheet import build_settings_sheet
from workbook.deals_sheet import build_deals_sheet
from workbook.deals_settings_integration import connect_deals_sheet_to_settings
from workbook.reports_sheet import build_reports_sheet
from workbook.deal_reports_integration import connect_deal_reports


def main():
    output = ROOT / "review-output"
    output.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    wb.remove(wb.active)
    settings = build_settings_sheet(wb)
    deals = build_deals_sheet(wb, rows=25)
    # Synthetic review owner; production Owner IDs and membership history are centrally managed.
    _, owner_first, _ = settings["tables"]["tblOwners"]
    settings["worksheet"].cell(owner_first, 1, "OWN-001")
    settings["worksheet"].cell(owner_first, 2, "Alex")
    settings["worksheet"].cell(owner_first, 3, "Active")
    settings["worksheet"].cell(owner_first, 4, date(2026, 1, 1))
    # Prove that reports resolve semantic stage categories, not hard-coded labels.
    _, stage_first, _ = settings["tables"]["tblDealStages"]
    settings["worksheet"].cell(stage_first, 2, "Initial Review")
    deals_integration = connect_deals_sheet_to_settings(wb, deals_result=deals, settings_result=settings)
    reports = build_reports_sheet(
        wb, detail_rows=25,
        report_keys=("deals_pipeline", "won_lost_analysis"),
    )
    connected = connect_deal_reports(
        wb, deals_result=deals, settings_result=settings, reports_result=reports
    )

    records = [
        ("D-001", "Initial Review", "Alex", 1000, date(2026, 12, 20), None, ""),
        ("D-002", "Qualified", "", 2000, date(2026, 12, 25), None, ""),
        ("D-003", "Proposal", "Alex", 3000, date(2026, 12, 30), None, ""),
        ("D-004", "Negotiation", "Alex", 4000, date(2027, 1, 5), None, ""),
        ("D-005", "Closed Won", "Alex", 5000, None, date(2026, 12, 6), ""),
        ("D-006", "Closed Lost", "", 6000, None, date(2026, 12, 7), "Other"),
        ("D-007", "Initial Review", "Alex", 700, date(2026, 12, 18), None, ""),
        ("D-008", "Closed Lost", "", 900, None, date(2026, 12, 9), "Other"),
    ]
    ws = deals["worksheet"]
    for row, record in enumerate(records, deals["first_data_row"]):
        deal_id, stage, owner, value, expected, actual, reason = record
        values = {1: deal_id, 2: f"Sample {deal_id}", 6: date(2026, 12, row - deals["first_data_row"] + 1),
                  7: owner, 8: stage, 10: value, 12: expected, 13: actual, 14: reason}
        for col, value_cell in values.items():
            ws.cell(row, col, value_cell)

    wb.active = wb.sheetnames.index("Reports")
    target = output / "CRM_Deals_WonLost_Reports_Integrated_Review.xlsx"
    wb.save(target)
    print(f"Generated: {target}")
    print(f"Settings stage table: {settings['tables']['tblDealStages']}")
    print(f"Deal source table: {deals['table_name']} ({deals['first_data_row']}:{deals['last_data_row']})")
    print(f"Connected reports: {', '.join(connected)}")
    print(f"Deal Settings formulas: {deals_integration['formula_rows']}")


if __name__ == "__main__":
    main()

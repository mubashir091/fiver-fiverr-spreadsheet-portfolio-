"""Generate combined Settings + Activities + Tasks + Reports review workbook."""
from pathlib import Path
import sys
from datetime import date, timedelta

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from openpyxl import Workbook
from workbook.settings_sheet import build_settings_sheet
from workbook.activities_sheet import build_activities_sheet
from workbook.activities_settings_integration import connect_activities_sheet_to_settings
from workbook.tasks_sheet import build_tasks_sheet
from workbook.tasks_settings_integration import connect_tasks_sheet_to_settings
from workbook.reports_sheet import build_reports_sheet
from workbook.activity_task_reports_integration import connect_activity_task_reports


def find_setting_row(ws, bounds, key):
    _, first, last = bounds
    for row in range(first, last + 1):
        if str(ws.cell(row, 1).value).casefold() == key.casefold():
            return row
    raise ValueError(f"Missing Settings key: {key}")


def main():
    output = ROOT / "review-output"
    output.mkdir(parents=True, exist_ok=True)
    today = date.today()
    wb = Workbook()
    wb.remove(wb.active)
    settings = build_settings_sheet(wb)
    activities = build_activities_sheet(wb, rows=25)
    tasks = build_tasks_sheet(wb, rows=25)
    settings_ws = settings["worksheet"]

    # Synthetic review owner and custom display labels verify stable Settings keys.
    _, owner_first, _ = settings["tables"]["tblOwners"]
    settings_ws.cell(owner_first, 1, "OWN-001")
    settings_ws.cell(owner_first, 2, "Alex")
    settings_ws.cell(owner_first, 3, "Active")
    settings_ws.cell(owner_first, 4, today - timedelta(days=100))
    call_row = find_setting_row(settings_ws, settings["tables"]["tblActivityTypes"], "call")
    settings_ws.cell(call_row, 2, "Phone Call")
    todo_row = find_setting_row(settings_ws, settings["tables"]["tblTaskStatuses"], "to_do")
    settings_ws.cell(todo_row, 2, "Not Started")

    connect_activities_sheet_to_settings(wb, activities_result=activities, settings_result=settings)
    connect_tasks_sheet_to_settings(wb, tasks_result=tasks, settings_result=settings)
    reports = build_reports_sheet(
        wb, detail_rows=25,
        report_keys=("activities_engagement", "tasks_followups"),
    )
    connected = connect_activity_task_reports(
        wb, activities_result=activities, tasks_result=tasks,
        settings_result=settings, reports_result=reports,
    )

    activity_records = [
        ("A-001", today-timedelta(days=2), "Phone Call", "Completed", "Alex", "L-001", "", "", "Connected"),
        ("A-002", today-timedelta(days=1), "Meeting", "Completed", "", "", "C-001", "", "Meeting Booked"),
        ("A-003", today, "Email", "Completed", "Alex", "L-002", "", "", "Connected"),
        ("A-004", today+timedelta(days=1), "Phone Call", "Planned", "Alex", "L-003", "", "", ""),
        ("A-005", today-timedelta(days=3), "Email", "Cancelled", "", "", "C-002", "", ""),
        ("A-006", today, "Note", "Completed", "Alex", "", "", "D-001", "Other"),
        ("A-007", today-timedelta(days=1), "Meeting", "Completed", "Alex", "L-004", "", "", "Connected"),
    ]
    aws = activities["worksheet"]
    for row, record in enumerate(activity_records, activities["first_data_row"]):
        aid, activity_date, kind, status, owner, lead, customer, deal, outcome = record
        values = {1: aid, 2: activity_date, 4: kind, 5: f"Sample {aid}", 7: status,
                  9: outcome, 10: lead, 11: customer, 12: deal, 15: owner,
                  17: activity_date, 18: activity_date}
        for col, value in values.items():
            aws.cell(row, col, value)

    task_records = [
        ("T-001", "Overdue follow-up", "Follow-up", "Not Started", "High", today-timedelta(days=5), today-timedelta(days=1), "Alex", "L-001", "", ""),
        ("T-002", "Due today call", "Call", "In Progress", "Medium", today-timedelta(days=2), today, "Alex", "", "C-001", ""),
        ("T-003", "Future waiting task", "Email", "Waiting", "Low", today-timedelta(days=2), today+timedelta(days=1), "", "", "", "D-001"),
        ("T-004", "No due date", "Internal Action", "Not Started", "Medium", today-timedelta(days=2), None, "Alex", "", "", ""),
        ("T-005", "Completed yesterday", "Follow-up", "Completed", "Low", today-timedelta(days=3), today-timedelta(days=1), "Alex", "L-002", "", ""),
        ("T-006", "Completed today", "Call", "Completed", "Low", today-timedelta(days=3), today, "", "", "C-002", ""),
        ("T-007", "Cancelled", "Other", "Cancelled", "Low", today-timedelta(days=3), today+timedelta(days=1), "Alex", "L-003", "", ""),
        ("T-008", "Unassigned due today", "Follow-up", "Not Started", "High", today-timedelta(days=1), today, "", "L-004", "", ""),
    ]
    tws = tasks["worksheet"]
    for row, record in enumerate(task_records, tasks["first_data_row"]):
        tid, title, kind, status, priority, created, due, owner, lead, customer, deal = record
        values = {1: tid, 2: title, 4: kind, 5: status, 6: priority, 7: created,
                  8: due, 10: owner, 11: lead, 12: customer, 13: deal, 18: created}
        for col, value in values.items():
            tws.cell(row, col, value)

    wb.active = wb.sheetnames.index("Reports")
    target = output / "CRM_Activities_Tasks_Reports_Integrated_Review.xlsx"
    wb.save(target)
    print(f"Generated: {target}")
    print(f"Activities source: {activities['table_name']} ({activities['first_data_row']}:{activities['last_data_row']})")
    print(f"Tasks source: {tasks['table_name']} ({tasks['first_data_row']}:{tasks['last_data_row']})")
    print(f"Connected reports: {', '.join(connected)}")
    print(f"Review date: {today}")


if __name__ == "__main__":
    main()

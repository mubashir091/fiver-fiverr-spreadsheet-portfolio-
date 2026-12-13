"""Generate a combined CRM workbook to review cross-sheet ID dropdowns."""
from pathlib import Path
import sys

from openpyxl import Workbook

PROJECT_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_ROOT))

from workbook.activities_sheet import build_activities_sheet  # noqa: E402
from workbook.activities_settings_integration import connect_activities_sheet_to_settings  # noqa: E402
from workbook.customers_sheet import build_customers_sheet  # noqa: E402
from workbook.deals_sheet import build_deals_sheet  # noqa: E402
from workbook.deals_settings_integration import connect_deals_sheet_to_settings  # noqa: E402
from workbook.leads_sheet import build_leads_sheet  # noqa: E402
from workbook.relationships_integration import connect_activity_task_relationships  # noqa: E402
from workbook.settings_sheet import build_settings_sheet  # noqa: E402
from workbook.tasks_sheet import build_tasks_sheet  # noqa: E402
from workbook.tasks_settings_integration import connect_tasks_sheet_to_settings  # noqa: E402


def main() -> None:
    output = Path("review-output")
    output.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    workbook.remove(workbook.active)

    settings = build_settings_sheet(workbook)
    leads = build_leads_sheet(workbook, rows=25)
    customers = build_customers_sheet(workbook, rows=25)
    deals = build_deals_sheet(workbook, rows=25)
    activities = build_activities_sheet(workbook, rows=25)
    tasks = build_tasks_sheet(workbook, rows=25)

    connect_deals_sheet_to_settings(workbook, deals_result=deals, settings_result=settings)
    connect_activities_sheet_to_settings(workbook, activities_result=activities, settings_result=settings)
    connect_tasks_sheet_to_settings(workbook, tasks_result=tasks, settings_result=settings)
    relationships = connect_activity_task_relationships(
        workbook,
        leads_result=leads,
        customers_result=customers,
        deals_result=deals,
        activities_result=activities,
        tasks_result=tasks,
    )

    workbook.active = workbook.sheetnames.index("Activities")
    target = output / "CRM_Relationships_Integrated_Review.xlsx"
    workbook.save(target)
    print(f"Generated: {target}")
    print(f"Sheets: {workbook.sheetnames}")
    print(f"Dynamic relationship lists: {', '.join(relationships['defined_names'])}")
    print(f"Activity relationship validations: {len(relationships['activity_validation_ranges'])}")
    print(f"Task relationship validations: {len(relationships['task_validation_ranges'])}")
    print("Note: ID dropdowns are workbook selection aids; central validation remains authoritative.")


if __name__ == "__main__":
    main()

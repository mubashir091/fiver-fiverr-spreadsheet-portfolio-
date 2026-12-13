"""Generate a combined Settings + Activities workbook for review."""
from pathlib import Path
import sys

from openpyxl import Workbook

PROJECT_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_ROOT))

from workbook.activities_sheet import build_activities_sheet  # noqa: E402
from workbook.activities_settings_integration import connect_activities_sheet_to_settings  # noqa: E402
from workbook.settings_sheet import build_settings_sheet  # noqa: E402


def main() -> None:
    output = Path("review-output")
    output.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    workbook.remove(workbook.active)
    settings_result = build_settings_sheet(workbook)
    activities_result = build_activities_sheet(workbook, rows=25)
    integration = connect_activities_sheet_to_settings(
        workbook, activities_result=activities_result, settings_result=settings_result
    )
    workbook.active = workbook.sheetnames.index("Activities")
    target = output / "CRM_Activities_Settings_Integrated_Review.xlsx"
    workbook.save(target)
    print(f"Generated: {target}")
    print(f"Sheets: {workbook.sheetnames}")
    print(f"Settings tables: {len(settings_result['tables'])}")
    print(f"Settings-backed dropdown ranges: {len(integration['validation_ranges'])}")
    print(f"Defined names: {', '.join(integration['defined_names'])}")
    print("Note: workbook dropdowns are integrated; central record saving and relationship validation remain unimplemented.")


if __name__ == "__main__":
    main()

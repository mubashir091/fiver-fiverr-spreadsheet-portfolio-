"""Generate a combined Settings + Deals workbook for Excel/PDF review."""
from pathlib import Path
import sys

PROJECT_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_ROOT))

from openpyxl import Workbook  # noqa: E402
from workbook.deals_sheet import build_deals_sheet  # noqa: E402
from workbook.deals_settings_integration import connect_deals_sheet_to_settings  # noqa: E402
from workbook.settings_sheet import build_settings_sheet  # noqa: E402


def main() -> None:
    output = Path("review-output")
    output.mkdir(parents=True, exist_ok=True)

    workbook = Workbook()
    workbook.remove(workbook.active)
    settings = build_settings_sheet(workbook)
    deals = build_deals_sheet(workbook, rows=25)
    integration = connect_deals_sheet_to_settings(
        workbook, deals_result=deals, settings_result=settings,
    )
    workbook.active = workbook.sheetnames.index("Deals & Pipeline")

    target = output / "CRM_Deals_Settings_Integrated_Review.xlsx"
    workbook.save(target)
    print(f"Generated: {target}")
    print(f"Sheets: {workbook.sheetnames}")
    print(f"Settings tables: {len(settings['tables'])}")
    print(f"Deal table: {deals['worksheet'].tables['tblDeals'].ref}")
    print(f"Dynamic dropdowns: {len(integration['defined_names'])}")
    print(f"Formula rows: {integration['formula_rows'][0]}:{integration['formula_rows'][1]}")
    print("Note: workbook formulas are not a substitute for central-service validation or persistence.")


if __name__ == "__main__":
    main()

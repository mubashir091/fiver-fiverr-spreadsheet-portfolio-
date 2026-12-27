"""Generate a standalone Settings workbook for visual review."""
from pathlib import Path
import sys

from openpyxl import Workbook

PROJECT_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_ROOT))

from workbook.settings_sheet import build_settings_sheet  # noqa: E402


def main() -> None:
    output_dir = Path("artifacts")
    output_dir.mkdir(parents=True, exist_ok=True)

    workbook = Workbook()
    default_sheet = workbook["Sheet"]
    workbook.remove(default_sheet)

    result = build_settings_sheet(
        workbook,
        business_settings={
            "business_name": "Northstar Demo CRM",
            "currency_code": "USD",
            "currency_symbol": "$",
            "currency_decimal_places": 2,
            "date_format": "dd-mmm-yyyy",
            "default_report_period": "Current Month",
        },
        workbook_version="0.1.0",
    )
    ws = result["worksheet"]
    ws.print_area = f"A1:H{result['last_row']}"
    ws.sheet_view.zoomScale = 85
    workbook.active = workbook.sheetnames.index("Settings")

    xlsx_path = output_dir / "CRM_Settings_Visual_Review.xlsx"
    workbook.save(xlsx_path)
    print(f"Generated: {xlsx_path}")
    print(f"Sheets: {workbook.sheetnames}")
    print(f"Tables: {len(ws.tables)}")
    print(f"Validations: {len(ws.data_validations.dataValidation)}")
    print(f"Sections: {len(result['sections'])}")
    print(f"Last row: {result['last_row']}")


if __name__ == "__main__":
    main()

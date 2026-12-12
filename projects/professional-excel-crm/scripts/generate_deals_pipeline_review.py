"""Generate a standalone Deals & Pipeline worksheet workbook for visual review."""
from pathlib import Path
import sys

from openpyxl import Workbook

PROJECT_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_ROOT))

from workbook.deals_sheet import build_deals_sheet  # noqa: E402


def main() -> None:
    output = Path("review-output")
    output.mkdir(parents=True, exist_ok=True)

    workbook = Workbook()
    workbook.remove(workbook.active)
    result = build_deals_sheet(workbook, rows=25)
    workbook.active = workbook.sheetnames.index("Deals & Pipeline")

    target = output / "CRM_Deals_Pipeline_Review.xlsx"
    workbook.save(target)
    print(f"Generated: {target}")
    print(f"Sheets: {workbook.sheetnames}")
    print(f"Columns: {result['worksheet'].max_column}")
    print(f"Table: {result['table_name']} ({result['worksheet'].tables[result['table_name']].ref})")
    print(f"Validations: {len(result['worksheet'].data_validations.dataValidation)}")
    print(f"Rows: {result['first_data_row']}:{result['last_data_row']}")
    print("Note: this is a layout/validation review, not a live record-entry or closure workflow.")


if __name__ == "__main__":
    main()

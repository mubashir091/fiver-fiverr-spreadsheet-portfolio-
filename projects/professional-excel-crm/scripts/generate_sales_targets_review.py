"""Generate an actual Sales Targets worksheet review workbook."""
from pathlib import Path
import sys

from openpyxl import Workbook

PROJECT_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_ROOT))

from workbook.sales_targets_sheet import build_sales_targets_sheet  # noqa: E402


def main():
    output = Path("review-output")
    output.mkdir(exist_ok=True)
    workbook = Workbook()
    workbook.remove(workbook.active)
    result = build_sales_targets_sheet(workbook, rows=25)
    workbook.active = workbook.sheetnames.index("Sales Targets")
    target = output / "CRM_Sales_Targets_Review.xlsx"
    workbook.save(target)
    print(f"Generated: {target}")
    print(f"Sheets: {workbook.sheetnames}")
    print(f"Columns: {result['worksheet'].max_column}")
    print(f"Tables: {len(result['worksheet'].tables)}")
    print(f"Validations: {len(result['worksheet'].data_validations.dataValidation)}")
    print(f"Rows: {result['first_data_row']}:{result['last_data_row']}")


if __name__ == "__main__":
    main()

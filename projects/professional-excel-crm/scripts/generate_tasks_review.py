"""Generate the Follow-ups & Tasks worksheet workbook for independent review."""
from pathlib import Path
import sys

from openpyxl import Workbook

PROJECT_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_ROOT))

from workbook.tasks_sheet import build_tasks_sheet  # noqa: E402


def main() -> None:
    output = Path("review-output")
    output.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    workbook.remove(workbook.active)
    result = build_tasks_sheet(workbook, rows=25)
    workbook.active = workbook.sheetnames.index("Follow-ups & Tasks")
    target = output / "CRM_Tasks_Review.xlsx"
    workbook.save(target)
    print(f"Generated: {target}")
    print(f"Sheets: {workbook.sheetnames}")
    print(f"Columns: {len(result['worksheet'][result['header_row']])}")
    print(f"Table: {result['table_name']} ({result['worksheet'].tables[result['table_name']].ref})")
    print(f"Validations: {len(result['worksheet'].data_validations.dataValidation)}")
    print(f"Rows: {result['first_data_row']}:{result['last_data_row']}")
    print("Note: this is a layout/validation review, not a live record-entry workflow.")


if __name__ == "__main__":
    main()

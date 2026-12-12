"""Generate a standalone CRM dashboard visual prototype for review."""
from pathlib import Path
import sys

from openpyxl import load_workbook

PROJECT_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_ROOT))

from workbook.dashboard_prototype import SAMPLE_ROWS, build_dashboard_prototype  # noqa: E402


def main() -> None:
    output_dir = Path("artifacts")
    output_dir.mkdir(parents=True, exist_ok=True)
    workbook = build_dashboard_prototype()
    path = output_dir / "CRM_Dashboard_Visual_Prototype.xlsx"
    workbook.save(path)

    check = load_workbook(path, data_only=False)
    dashboard = check["Dashboard"]
    print(f"Generated: {path}")
    print(f"Sheets: {check.sheetnames}")
    print(f"Charts: {len(dashboard._charts)}")
    print(f"Dashboard filters: {len(dashboard.data_validations.dataValidation)}")
    print(f"Synthetic records: {check['Sample Data'].max_row - 3}")
    print(f"Formula recalculation: {check.calculation.calcMode}")


if __name__ == "__main__":
    main()

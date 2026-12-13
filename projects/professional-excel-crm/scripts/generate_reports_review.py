"""Generate the standalone CRM Reports worksheet review workbook."""
from pathlib import Path

from openpyxl import Workbook

from workbook.reports_sheet import build_reports_sheet

ROOT = Path(__file__).resolve().parents[1]
OUTPUT = ROOT / "review-output" / "CRM_Reports_Review.xlsx"


def main():
    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    workbook.remove(workbook.active)
    build_reports_sheet(workbook)
    workbook.save(OUTPUT)
    print(f"Created {OUTPUT}")


if __name__ == "__main__":
    main()

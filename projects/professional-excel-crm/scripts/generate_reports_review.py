"""Generate the standalone CRM Reports worksheet review workbook."""
from pathlib import Path
import sys

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from workbook.reports_sheet import build_reports_sheet  # noqa: E402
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

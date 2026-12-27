"""Recalculate the combined lead reports in LibreOffice and assert filter behavior."""
from pathlib import Path
import subprocess
import tempfile
from datetime import date
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "review-output" / "CRM_Lead_Reports_Integrated_Review.xlsx"


def main():
    with tempfile.TemporaryDirectory() as temp:
        temp = Path(temp)
        edited = temp / "lead-report-filter-test.xlsx"
        wb = load_workbook(SOURCE)
        ws = wb["Reports"]
        # Report 1: owner/date cohort plus a status-only detail filter.
        ws["A11"] = date(2026, 12, 1)
        ws["D11"] = date(2026, 12, 8)
        ws["G11"] = "Alex"
        ws["J11"] = "Qualified"
        # Report 2: date + owner + source filters all narrow its cohort.
        ws["A35"] = date(2026, 12, 1)
        ws["D35"] = date(2026, 12, 4)
        ws["G35"] = "Website"
        ws["J35"] = "Alex"
        wb.save(edited)

        recalculated_dir = temp / "recalculated"
        recalculated_dir.mkdir()
        subprocess.run(
            ["libreoffice", "--headless", "--convert-to", "xlsx",
             "--outdir", str(recalculated_dir), str(edited)],
            check=True, capture_output=True, text=True,
        )
        recalculated = recalculated_dir / edited.name
        if not recalculated.exists():
            raise AssertionError("LibreOffice did not produce a recalculated workbook.")
        values = load_workbook(recalculated, data_only=True)["Reports"]

        expected = {
            "A15": 4, "C15": 1, "F15": 2, "I15": 0.5, "L15": 0.25,
            "B21": 1, "B19": 0,
            "A39": 2, "C39": 1, "F39": 0, "I39": 0, "L39": 0.5,
            "B43": 2, "C43": 1, "D43": 0, "E43": 0,
        }
        for cell, wanted in expected.items():
            actual = values[cell].value
            if actual is None or abs(float(actual) - wanted) > 1e-9:
                raise AssertionError(f"{cell}: expected {wanted}, got {actual!r}")
        print("Lead report filter verification passed in LibreOffice.")
        print("Checked date/owner filters, source filter, status-only detail filter,")
        print("all-status conversion denominator, qualification rate and source breakdown.")


if __name__ == "__main__":
    main()

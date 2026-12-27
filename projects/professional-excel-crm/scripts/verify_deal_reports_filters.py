"""Recalculate and verify Deals/Won-Lost report filters in LibreOffice."""
from pathlib import Path
import subprocess
import tempfile
from datetime import date
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "review-output" / "CRM_Deals_WonLost_Reports_Integrated_Review.xlsx"

def recalc(source, out):
    out.mkdir()
    subprocess.run(["libreoffice", "--headless", "--convert-to", "xlsx", "--outdir", str(out), str(source)],
                   check=True, capture_output=True, text=True)
    return load_workbook(out / source.name, data_only=True)["Reports"]

def main():
    with tempfile.TemporaryDirectory() as temp:
        temp = Path(temp)
        # Open pipeline: All owners includes unassigned records; custom stage labels resolve by Settings category.
        edited = temp / "deals-pipeline-filter-test.xlsx"
        wb = load_workbook(SOURCE)
        ws = wb["Reports"]
        ws["A11"], ws["D11"], ws["G11"], ws["J11"] = "All", "All", date(2026, 12, 1), date(2026, 12, 31)
        wb.save(edited)
        calc = recalc(edited, temp / "recalc1")
        expected = {"A15": 4, "D15": 6700, "G15": 2170, "J15": 1675,
                    "A19": "D-001", "A20": "D-002", "A21": "D-003", "A25": "D-007"}
        for cell, wanted in expected.items():
            actual = calc[cell].value
            if isinstance(wanted, (int, float)):
                if not isinstance(actual, (int, float)) or abs(float(actual) - wanted) > 1e-8:
                    raise AssertionError(f"{cell}: expected {wanted!r}, got {actual!r}")
            elif actual != wanted:
                raise AssertionError(f"{cell}: expected {wanted!r}, got {actual!r}")

        # Selected stage and owner narrow all open-pipeline KPIs.
        wb2 = load_workbook(SOURCE)
        ws2 = wb2["Reports"]
        ws2["A11"], ws2["D11"], ws2["G11"], ws2["J11"] = "Proposal", "Alex", date(2026, 12, 1), date(2026, 12, 31)
        second = temp / "deals-pipeline-selected-test.xlsx"
        wb2.save(second)
        calc2 = recalc(second, temp / "recalc2")
        expected2 = {"A15": 1, "D15": 3000, "G15": 1500, "J15": 3000, "A21": "D-003"}
        for cell, wanted in expected2.items():
            actual = calc2[cell].value
            if isinstance(wanted, (int, float)):
                if not isinstance(actual, (int, float)) or abs(float(actual) - wanted) > 1e-8:
                    raise AssertionError(f"{cell}: expected {wanted!r}, got {actual!r}")
            elif actual != wanted:
                raise AssertionError(f"{cell}: expected {wanted!r}, got {actual!r}")

        # Won/Lost: Lost Reason narrows losses only, preserving the Won numerator.
        wb3 = load_workbook(SOURCE)
        ws3 = wb3["Reports"]
        ws3["A52"], ws3["D52"], ws3["G52"], ws3["J52"] = date(2026, 12, 6), date(2026, 12, 9), "All", "Other"
        third = temp / "won-lost-filter-test.xlsx"
        wb3.save(third)
        calc3 = recalc(third, temp / "recalc3")
        expected3 = {"A56": 1, "D56": 2, "G56": 1/3, "J56": 5000,
                     "A64": "D-005", "D64": "Closed Won", "A65": "D-006", "D65": "Closed Lost",
                     "A67": "D-008", "D67": "Closed Lost"}
        for cell, wanted in expected3.items():
            actual = calc3[cell].value
            if isinstance(wanted, (int, float)):
                if not isinstance(actual, (int, float)) or abs(float(actual) - wanted) > 1e-8:
                    raise AssertionError(f"{cell}: expected {wanted!r}, got {actual!r}")
            elif actual != wanted:
                raise AssertionError(f"{cell}: expected {wanted!r}, got {actual!r}")

        # Owner Alex excludes unassigned closed outcomes.
        wb4 = load_workbook(SOURCE)
        ws4 = wb4["Reports"]
        ws4["A52"], ws4["D52"], ws4["G52"], ws4["J52"] = date(2026, 12, 6), date(2026, 12, 9), "Alex", "All"
        fourth = temp / "won-lost-owner-test.xlsx"
        wb4.save(fourth)
        calc4 = recalc(fourth, temp / "recalc4")
        expected4 = {"A56": 1, "D56": 0, "G56": 1, "J56": 5000, "A64": "D-005"}
        for cell, wanted in expected4.items():
            actual = calc4[cell].value
            if isinstance(wanted, (int, float)):
                if not isinstance(actual, (int, float)) or abs(float(actual) - wanted) > 1e-8:
                    raise AssertionError(f"{cell}: expected {wanted!r}, got {actual!r}")
            elif actual != wanted:
                raise AssertionError(f"{cell}: expected {wanted!r}, got {actual!r}")
        print("Deals Pipeline and Won/Lost report filters passed in LibreOffice.")

if __name__ == "__main__":
    main()

"""Recalculate and verify Customer Directory filters with LibreOffice."""
from pathlib import Path
import subprocess
import tempfile
from datetime import date
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "review-output" / "CRM_Customer_Directory_Integrated_Review.xlsx"

def recalc(source, out):
    out.mkdir()
    subprocess.run(["libreoffice", "--headless", "--convert-to", "xlsx", "--outdir", str(out), str(source)],
                   check=True, capture_output=True, text=True)
    return load_workbook(out / source.name, data_only=True)["Reports"]

def main():
    with tempfile.TemporaryDirectory() as temp:
        temp = Path(temp)
        edited = temp / "customer-directory-filter-test.xlsx"
        wb = load_workbook(SOURCE)
        ws = wb["Reports"]
        ws["A11"], ws["D11"], ws["G11"], ws["J11"] = "Business", "Active", "Alex", date(2026, 12, 1)
        wb.save(edited)
        calculated = recalc(edited, temp / "recalculated")
        expected = {"A15": 1, "D15": 1, "G15": 0, "J15": 1,
                    "A19": "C-001", "B19": "Northwind Ltd", "C19": "Business",
                    "D19": "ava@example.test", "G19": "Active", "H19": "Alex"}
        for cell, wanted in expected.items():
            actual = calculated[cell].value
            if actual != wanted:
                raise AssertionError(f"{cell}: expected {wanted!r}, got {actual!r}")

        wb2 = load_workbook(SOURCE)
        ws2 = wb2["Reports"]
        ws2["A11"], ws2["D11"], ws2["G11"], ws2["J11"] = "All", "All", "Alex", date(2026, 12, 2)
        second = temp / "customer-directory-owner-test.xlsx"
        wb2.save(second)
        calculated2 = recalc(second, temp / "recalculated2")
        expected2 = {"A15": 2, "D15": 0, "G15": 2, "J15": 2, "A20": "C-002", "A24": "C-006"}
        for cell, wanted in expected2.items():
            actual = calculated2[cell].value
            if actual != wanted:
                raise AssertionError(f"{cell}: expected {wanted!r}, got {actual!r}")
        print("Customer Directory KPI and detail filters passed in LibreOffice.")

if __name__ == "__main__":
    main()

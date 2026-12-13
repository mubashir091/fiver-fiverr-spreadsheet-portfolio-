"""Recalculate and verify Activities/Tasks report filters with LibreOffice."""
from pathlib import Path
import subprocess
import tempfile
from datetime import date, timedelta
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "review-output" / "CRM_Activities_Tasks_Reports_Integrated_Review.xlsx"

def recalc(source, out):
    out.mkdir()
    subprocess.run(["libreoffice", "--headless", "--convert-to", "xlsx", "--outdir", str(out), str(source)],
                   check=True, capture_output=True, text=True)
    return load_workbook(out / source.name, data_only=True)["Reports"]

def check(actual, wanted, cell):
    if isinstance(wanted, (int, float)):
        if not isinstance(actual, (int, float)) or abs(float(actual)-wanted) > 1e-8:
            raise AssertionError(f"{cell}: expected {wanted!r}, got {actual!r}")
    elif actual != wanted:
        raise AssertionError(f"{cell}: expected {wanted!r}, got {actual!r}")

def main():
    today = date.today()
    with tempfile.TemporaryDirectory() as temp:
        temp = Path(temp)
        # Activity date range includes five Completed interactions; Planned and Cancelled are excluded.
        wb = load_workbook(SOURCE)
        ws = wb["Reports"]
        ws["A11"], ws["D11"], ws["G11"], ws["J11"] = today-timedelta(days=2), today, "All", "All"
        path = temp / "activities-filter-test.xlsx"
        wb.save(path)
        calc = recalc(path, temp / "activity-recalc")
        for cell, wanted in {"A15":5, "D15":1, "G15":2, "J15":1,
                             "A19":"A-001", "A20":"A-002", "A21":"A-003",
                             "A24":"A-006", "A25":"A-007"}.items():
            check(calc[cell].value, wanted, cell)

        # Custom Settings display label and Owner filter still identify the semantic Call type.
        wb2 = load_workbook(SOURCE)
        ws2 = wb2["Reports"]
        ws2["A11"], ws2["D11"], ws2["G11"], ws2["J11"] = "", "", "Phone Call", "Alex"
        path2 = temp / "activities-owner-type-test.xlsx"
        wb2.save(path2)
        calc2 = recalc(path2, temp / "activity-recalc2")
        for cell, wanted in {"A15":1, "D15":1, "G15":0, "J15":0, "A19":"A-001"}.items():
            check(calc2[cell].value, wanted, cell)

        # No date filters: open tasks without a Due Date remain counted.
        wb3 = load_workbook(SOURCE)
        ws3 = wb3["Reports"]
        ws3["A52"], ws3["D52"], ws3["G52"], ws3["J52"] = "", "", "All", "All"
        path3 = temp / "tasks-no-date-filter-test.xlsx"
        wb3.save(path3)
        calc3 = recalc(path3, temp / "task-recalc")
        for cell, wanted in {"A56":5, "D56":1, "G56":2, "J56":2,
                             "A60":"T-001", "A63":"T-004", "E63":None}.items():
            check(calc3[cell].value, wanted, cell)

        # Owner + custom status filter; unassigned tasks are excluded, but no-due-date task remains.
        wb4 = load_workbook(SOURCE)
        ws4 = wb4["Reports"]
        ws4["A52"], ws4["D52"], ws4["G52"], ws4["J52"] = "", "", "Alex", "Not Started"
        path4 = temp / "tasks-owner-status-test.xlsx"
        wb4.save(path4)
        calc4 = recalc(path4, temp / "task-recalc2")
        for cell, wanted in {"A56":2, "D56":1, "G56":0, "J56":0,
                             "A60":"T-001", "A63":"T-004"}.items():
            check(calc4[cell].value, wanted, cell)

        # A date range excludes no-due-date tasks and keeps due-today/overdue calculations consistent.
        wb5 = load_workbook(SOURCE)
        ws5 = wb5["Reports"]
        ws5["A52"], ws5["D52"], ws5["G52"], ws5["J52"] = today-timedelta(days=1), today, "All", "All"
        path5 = temp / "tasks-date-range-test.xlsx"
        wb5.save(path5)
        calc5 = recalc(path5, temp / "task-recalc3")
        for cell, wanted in {"A56":3, "D56":1, "G56":2, "J56":2, "A67":"T-008"}.items():
            check(calc5[cell].value, wanted, cell)
        print("Activities and Tasks report filters passed in LibreOffice.")


if __name__ == "__main__":
    main()

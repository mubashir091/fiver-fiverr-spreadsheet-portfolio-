"""Post-generation integrity checks for selected portfolio projects."""
import argparse
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]


def require_file(path):
    if not path.is_file() or path.stat().st_size == 0:
        raise AssertionError(f"Missing or empty output: {path.relative_to(ROOT)}")


def check_xlsx(path, required_sheets=(), require_chart=False):
    require_file(path)
    workbook = load_workbook(path, read_only=False, data_only=False)
    try:
        missing = [name for name in required_sheets if name not in workbook.sheetnames]
        if missing:
            raise AssertionError(f"{path.name}: missing sheets {missing}")
        if require_chart:
            charts = sum(len(sheet._charts) for sheet in workbook.worksheets)
            if charts == 0:
                raise AssertionError(f"{path.name}: expected at least one embedded chart")
    finally:
        workbook.close()


def check_pdf(path):
    require_file(path)
    with path.open("rb") as file:
        if file.read(5) != b"%PDF-":
            raise AssertionError(f"Invalid PDF signature: {path.relative_to(ROOT)}")


def validate(project):
    if project == "customer-database-cleaning":
        workbook_path = ROOT / "output/Excel/customer_database_cleaned.xlsx"
        check_xlsx(workbook_path,
                   ("Raw Data", "Cleaned Data", "Validation Report", "Summary"))
        workbook = load_workbook(workbook_path, data_only=False)
        try:
            report = workbook["Validation Report"]
            if report.page_setup.orientation != "landscape":
                raise AssertionError("Validation Report must print in landscape.")
            if report.print_title_rows != "$1:$1":
                raise AssertionError("Validation Report must repeat its header row.")
            if report.max_row > 1 and not report["F2"].alignment.wrap_text:
                raise AssertionError("Validation issue messages must wrap instead of clipping.")
            for sheet_name in ("Raw Data", "Cleaned Data"):
                if workbook[sheet_name].page_setup.orientation != "landscape":
                    raise AssertionError(f"{sheet_name} must print in landscape.")
            if len(workbook["Cleaned Data"].tables) != 1 or len(workbook["Raw Data"].tables) != 1:
                raise AssertionError("Raw and cleaned records must remain structured Excel tables.")
            summary = workbook["Summary"]
            if summary.print_area != "'Summary'!$A$1:$B$15":
                raise AssertionError("Summary must print the complete A1:B15 report area.")
            if summary.page_setup.orientation != "portrait":
                raise AssertionError("Summary must use portrait print orientation.")
            if summary.page_setup.fitToWidth != 1 or summary.page_setup.fitToHeight != 1:
                raise AssertionError("Summary must fit on one page.")
        finally:
            workbook.close()
        require_file(ROOT / "output/Excel/customer_database_validation.csv")
        check_pdf(ROOT / "output/PDF/customer_database_report.pdf")
        check_pdf(ROOT / "output/PDF/customer_database_portfolio_showcase.pdf")
    elif project == "ecommerce-data-management":
        workbook_path = ROOT / "projects/ecommerce-data-management/output/ecommerce_inventory_dashboard.xlsx"
        check_xlsx(workbook_path,
                   ("Dashboard", "Product Catalogue", "Inventory Tracker", "Instructions"),
                   require_chart=True)
        workbook = load_workbook(workbook_path, data_only=False)
        try:
            dashboard = workbook["Dashboard"]
            if dashboard.print_area != "'Dashboard'!$A$1:$H$33":
                raise AssertionError("Dashboard print area must include the full dashboard and chart.")
            if dashboard.page_setup.orientation != "landscape" or dashboard.page_setup.fitToWidth != 1 or dashboard.page_setup.fitToHeight != 1:
                raise AssertionError("Dashboard must fit on one landscape A4 page.")
            for sheet_name in ("Product Catalogue", "Inventory Tracker"):
                sheet = workbook[sheet_name]
                if sheet.page_setup.orientation != "landscape" or sheet.page_setup.fitToWidth != 1:
                    raise AssertionError(f"{sheet_name} must fit to one page wide in landscape.")
                if sheet.print_title_rows != "$1:$4":
                    raise AssertionError(f"{sheet_name} must repeat title and column headings.")
            guide = workbook["Instructions"]
            if guide.print_area != "'Instructions'!$A$1:$B$11" or guide.page_setup.fitToHeight != 1:
                raise AssertionError("Instructions must print on one page using columns A:B.")
        finally:
            workbook.close()
        check_pdf(ROOT / "projects/ecommerce-data-management/output/ecommerce_inventory_dashboard.pdf")
    elif project == "sales-performance-dashboard":
        check_xlsx(ROOT / "projects/sales-performance-dashboard/sales_performance_dashboard.xlsx",
                   ("Dashboard", "Sales Data"), require_chart=True)
        check_pdf(ROOT / "projects/sales-performance-dashboard/sales_performance_dashboard.pdf")
        check_pdf(ROOT / "projects/sales-performance-dashboard/output/sales_performance_dashboard_v2.pdf")
        check_xlsx(ROOT / "projects/sales-performance-dashboard/output/sales_performance_dashboard_v2.xlsx",
                   ("Dashboard", "Sales Data"), require_chart=True)
    elif project == "business-finance-manager":
        # Detailed finance-specific checks are run by validate_workbook.py.
        check_xlsx(ROOT / "projects/business-finance-manager/output/business_finance_manager.xlsx",
                   ("Dashboard", "Settings"))
        check_pdf(ROOT / "projects/business-finance-manager/output/business_finance_report.pdf")
    else:
        raise ValueError(f"Unknown project: {project}")
    print(f"PASS: {project} outputs are present and readable.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--project", required=True, choices=[
        "customer-database-cleaning", "ecommerce-data-management",
        "sales-performance-dashboard", "business-finance-manager"
    ])
    validate(parser.parse_args().project)

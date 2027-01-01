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
        check_xlsx(ROOT / "output/Excel/customer_database_cleaned.xlsx",
                   ("Raw Data", "Cleaned Data", "Validation Report", "Summary"))
        require_file(ROOT / "output/Excel/customer_database_validation.csv")
        check_pdf(ROOT / "output/PDF/customer_database_report.pdf")
        check_pdf(ROOT / "output/PDF/customer_database_portfolio_showcase.pdf")
    elif project == "ecommerce-data-management":
        check_xlsx(ROOT / "projects/ecommerce-data-management/output/ecommerce_inventory_dashboard.xlsx",
                   ("Dashboard", "Product Catalogue", "Inventory Tracker", "Instructions"),
                   require_chart=True)
        check_pdf(ROOT / "projects/ecommerce-data-management/output/ecommerce_inventory_dashboard.pdf")
    elif project == "sales-performance-dashboard":
        check_xlsx(ROOT / "projects/sales-performance-dashboard/sales_performance_dashboard.xlsx",
                   ("Dashboard", "Sales Data"), require_chart=True)
        check_pdf(ROOT / "projects/sales-performance-dashboard/sales_performance_dashboard.pdf")
        check_xlsx(ROOT / "projects/sales-performance-dashboard/output/sales_performance_dashboard_v2.xlsx",
                   ("Dashboard", "Sales Data"), require_chart=True)
        check_pdf(ROOT / "projects/sales-performance-dashboard/output/sales_performance_dashboard_v2.pdf")
    elif project == "business-finance-manager":
        # Detailed finance-specific checks are run by validate_workbook.py.
        check_xlsx(ROOT / "projects/business-finance-manager/output/business_finance_manager.xlsx",
                   ("Dashboard", "Settings", "Reconciliation"))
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

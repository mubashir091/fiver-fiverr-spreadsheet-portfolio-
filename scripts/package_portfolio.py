"""Package all four generated projects and their source files into one ZIP."""
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

ROOT = Path(__file__).resolve().parents[1]
OUTPUT = ROOT / "output" / "complete_portfolio.zip"

FILES = [
    "README.md", "PORTFOLIO.md", "requirements.txt",
    ".github/workflows/generate-files.yml",
    "scripts/validate_portfolio.py", "scripts/package_portfolio.py",
    "template/excel_template.py", "template/generate_project.py",
    "template/pdf_template.py", "template/portfolio_showcase.py",
    "template/project_config.json",
    "projects/customer-database-cleaning/README.md",
    "projects/customer-database-cleaning/generate.py",
    "projects/customer-database-cleaning/test_cleaning.py",
    "projects/customer-database-cleaning/sample_data/customers.csv",
    "output/Excel/customer_database_cleaned.xlsx",
    "output/Excel/customer_database_validation.csv",
    "output/PDF/customer_database_report.pdf",
    "output/PDF/customer_database_portfolio_showcase.pdf",
    "projects/ecommerce-data-management/README.md",
    "projects/ecommerce-data-management/create_workbook.py",
    "projects/ecommerce-data-management/test_workbook.py",
    "projects/ecommerce-data-management/requirements.txt",
    "projects/ecommerce-data-management/sample_data/products.csv",
    "projects/ecommerce-data-management/output/ecommerce_inventory_dashboard.xlsx",
    "projects/sales-performance-dashboard/README.md",
    "projects/sales-performance-dashboard/generate.py",
    "projects/sales-performance-dashboard/generate_v2.py",
    "projects/sales-performance-dashboard/sales_logic.py",
    "projects/sales-performance-dashboard/test_sales.py",
    "projects/sales-performance-dashboard/sample_data/sales.csv",
    "projects/sales-performance-dashboard/sales_performance_dashboard.xlsx",
    "projects/sales-performance-dashboard/sales_performance_dashboard.pdf",
    "projects/sales-performance-dashboard/output/sales_performance_dashboard_v2.xlsx",
    "projects/business-finance-manager/README.md",
    "projects/business-finance-manager/generate.py",
    "projects/business-finance-manager/finance_logic.py",
    "projects/business-finance-manager/export_report.py",
    "projects/business-finance-manager/test_finance_logic.py",
    "projects/business-finance-manager/validate_workbook.py",
    "projects/business-finance-manager/output/business_finance_manager.xlsx",
    "projects/business-finance-manager/output/business_finance_report.pdf",
]

def main():
    missing = [name for name in FILES if not (ROOT / name).is_file()]
    if missing:
        raise FileNotFoundError(
            "Cannot package complete portfolio; missing files: " + ", ".join(missing)
        )

    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(OUTPUT, "w", compression=ZIP_DEFLATED) as archive:
        for name in FILES:
            archive.write(ROOT / name, arcname=name)

    with ZipFile(OUTPUT) as archive:
        bad_member = archive.testzip()
        if bad_member:
            raise AssertionError(f"Corrupt ZIP member: {bad_member}")
        if len(archive.namelist()) != len(FILES):
            raise AssertionError("Complete portfolio ZIP member count does not match the manifest.")

    print(f"Created and verified {OUTPUT} ({len(FILES)} files).")


if __name__ == "__main__":
    main()

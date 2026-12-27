"""Package all five generated projects and their source files into one ZIP."""
from pathlib import Path
import shutil

ROOT = Path(__file__).resolve().parents[1]
OUTPUT_DIR = ROOT / "output" / "complete_portfolio"

FILES = [
    "README.md", "PORTFOLIO.md", "requirements.txt",
    ".github/workflows/generate-files.yml",
    ".github/workflows/build-crm-workbook.yml",
    ".github/workflows/test-crm-foundation.yml",
    "scripts/validate_portfolio.py", "scripts/recalculate_xlsx.py",
    "scripts/package_portfolio.py",
    "template/excel_template.py", "template/generate_project.py",
    "template/pdf_template.py", "template/portfolio_showcase.py",
    "template/project_config.json",
    "template/design_system.py",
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
    "projects/business-finance-manager/apply_input_safeguards.py",
    "projects/business-finance-manager/finance_logic.py",
    "projects/business-finance-manager/export_report.py",
    "projects/business-finance-manager/test_finance_logic.py",
    "projects/business-finance-manager/validate_workbook.py",
    "projects/business-finance-manager/validate_formulas.py",
    "projects/business-finance-manager/output/business_finance_manager.xlsx",
    "projects/business-finance-manager/output/business_finance_report.pdf",
 ]

# Include the complete CRM source, tests, documentation and the workbook generated
# earlier in this workflow. Dynamic discovery prevents future CRM modules from
# silently being omitted from the combined package.\nCRM_DIR = ROOT / "projects" / "professional-excel-crm"\nCRM_FILES = sorted(
    str(path.relative_to(ROOT))
    for path in CRM_DIR.rglob("*")
    if path.is_file() and "__pycache__" not in path.parts and path.suffix != ".pyc"
)\nFILES.extend(CRM_FILES)\n\ndef main():
    missing = [name for name in FILES if not (ROOT / name).is_file()]
    if missing:
        raise FileNotFoundError(
            "Cannot package complete portfolio; missing files: " + ", ".join(missing)
        )

    if OUTPUT_DIR.exists():
        shutil.rmtree(OUTPUT_DIR)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    for name in FILES:
        destination = OUTPUT_DIR / name
        destination.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(ROOT / name, destination)

    copied = [path for path in OUTPUT_DIR.rglob("*") if path.is_file()]
    if len(copied) != len(FILES):
        raise AssertionError("Complete portfolio copy count does not match the manifest.")

    print(
        f"Prepared {OUTPUT_DIR} with {len(copied)} files; "
        "GitHub Actions uploads this folder as the combined ZIP artifact."
    )


if __name__ == "__main__":
    main()

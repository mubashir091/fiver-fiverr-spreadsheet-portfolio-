
import csv
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter


BASE_DIR = Path(__file__).resolve().parent
CSV_FILE = BASE_DIR / "sample_data" / "products.csv"
OUTPUT_DIR = BASE_DIR / "output"
OUTPUT_FILE = OUTPUT_DIR / "ecommerce_inventory_dashboard.xlsx"


def load_products():
    with open(CSV_FILE, "r", newline="", encoding="utf-8") as file:
        return list(csv.DictReader(file))


def style_header(sheet, row=1):
    for cell in sheet[row]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="17365D")
        cell.alignment = Alignment(horizontal="center")


def auto_width(sheet):
    for column in sheet.columns:
        max_length = max(
            len(str(cell.value or "")) for cell in column
        )
        letter = get_column_letter(column[0].column)
        sheet.column_dimensions[letter].width = min(max_length + 4, 35)


def build_workbook():
    products = load_products()
    OUTPUT_DIR.mkdir(exist_ok=True)

    workbook = Workbook()

    # Sheet 1: Product Catalogue
    catalogue = workbook.active
    catalogue.title = "Product Catalogue"

    headers = [
        "SKU", "Product Name", "Category", "Unit Price",
        "Units in Stock", "Reorder Level", "Supplier"
    ]
    catalogue.append(headers)

    for product in products:
        catalogue.append([
            product["SKU"],
            product["Product Name"],
            product["Category"],
            float(product["Unit Price"]),
            int(product["Units in Stock"]),
            int(product["Reorder Level"]),
            product["Supplier"]
        ])

    style_header(catalogue)

    for row in range(2, catalogue.max_row + 1):
        catalogue.cell(row, 4).number_format = '$#,##0.00'

    catalogue.freeze_panes = "A2"
    catalogue.auto_filter.ref = catalogue.dimensions
    auto_width(catalogue)

    # Sheet 2: Inventory Tracker
    inventory = workbook.create_sheet("Inventory Tracker")
    inventory.append([
        "SKU", "Product Name", "Stock Available",
        "Reorder Level", "Stock Status"
    ])

    for row in range(2, catalogue.max_row + 1):
        inventory.append([
            f"='Product Catalogue'!A{row}",
            f"='Product Catalogue'!B{row}",
            f"='Product Catalogue'!E{row}",
            f"='Product Catalogue'!F{row}",
            f'=IF(C{row}<=D{row},"REORDER","IN STOCK")'
        ])

    style_header(inventory)
    inventory.freeze_panes = "A2"
    inventory.auto_filter.ref = inventory.dimensions

    red_fill = PatternFill("solid", fgColor="F4CCCC")
    inventory.conditional_formatting.add(
        f"E2:E{inventory.max_row}",
        FormulaRule(formula=['E2="REORDER"'], fill=red_fill)
    )
    auto_width(inventory)

    # Sheet 3: Dashboard
    dashboard = workbook.create_sheet("Dashboard")
    dashboard["A1"] = "E-COMMERCE INVENTORY DASHBOARD"
    dashboard["A1"].font = Font(
        bold=True, size=16, color="FFFFFF"
    )
    dashboard["A1"].fill = PatternFill(
        "solid", fgColor="17365D"
    )
    dashboard.merge_cells("A1:B1")

    dashboard["A3"] = "Metric"
    dashboard["B3"] = "Value"

    dashboard["A4"] = "Total Products"
    dashboard["B4"] = "=COUNTA('Product Catalogue'!A2:A1000)"

    dashboard["A5"] = "Total Units in Stock"
    dashboard["B5"] = "=SUM('Product Catalogue'!E2:E1000)"

    dashboard["A6"] = "Products to Reorder"
    dashboard["B6"] = '=COUNTIF(\'Inventory Tracker\'!E2:E1000,"REORDER")'

    dashboard["A7"] = "Total Inventory Value"
    dashboard["B7"] = "=SUMPRODUCT('Product Catalogue'!D2:D1000,'Product Catalogue'!E2:E1000)"
    dashboard["B7"].number_format = '$#,##0.00'

    style_header(dashboard, 3)

    # Category summary
    dashboard["D3"] = "Category"
    dashboard["E3"] = "Product Count"

    categories = sorted({
        product["Category"] for product in products
    })

    for index, category in enumerate(categories, start=4):
        dashboard.cell(index, 4, category)
        dashboard.cell(
            index, 5,
            f'=COUNTIF(\'Product Catalogue\'!C2:C1000,D{index})'
        )

    style_header(dashboard, 3)

    chart = BarChart()
    chart.title = "Products by Category"
    chart.y_axis.title = "Number of Products"
    chart.x_axis.title = "Category"

    data = Reference(
        dashboard,
        min_col=5,
        min_row=3,
        max_row=3 + len(categories)
    )
    labels = Reference(
        dashboard,
        min_col=4,
        min_row=4,
        max_row=3 + len(categories)
    )

    chart.add_data(data, titles_from_data=True)
    chart.set_categories(labels)
    chart.height = 8
    chart.width = 15
    dashboard.add_chart(chart, "D11")

    dashboard.column_dimensions["A"].width = 28
    dashboard.column_dimensions["B"].width = 20
    dashboard.column_dimensions["D"].width = 24
    dashboard.column_dimensions["E"].width = 18

    # General formatting
    for sheet in workbook.worksheets:
        sheet.sheet_view.showGridLines = False

    workbook.save(OUTPUT_FILE)
    print(f"Workbook created successfully: {OUTPUT_FILE}")


if __name__ == "__main__":
    build_workbook()


import csv
from pathlib import Path
from copy import copy

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter


# =========================================================
# FILE PATHS
# =========================================================

BASE_DIR = Path(__file__).resolve().parent
CSV_FILE = BASE_DIR / "sample_data" / "products.csv"
OUTPUT_DIR = BASE_DIR / "output"
OUTPUT_FILE = OUTPUT_DIR / "ecommerce_inventory_dashboard.xlsx"


# =========================================================
# DESIGN COLORS
# =========================================================

NAVY = "17365D"
BLUE = "4472C4"
LIGHT_BLUE = "D9EAF7"
PALE_BLUE = "EAF2F8"
WHITE = "FFFFFF"
DARK = "263238"
GREY = "E7E6E6"
GREEN = "E2F0D9"
RED = "FCE4D6"
ORANGE = "FCE4D6"


# =========================================================
# LOAD AND VALIDATE DATA
# =========================================================

def load_products():

    if not CSV_FILE.exists():
        raise FileNotFoundError(
            f"CSV file not found: {CSV_FILE}"
        )

    with open(
        CSV_FILE,
        "r",
        newline="",
        encoding="utf-8-sig"
    ) as file:

        reader = csv.DictReader(file)

        if not reader.fieldnames:
            raise ValueError("The CSV file has no header row.")

        reader.fieldnames = [
            name.strip() if name else ""
            for name in reader.fieldnames
        ]

        required_columns = [
            "SKU",
            "Product Name",
            "Category",
            "Unit Price",
            "Units in Stock",
            "Reorder Level",
            "Supplier"
        ]

        missing = [
            column for column in required_columns
            if column not in reader.fieldnames
        ]

        if missing:
            raise ValueError(
                f"Missing CSV columns: {', '.join(missing)}"
            )

        products = []

        for line_number, row in enumerate(reader, start=2):

            if not row or not row.get("SKU"):
                continue

            try:
                product = {
                    "SKU": row["SKU"].strip(),
                    "Product Name": row["Product Name"].strip(),
                    "Category": row["Category"].strip(),
                    "Unit Price": float(row["Unit Price"]),
                    "Units in Stock": int(row["Units in Stock"]),
                    "Reorder Level": int(row["Reorder Level"]),
                    "Supplier": row["Supplier"].strip()
                }

            except (ValueError, TypeError, AttributeError) as error:
                raise ValueError(
                    f"Invalid data on CSV line {line_number}: {error}"
                )

            if not product["SKU"] or not product["Product Name"]:
                raise ValueError(
                    f"Missing SKU or product name on CSV line {line_number}"
                )

            if product["Unit Price"] < 0:
                raise ValueError(
                    f"Negative price on CSV line {line_number}"
                )

            if product["Units in Stock"] < 0:
                raise ValueError(
                    f"Negative stock on CSV line {line_number}"
                )

            if product["Reorder Level"] < 0:
                raise ValueError(
                    f"Negative reorder level on CSV line {line_number}"
                )

            products.append(product)

    if not products:
        raise ValueError("No valid products were found in the CSV.")

    return products


# =========================================================
# FORMATTING HELPERS
# =========================================================

def style_header(sheet, row=1):

    for cell in sheet[row]:

        cell.font = Font(
            name="Aptos",
            bold=True,
            color=WHITE,
            size=10
        )

        cell.fill = PatternFill(
            "solid",
            fgColor=NAVY
        )

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True
        )

    sheet.row_dimensions[row].height = 28


def style_title(sheet, cell_reference, font_size=18):

    cell = sheet[cell_reference]

    cell.font = Font(
        name="Aptos Display",
        bold=True,
        size=font_size,
        color=WHITE
    )

    cell.fill = PatternFill(
        "solid",
        fgColor=NAVY
    )

    cell.alignment = Alignment(
        horizontal="center",
        vertical="center"
    )


def add_table(sheet, name, reference):

    table = Table(
        displayName=name,
        ref=reference
    )

    style = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False
    )

    table.tableStyleInfo = style
    sheet.add_table(table)


def prepare_sheet(sheet):

    sheet.sheet_view.showGridLines = False
    sheet.sheet_view.zoomScale = 90
    sheet.freeze_panes = "A2"

    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.page_setup.orientation = "landscape"


def add_base_font(sheet):

    for row in sheet.iter_rows():

        for cell in row:

            if cell.value is not None:
                cell.font = Font(
                    name="Aptos",
                    size=10,
                    color=DARK
                )


# =========================================================
# MAIN WORKBOOK
# =========================================================

def build_workbook():

    products = load_products()

    OUTPUT_DIR.mkdir(
        parents=True,
        exist_ok=True
    )

    workbook = Workbook()

    # -----------------------------------------------------
    # SHEET 1: PRODUCT CATALOGUE
    # -----------------------------------------------------

    catalogue = workbook.active
    catalogue.title = "Product Catalogue"

    catalogue_headers = [
        "SKU",
        "Product Name",
        "Category",
        "Unit Price",
        "Units in Stock",
        "Reorder Level",
        "Supplier"
    ]

    catalogue.append(catalogue_headers)

    for product in products:

        catalogue.append([
            product["SKU"],
            product["Product Name"],
            product["Category"],
            product["Unit Price"],
            product["Units in Stock"],
            product["Reorder Level"],
            product["Supplier"]
        ])

    last_row = catalogue.max_row

    add_base_font(catalogue)
    style_header(catalogue)
    prepare_sheet(catalogue)

    for row in range(2, last_row + 1):

        catalogue.cell(row, 4).number_format = '$#,##0.00'
        catalogue.cell(row, 5).number_format = '#,##0'
        catalogue.cell(row, 6).number_format = '#,##0'

    add_table(
        catalogue,
        "ProductCatalogue",
        f"A1:G{last_row}"
    )

    # Data validation for future product entries
    price_validation = DataValidation(
        type="decimal",
        operator="greaterThanOrEqual",
        formula1="0",
        allow_blank=True
    )

    stock_validation = DataValidation(
        type="whole",
        operator="greaterThanOrEqual",
        formula1="0",
        allow_blank=True
    )

    catalogue.add_data_validation(price_validation)
    catalogue.add_data_validation(stock_validation)

    price_validation.add("D2:D1000")
    stock_validation.add("E2:F1000")

    catalogue.column_dimensions["A"].width = 16
    catalogue.column_dimensions["B"].width = 28
    catalogue.column_dimensions["C"].width = 20
    catalogue.column_dimensions["D"].width = 16
    catalogue.column_dimensions["E"].width = 18
    catalogue.column_dimensions["F"].width = 17
    catalogue.column_dimensions["G"].width = 24

    # -----------------------------------------------------
    # SHEET 2: INVENTORY TRACKER
    # -----------------------------------------------------

    inventory = workbook.create_sheet(
        "Inventory Tracker"
    )

    inventory.append([
        "SKU",
        "Product Name",
        "Stock Available",
        "Reorder Level",
        "Stock Status",
        "Suggested Order"
    ])

    for row in range(2, last_row + 1):

        inventory.append([
            f"='Product Catalogue'!A{row}",
            f"='Product Catalogue'!B{row}",
            f"='Product Catalogue'!E{row}",
            f"='Product Catalogue'!F{row}",
            f'=IF(C{row}<=D{row},"REORDER","IN STOCK")',
            f'=IF(C{row}<=D{row},D{row}*2-C{row},0)'
        ])

    inventory_last_row = inventory.max_row

    add_base_font(inventory)
    style_header(inventory)
    prepare_sheet(inventory)

    add_table(
        inventory,
        "InventoryTracker",
        f"A1:F{inventory_last_row}"
    )

    red_fill = PatternFill(
        "solid",
        fgColor=RED
    )

    green_fill = PatternFill(
        "solid",
        fgColor=GREEN
    )

    # Static fills for reliable initial display in WPS Office.
    # These are based on the current CSV data.

    for row, product in enumerate(products, start=2):

        if product["Units in Stock"] <= product["Reorder Level"]:

            inventory.cell(row, 5).fill = red_fill
            inventory.cell(row, 3).fill = red_fill

        else:

            inventory.cell(row, 5).fill = green_fill

    # Dynamic conditional formatting for future changes.
    # Excel-compatible formula rules are retained.

    inventory.conditional_formatting.add(
        f"A2:F{inventory_last_row}",
        FormulaRule(
            formula=["$C2<=$D2"],
            fill=red_fill
        )
    )

    inventory.conditional_formatting.add(
        f"A2:F{inventory_last_row}",
        FormulaRule(
            formula=["$C2>$D2"],
            fill=green_fill
        )
    )

    inventory.column_dimensions["A"].width = 18
    inventory.column_dimensions["B"].width = 28
    inventory.column_dimensions["C"].width = 20
    inventory.column_dimensions["D"].width = 18
    inventory.column_dimensions["E"].width = 18
    inventory.column_dimensions["F"].width = 20

    # -----------------------------------------------------
    # SHEET 3: DASHBOARD
    # -----------------------------------------------------

    dashboard = workbook.create_sheet("Dashboard")

    dashboard.sheet_view.showGridLines = False
    dashboard.sheet_view.zoomScale = 90

    dashboard.merge_cells("A1:E1")
    dashboard["A1"] = "E-COMMERCE INVENTORY DASHBOARD"

    style_title(dashboard, "A1", 18)
    dashboard.row_dimensions[1].height = 42

    dashboard["A3"] = "KEY BUSINESS METRICS"
    dashboard.merge_cells("A3:B3")

    dashboard["A3"].font = Font(
        bold=True,
        size=12,
        color=WHITE
    )

    dashboard["A3"].fill = PatternFill(
        "solid",
        fgColor=BLUE
    )

    dashboard["A4"] = "Total Products"
    dashboard["B4"] = (
        f"=COUNTA('Product Catalogue'!A2:A{last_row})"
    )

    dashboard["A5"] = "Total Units in Stock"
    dashboard["B5"] = (
        f"=SUM('Product Catalogue'!E2:E{last_row})"
    )

    dashboard["A6"] = "Products to Reorder"
    dashboard["B6"] = (
        f'=COUNTIF(\'Inventory Tracker\'!E2:E{inventory_last_row},"REORDER")'
    )

    dashboard["A7"] = "Total Inventory Value"
    dashboard["B7"] = (
        f"=SUMPRODUCT('Product Catalogue'!D2:D{last_row},"
        f"'Product Catalogue'!E2:E{last_row})"
    )

    for row in range(4, 8):

        dashboard[f"A{row}"].font = Font(
            bold=True,
            color=DARK
        )

        dashboard[f"A{row}"].fill = PatternFill(
            "solid",
            fgColor=LIGHT_BLUE
        )

        dashboard[f"B{row}"].font = Font(
            bold=True,
            color=NAVY,
            size=12
        )

        dashboard[f"B{row}"].fill = PatternFill(
            "solid",
            fgColor=PALE_BLUE
        )

        dashboard[f"A{row}"].alignment = Alignment(
            vertical="center"
        )

        dashboard[f"B{row}"].alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

        dashboard.row_dimensions[row].height = 26

    dashboard["B7"].number_format = '$#,##0.00'

    # Category summary

    dashboard["D3"] = "CATEGORY"
    dashboard["E3"] = "PRODUCT COUNT"

    categories = sorted({
        product["Category"]
        for product in products
    })

    for index, category in enumerate(categories, start=4):

        dashboard.cell(index, 4, category)

        dashboard.cell(
            index,
            5,
            f'=COUNTIF(\'Product Catalogue\'!C2:C{last_row},D{index})'
        )

    style_header(dashboard, 3)

    # Category chart

    chart = BarChart()

    chart.type = "col"
    chart.style = 10
    chart.title = "Products by Category"
    chart.y_axis.title = "Number of Products"
    chart.x_axis.title = "Category"

    chart_data = Reference(
        dashboard,
        min_col=5,
        min_row=3,
        max_row=3 + len(categories)
    )

    chart_labels = Reference(
        dashboard,
        min_col=4,
        min_row=4,
        max_row=3 + len(categories)
    )

    chart.add_data(
        chart_data,
        titles_from_data=True
    )

    chart.set_categories(chart_labels)

    chart.height = 8
    chart.width = 15

    dashboard.add_chart(
        chart,
        "D11"
    )

    dashboard.column_dimensions["A"].width = 29
    dashboard.column_dimensions["B"].width = 22
    dashboard.column_dimensions["C"].width = 4
    dashboard.column_dimensions["D"].width = 24
    dashboard.column_dimensions["E"].width = 20

    # -----------------------------------------------------
    # SHEET 4: INSTRUCTIONS
    # -----------------------------------------------------

    guide = workbook.create_sheet("Instructions")

    guide.merge_cells("A1:B1")
    guide["A1"] = "WORKBOOK USER GUIDE"

    style_title(guide, "A1", 17)
    guide.row_dimensions[1].height = 38

    guide.append(["Section", "Instructions"])

    instructions = [
        (
            "Product Catalogue",
            "Contains the product list, SKU, category, price, stock, reorder level and supplier. Add new products in the next empty row."
        ),
        (
            "Inventory Tracker",
            "Automatically displays product stock and identifies products that need reordering."
        ),
        (
            "Stock Status",
            "REORDER means available stock is at or below the reorder level. IN STOCK means stock is above that level."
        ),
        (
            "Suggested Order",
            "Calculates a suggested quantity to bring stock up to twice the reorder level."
        ),
        (
            "Dashboard",
            "Displays total products, total stock units, reorder count, inventory value and product counts by category."
        ),
        (
            "Updating Data",
            "Update product information in the Product Catalogue. Formula-driven sheets update when Excel recalculates."
        ),
        (
            "Currency",
            "Prices and inventory value are displayed in US dollars. Change the number format if another currency is required."
        ),
        (
            "Important",
            "Do not overwrite formula cells in the Inventory Tracker or Dashboard. Keep the column headings unchanged."
        )
    ]

    for section, instruction in instructions:
        guide.append([
            section,
            instruction
        ])

    add_base_font(guide)
    style_header(guide, 2)

    guide.freeze_panes = "A3"

    for row in range(3, guide.max_row + 1):

        guide.cell(row, 1).font = Font(
            bold=True,
            color=NAVY,
            name="Aptos",
            size=10
        )

        guide.cell(row, 1).fill = PatternFill(
            "solid",
            fgColor=LIGHT_BLUE
        )

        guide.cell(row, 1).alignment = Alignment(
            vertical="center",
            wrap_text=True
        )

        guide.cell(row, 2).alignment = Alignment(
            vertical="center",
            wrap_text=True
        )

        guide.row_dimensions[row].height = 48

    guide.column_dimensions["A"].width = 25
    guide.column_dimensions["B"].width = 95

    # -----------------------------------------------------
    # FINAL WORKBOOK FORMATTING
    # -----------------------------------------------------

    # Preserve existing title sizes, colors and bold styling.
    # Only normalize the font family.

    for sheet in workbook.worksheets:

        sheet.sheet_view.showGridLines = False

        for row in sheet.iter_rows():

            for cell in row:

                if cell.value is not None:

                    updated_font = copy(cell.font)
                    updated_font.name = "Aptos"
                    cell.font = updated_font

    # Restore special title fonts after normalization.

    style_title(dashboard, "A1", 18)
    style_title(guide, "A1", 17)

    # Reapply table headers.

    style_header(catalogue, 1)
    style_header(inventory, 1)
    style_header(dashboard, 3)
    style_header(guide, 2)

    # Ask Excel to recalculate formulas when opened.

    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True
    workbook.calculation.calcMode = "auto"

    # Save workbook.

    workbook.save(OUTPUT_FILE)

    print("-----------------------------------")
    print("WORKBOOK CREATED SUCCESSFULLY!")
    print("-----------------------------------")
    print(f"Products loaded: {len(products)}")
    print(f"Categories: {len(categories)}")
    print("Sheets: 4")
    print(f"Output file: {OUTPUT_FILE}")


if __name__ == "__main__":
    build_workbook()

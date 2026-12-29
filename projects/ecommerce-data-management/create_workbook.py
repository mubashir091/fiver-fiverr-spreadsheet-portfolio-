
import csv
import math
from pathlib import Path
import sys

ROOT_DIR = Path(__file__).resolve().parents[2]
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from template.design_system import apply_workbook_theme

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName


BASE_DIR = Path(__file__).resolve().parent
CSV_FILE = BASE_DIR / "sample_data" / "products.csv"
OUTPUT_DIR = BASE_DIR / "output"
OUTPUT_FILE = OUTPUT_DIR / "ecommerce_inventory_dashboard.xlsx"

# Professional colour palette
NAVY = "17365D"
BLUE = "4472C4"
TEAL = "0F766E"
LIGHT_BLUE = "D9EAF7"
PALE_BLUE = "EEF4FA"
WHITE = "FFFFFF"
DARK = "263445"
GREY = "64748B"
LIGHT_GREY = "F1F5F9"
GREEN = "DCFCE7"
RED = "FEE2E2"
AMBER = "FEF3C7"
BORDER = "D7E0EA"


def load_products():
    required = [
        "SKU", "Product Name", "Category", "Unit Price",
        "Units in Stock", "Reorder Level", "Supplier"
    ]

    if not CSV_FILE.exists():
        raise FileNotFoundError(f"CSV file not found: {CSV_FILE}")

    products = []
    seen_skus = set()

    with CSV_FILE.open("r", encoding="utf-8-sig", newline="") as file:
        reader = csv.DictReader(file)

        if not reader.fieldnames:
            raise ValueError("The CSV file is empty or has no headers.")

        missing = [field for field in required if field not in reader.fieldnames]
        if missing:
            raise ValueError(f"Missing CSV columns: {', '.join(missing)}")

        for row_number, row in enumerate(reader, start=2):
            sku = (row.get("SKU") or "").strip()
            name = (row.get("Product Name") or "").strip()
            category = (row.get("Category") or "").strip()
            supplier = (row.get("Supplier") or "").strip()

            if not sku or not name:
                raise ValueError(
                    f"Missing SKU or Product Name on CSV row {row_number}."
                )
            sku_key = sku.casefold()
            if sku_key in seen_skus:
                raise ValueError(f"Duplicate SKU '{sku}' on CSV row {row_number}.")
            seen_skus.add(sku_key)

            try:
                price = float(row["Unit Price"])
                stock = int(row["Units in Stock"])
                reorder = int(row["Reorder Level"])
            except (ValueError, TypeError):
                raise ValueError(
                    f"Invalid price or stock number on CSV row {row_number}."
                )

            if not math.isfinite(price) or price < 0 or stock < 0 or reorder < 0:
                raise ValueError(
                    f"Negative values are not allowed on CSV row {row_number}."
                )

            products.append({
                "SKU": sku,
                "Product Name": name,
                "Category": category or "Uncategorised",
                "Unit Price": price,
                "Units in Stock": stock,
                "Reorder Level": reorder,
                "Supplier": supplier
            })

    if not products:
        raise ValueError("No product records were found in the CSV file.")

    return products


def fill(colour):
    return PatternFill("solid", fgColor=colour)


def apply_title(sheet, title, subtitle, end_column):
    sheet.merge_cells(start_row=1, start_column=1,
                      end_row=1, end_column=end_column)
    cell = sheet.cell(1, 1, title)
    cell.font = Font(name="Aptos Display", size=21, bold=True, color=WHITE)
    cell.fill = fill(NAVY)
    cell.alignment = Alignment(vertical="center", indent=1)
    sheet.row_dimensions[1].height = 42

    sheet.merge_cells(start_row=2, start_column=1,
                      end_row=2, end_column=end_column)
    cell = sheet.cell(2, 1, subtitle)
    cell.font = Font(name="Aptos", size=10, color=GREY, italic=True)
    cell.alignment = Alignment(vertical="center", indent=1)
    sheet.row_dimensions[2].height = 25


def style_table_header(sheet, row, start_col, end_col):
    for col in range(start_col, end_col + 1):
        cell = sheet.cell(row, col)
        cell.fill = fill(BLUE)
        cell.font = Font(name="Aptos", bold=True, color=WHITE, size=10)
        cell.alignment = Alignment(horizontal="center", vertical="center",
                                   wrap_text=True)
    sheet.row_dimensions[row].height = 30


def add_table(sheet, name, reference):
    table = Table(displayName=name, ref=reference)
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False
    )
    sheet.add_table(table)


def apply_borders(sheet):
    thin = Side(style="thin", color=BORDER)
    for row in sheet.iter_rows():
        for cell in row:
            if cell.value is not None:
                cell.border = Border(bottom=thin)


def build_catalogue(wb, products):
    ws = wb.active
    ws.title = "Product Catalogue"

    apply_title(
        ws,
        "PRODUCT CATALOGUE",
        "Central product database | Update product details in this sheet",
        7
    )

    headers = [
        "SKU", "Product Name", "Category", "Unit Price",
        "Units in Stock", "Reorder Level", "Supplier"
    ]

    for col, header in enumerate(headers, start=1):
        ws.cell(4, col, header)

    for row_num, product in enumerate(products, start=5):
        for col, header in enumerate(headers, start=1):
            ws.cell(row_num, col, product[header])

    last_row = len(products) + 4
    style_table_header(ws, 4, 1, 7)
    add_table(ws, "ProductCatalogue", f"A4:G{last_row}")

    widths = [16, 30, 20, 15, 17, 17, 25]
    for col, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col)].width = width

    for row in range(5, last_row + 1):
        ws.cell(row, 4).number_format = '$#,##0.00'
        for col in (5, 6):
            ws.cell(row, col).number_format = '0'

    price_validation = DataValidation(
        type="decimal", operator="greaterThanOrEqual", formula1="0"
    )
    stock_validation = DataValidation(
        type="whole", operator="greaterThanOrEqual", formula1="0"
    )

    ws.add_data_validation(price_validation)
    ws.add_data_validation(stock_validation)
    price_validation.add(f"D5:D{last_row}")
    stock_validation.add(f"E5:F{last_row}")

    ws.freeze_panes = "A5"
    ws.sheet_view.showGridLines = False
    apply_borders(ws)

    return last_row


def build_inventory(wb, last_row):
    ws = wb.create_sheet("Inventory Tracker")

    apply_title(
        ws,
        "INVENTORY CONTROL",
        "Live stock monitoring | Stock status and suggested reorder quantities",
        7
    )

    headers = [
        "SKU", "Product Name", "Category", "Units in Stock",
        "Reorder Level", "Stock Status", "Suggested Order"
    ]

    for col, header in enumerate(headers, start=1):
        ws.cell(4, col, header)

    for row in range(5, last_row + 1):
        source_row = row
        ws.cell(row, 1, f"='Product Catalogue'!A{source_row}")
        ws.cell(row, 2, f"='Product Catalogue'!B{source_row}")
        ws.cell(row, 3, f"='Product Catalogue'!C{source_row}")
        ws.cell(row, 4, f"='Product Catalogue'!E{source_row}")
        ws.cell(row, 5, f"='Product Catalogue'!F{source_row}")
        ws.cell(row, 6, f'=IF(D{row}<=E{row},"REORDER","IN STOCK")')
        ws.cell(row, 7, f'=IF(D{row}<=E{row},MAX(E{row}*2-D{row},0),0)')

    style_table_header(ws, 4, 1, 7)
    add_table(ws, "InventoryTracker", f"A4:G{last_row}")

    widths = [16, 30, 20, 18, 18, 18, 20]
    for col, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col)].width = width

    for row in range(5, last_row + 1):
        for col in (4, 5, 7):
            ws.cell(row, col).number_format = '0'

    ws.conditional_formatting.add(
        f"F5:F{last_row}",
        FormulaRule(
            formula=['F5="REORDER"'],
            fill=fill(RED),
            font=Font(color="991B1B", bold=True)
        )
    )
    ws.conditional_formatting.add(
        f"F5:F{last_row}",
        FormulaRule(
            formula=['F5="IN STOCK"'],
            fill=fill(GREEN),
            font=Font(color="166534", bold=True)
        )
    )

    ws.freeze_panes = "A5"
    ws.sheet_view.showGridLines = False
    apply_borders(ws)


def add_kpi_card(ws, label_range, value_range, label, formula,
                 accent_colour, number_format="0"):
    ws.merge_cells(label_range)
    ws.merge_cells(value_range)

    label_cell = ws[label_range.split(":")[0]]
    value_cell = ws[value_range.split(":")[0]]

    label_cell.value = label.upper()
    label_cell.fill = fill(accent_colour)
    label_cell.font = Font(name="Aptos", size=10, bold=True, color=WHITE)
    label_cell.alignment = Alignment(horizontal="center", vertical="center")

    value_cell.value = formula
    value_cell.fill = fill(PALE_BLUE)
    value_cell.font = Font(name="Aptos Display", size=22, bold=True,
                           color=NAVY)
    value_cell.alignment = Alignment(horizontal="center", vertical="center")
    value_cell.number_format = number_format

    for row in ws[label_range]:
        for cell in row:
            cell.fill = fill(accent_colour)
    for row in ws[value_range]:
        for cell in row:
            cell.fill = fill(PALE_BLUE)


def build_filter_lists(wb, products):
    ws = wb.create_sheet("Lists")
    ws["A1"] = "Category"
    ws["A2"] = "All"
    categories = sorted({p["Category"] for p in products})
    for row, category in enumerate(categories, start=3):
        ws.cell(row, 1, category)
    end_row = max(2, len(categories) + 2)
    wb.defined_names.add(DefinedName(
        "CategoryFilterList",
        attr_text=f"'Lists'!$A$2:$A${end_row}"
    ))
    ws.sheet_state = "hidden"


def build_dashboard(wb, products, last_row):
    ws = wb.create_sheet("Dashboard", 0)
    inventory_last = last_row

    apply_title(
        ws,
        "E-COMMERCE INVENTORY DASHBOARD",
        "Management overview | Product availability, stock health and inventory value",
        8
    )

    for col in range(1, 9):
        ws.column_dimensions[get_column_letter(col)].width = 16

    # Select a category or reset the dashboard to All.
    ws["A8"] = "Category Filter"
    ws["B8"] = "All"
    ws["A8"].font = Font(bold=True, color=NAVY)
    ws["B8"].fill = fill(PALE_BLUE)
    ws["B8"].font = Font(bold=True, color=NAVY)
    validation = DataValidation(type="list", formula1="=CategoryFilterList", allow_blank=False)
    validation.error = "Choose a category from the dropdown."
    validation.showErrorMessage = True
    ws.add_data_validation(validation)
    validation.add(ws["B8"])

    category_range = f"'Product Catalogue'!$C$5:$C${last_row}"
    product_range = f"'Product Catalogue'!$A$5:$A${last_row}"
    stock_range = f"'Product Catalogue'!$E$5:$E${last_row}"
    price_range = f"'Product Catalogue'!$D$5:$D${last_row}"
    category_criterion = 'IF($B$8="All","*",$B$8)'

    add_kpi_card(
        ws, "A4:B4", "A5:B6", "Total Products",
        f'=COUNTIF({category_range},{category_criterion})', BLUE
    )
    add_kpi_card(
        ws, "C4:D4", "C5:D6", "Units in Stock",
        f'=SUMIF({category_range},{category_criterion},{stock_range})', TEAL
    )
    add_kpi_card(
        ws, "E4:F4", "E5:F6", "Products to Reorder",
        f'=COUNTIFS(\'Inventory Tracker\'!$F$5:$F${inventory_last},"REORDER",\'Inventory Tracker\'!$C$5:$C${inventory_last},{category_criterion})',
        "B45309"
    )
    add_kpi_card(
        ws, "G4:H4", "G5:H6", "Inventory Value",
        f'=IF($B$8="All",SUMPRODUCT({price_range},{stock_range}),SUMPRODUCT(({category_range}=$B$8)*{price_range}*{stock_range}))',
        NAVY, '$#,##0.00'
    )

    ws.row_dimensions[4].height = 25
    ws.row_dimensions[5].height = 30
    ws.row_dimensions[6].height = 30

    # Category summary
    ws.merge_cells("A9:C9")
    ws["A9"] = "CATEGORY PERFORMANCE"
    ws["A9"].font = Font(bold=True, color=WHITE, size=11)
    ws["A9"].fill = fill(NAVY)
    ws["A9"].alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[9].height = 26

    category_headers = ["Category", "Products", "Share"]
    for col, header in enumerate(category_headers, start=1):
        ws.cell(10, col, header)

    categories = sorted({p["Category"] for p in products})

    for row, category in enumerate(categories, start=11):
        ws.cell(row, 1, category)
        ws.cell(
            row, 2,
            f'=COUNTIFS(\'Product Catalogue\'!$C$5:$C${last_row},A{row},\'Product Catalogue\'!$C$5:$C${last_row},{category_criterion})'
        )
        ws.cell(row, 3, f'=IFERROR(B{row}/$A$5,0)')
        ws.cell(row, 3).number_format = '0.0%'

    category_end = 10 + len(categories)
    style_table_header(ws, 10, 1, 3)

    # Stock health summary
    ws.merge_cells("E9:F9")
    ws["E9"] = "STOCK HEALTH"
    ws["E9"].font = Font(bold=True, color=WHITE, size=11)
    ws["E9"].fill = fill(NAVY)
    ws["E9"].alignment = Alignment(vertical="center", indent=1)

    ws["E10"] = "Status"
    ws["F10"] = "Products"
    style_table_header(ws, 10, 5, 6)

    ws["E11"] = "Needs Reorder"
    ws["F11"] = (
        f'=COUNTIFS(\'Inventory Tracker\'!$F$5:$F${inventory_last},"REORDER",\'Inventory Tracker\'!$C$5:$C${inventory_last},{category_criterion})'
    )
    ws["E12"] = "In Stock"
    ws["F12"] = (
        f'=COUNTIFS(\'Inventory Tracker\'!$F$5:$F${inventory_last},"IN STOCK",\'Inventory Tracker\'!$C$5:$C${inventory_last},{category_criterion})'
    )

    ws["E11"].fill = fill(RED)
    ws["E12"].fill = fill(GREEN)

    for cell in ("E11", "E12", "F11", "F12"):
        ws[cell].font = Font(bold=True, color=DARK)
        ws[cell].alignment = Alignment(horizontal="center")

    # Category chart
    if categories:
        chart = BarChart()
        chart.type = "bar"
        chart.style = 10
        chart.title = "Products by Category"
        chart.y_axis.title = "Category"
        chart.x_axis.title = "Number of Products"
        chart.height = 8
        chart.width = 14
        chart.legend = None

        data = Reference(ws, min_col=2, min_row=10,
                         max_row=category_end)
        labels = Reference(ws, min_col=1, min_row=11,
                           max_row=category_end)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(labels)
        ws.add_chart(chart, "A17")

    ws.freeze_panes = "A4"
    ws.sheet_view.showGridLines = False
    apply_borders(ws)


def build_instructions(wb):
    ws = wb.create_sheet("Instructions")

    apply_title(
        ws,
        "WORKBOOK USER GUIDE",
        "A quick guide to using the inventory management workbook",
        4
    )

    sections = [
        ("01 | Product Catalogue",
         "Add or update products in this sheet. Enter the SKU, product name, category, unit price, stock quantity, reorder level and supplier."),
        ("02 | Inventory Tracker",
         "This sheet automatically displays product details, stock status and suggested order quantities using formulas. Avoid overwriting formula cells."),
        ("03 | Dashboard",
         "Use the Category Filter to view one category or choose All to reset. Dashboard KPIs, stock health and category summaries update to match the selected category."),
        ("04 | Reorder Status",
         "A product is marked REORDER when its stock quantity is equal to or below its reorder level. Otherwise, it is marked IN STOCK."),
        ("05 | Suggested Order",
         "The suggested order quantity aims to bring stock up to twice the reorder level. Review supplier requirements before placing an order."),
        ("06 | Updating Data",
         "Enter new products in the Product Catalogue. If you add rows beyond the existing data, extend the formulas and table ranges as needed."),
        ("07 | Data Quality",
         "Use unique SKUs, accurate prices and whole-number stock quantities. This workbook uses fictional sample data for demonstration."),
        ("08 | Important Note",
         "Inventory value is calculated as unit price multiplied by units in stock. It is an estimated stock value, not a full accounting valuation.")
    ]

    ws.column_dimensions["A"].width = 27
    ws.column_dimensions["B"].width = 95
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 18

    for row, (heading, description) in enumerate(sections, start=4):
        ws.cell(row, 1, heading)
        ws.cell(row, 2, description)

        ws.cell(row, 1).font = Font(bold=True, color=NAVY, size=10)
        ws.cell(row, 1).fill = fill(LIGHT_BLUE)
        ws.cell(row, 1).alignment = Alignment(
            vertical="center", wrap_text=True
        )

        ws.cell(row, 2).font = Font(color=DARK, size=10)
        ws.cell(row, 2).alignment = Alignment(
            vertical="center", wrap_text=True
        )

        ws.row_dimensions[row].height = 48

    ws.sheet_view.showGridLines = False
    apply_borders(ws)


def main():
    products = load_products()

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    last_row = build_catalogue(wb, products)
    build_inventory(wb, last_row)
    build_filter_lists(wb, products)
    build_dashboard(wb, products, last_row)
    build_instructions(wb)

    # Ask Excel and compatible spreadsheet apps to recalculate formulas.
    try:
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
        wb.calculation.calcMode = "auto"
    except AttributeError:
        pass

    apply_workbook_theme(
        wb,
        dashboard_sheets=["Dashboard"],
        data_sheets=["Product Catalogue", "Inventory Tracker"],
        guide_sheets=["Instructions"],
        print_settings={
            "Dashboard": {"orientation": "landscape", "fit_to_width": 1, "fit_to_height": 1},
            "Instructions": {"orientation": "portrait", "fit_to_width": 1, "fit_to_height": 1},
        },
    )

    wb.save(OUTPUT_FILE)
    print(f"Workbook created successfully: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()

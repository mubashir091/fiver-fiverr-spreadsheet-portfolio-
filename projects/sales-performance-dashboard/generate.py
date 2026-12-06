import sys
from pathlib import Path
from collections import defaultdict

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import DataBarRule
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

BASE_DIR = Path(__file__).resolve().parent
ROOT_DIR = BASE_DIR.parent.parent

sys.path.insert(0, str(ROOT_DIR / "template"))

from pdf_template import create_pdf_report

INPUT_FILE = BASE_DIR / "sample_data" / "sales.csv"
OUTPUT_DIR = BASE_DIR
PDF_DIR = BASE_DIR
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
PDF_DIR.mkdir(parents=True, exist_ok=True)

EXCEL_FILE = OUTPUT_DIR / "sales_performance_dashboard.xlsx"
PDF_FILE = PDF_DIR / "sales_performance_dashboard.pdf"

NAVY = "17365D"
BLUE = "4472C4"
LIGHT_BLUE = "D9EAF7"
PALE_BLUE = "EAF2F8"
WHITE = "FFFFFF"
GREEN = "70AD47"
ORANGE = "F4B183"
RED = "C00000"
GREY = "666666"

CURRENCY_FORMAT = '$#,##0.00'
PERCENT_FORMAT = '0.0%'

def load_sales():
    df = pd.read_csv(INPUT_FILE)

    required = [
        "Order_ID", "Order_Date", "Customer", "Product",
        "Category", "Region", "Sales_Rep", "Quantity",
        "Unit_Price", "Unit_Cost"
    ]

    missing = [col for col in required if col not in df.columns]
    if missing:
        raise ValueError(f"Missing required columns: {missing}")
    if df.empty:
        raise ValueError("The sales CSV contains no data rows.")

    text_columns = ["Order_ID", "Customer", "Product", "Category", "Region", "Sales_Rep"]
    for col in text_columns:
        df[col] = df[col].fillna("").astype(str).str.strip()
        if df[col].eq("").any():
            rows = (df.index[df[col].eq("")] + 2).tolist()
            raise ValueError(f"Blank {col} value(s) on CSV row(s): {rows[:10]}")

    parsed_dates = pd.to_datetime(df["Order_Date"], errors="coerce")
    invalid_dates = parsed_dates.isna()
    if invalid_dates.any():
        rows = (df.index[invalid_dates] + 2).tolist()
        raise ValueError(f"Invalid or missing Order_Date on CSV row(s): {rows[:10]}")
    df["Order_Date"] = parsed_dates

    for col in ["Quantity", "Unit_Price", "Unit_Cost"]:
        parsed = pd.to_numeric(df[col], errors="coerce")
        invalid = parsed.isna()
        if invalid.any():
            rows = (df.index[invalid] + 2).tolist()
            raise ValueError(f"Invalid or missing {col} on CSV row(s): {rows[:10]}")
        if (parsed < 0).any():
            rows = (df.index[parsed < 0] + 2).tolist()
            raise ValueError(f"Negative {col} is not supported on CSV row(s): {rows[:10]}")
        df[col] = parsed

    if df["Order_ID"].duplicated().any():
        duplicate_ids = df.loc[df["Order_ID"].duplicated(keep=False), "Order_ID"].tolist()
        raise ValueError(f"Duplicate Order_ID values found: {duplicate_ids[:10]}")

    df["Revenue"] = df["Quantity"] * df["Unit_Price"]
    df["Total_Cost"] = df["Quantity"] * df["Unit_Cost"]
    df["Profit"] = df["Revenue"] - df["Total_Cost"]
    df["Profit_Margin"] = df["Profit"].div(df["Revenue"].replace(0, pd.NA))
    df["Month"] = df["Order_Date"].dt.strftime("%b %Y")

    return df


def build_summaries(df):
    monthly = (
        df.dropna(subset=["Order_Date"])
        .groupby("Month", as_index=False)
        .agg(
            Orders=("Order_ID", "count"),
            Revenue=("Revenue", "sum"),
            Profit=("Profit", "sum"),
            Units_Sold=("Quantity", "sum")
        )
    )

    monthly["_sort"] = pd.to_datetime(
        monthly["Month"], format="%b %Y"
    )
    monthly = (
        monthly.sort_values("_sort")
        .drop(columns="_sort")
        .reset_index(drop=True)
    )

    products = (
        df.groupby(["Product", "Category"], as_index=False)
        .agg(
            Orders=("Order_ID", "count"),
            Units_Sold=("Quantity", "sum"),
            Revenue=("Revenue", "sum"),
            Profit=("Profit", "sum")
        )
        .sort_values("Revenue", ascending=False)
    )

    categories = (
        df.groupby("Category", as_index=False)
        .agg(
            Orders=("Order_ID", "count"),
            Units_Sold=("Quantity", "sum"),
            Revenue=("Revenue", "sum"),
            Profit=("Profit", "sum")
        )
        .sort_values("Revenue", ascending=False)
    )

    representatives = (
        df.groupby("Sales_Rep", as_index=False)
        .agg(
            Orders=("Order_ID", "count"),
            Units_Sold=("Quantity", "sum"),
            Revenue=("Revenue", "sum"),
            Profit=("Profit", "sum")
        )
        .sort_values("Revenue", ascending=False)
    )

    regions = (
        df.groupby("Region", as_index=False)
        .agg(
            Orders=("Order_ID", "count"),
            Revenue=("Revenue", "sum"),
            Profit=("Profit", "sum")
        )
        .sort_values("Revenue", ascending=False)
    )

    return monthly, products, categories, representatives, regions


def make_dashboard(wb, df, monthly, products, categories,
                   representatives, regions):

    ws = wb.create_sheet("Dashboard", 0)
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:H1")
    ws["A1"] = "SALES PERFORMANCE DASHBOARD"
    ws["A1"].font = Font(size=20, bold=True, color=WHITE)
    ws["A1"].fill = PatternFill("solid", fgColor=NAVY)
    ws["A1"].alignment = Alignment(horizontal="center")
    ws.row_dimensions[1].height = 38

    ws.merge_cells("A2:H2")
    ws["A2"] = "Business Sales Analysis | Revenue | Profit | Growth"
    ws["A2"].font = Font(size=10, italic=True, color=GREY)
    ws["A2"].alignment = Alignment(horizontal="center")

    total_revenue = df["Revenue"].sum()
    total_profit = df["Profit"].sum()
    total_orders = df["Order_ID"].nunique()
    total_units = df["Quantity"].sum()
    margin = total_profit / total_revenue if total_revenue else 0
    average_order = total_revenue / total_orders if total_orders else 0

    kpis = [
        ("A4:B4", "A5:B6", "TOTAL REVENUE", total_revenue, CURRENCY_FORMAT),
        ("C4:D4", "C5:D6", "TOTAL PROFIT", total_profit, CURRENCY_FORMAT),
        ("E4:F4", "E5:F6", "TOTAL ORDERS", total_orders, "#,##0"),
        ("G4:H4", "G5:H6", "UNITS SOLD", total_units, "#,##0"),
        ("A8:B8", "A9:B10", "PROFIT MARGIN", margin, PERCENT_FORMAT),
        ("C8:D8", "C9:D10", "AVERAGE ORDER VALUE", average_order, CURRENCY_FORMAT),
    ]

    for label_range, value_range, label, value, number_format in kpis:
        ws.merge_cells(label_range)
        ws.merge_cells(value_range)

        label_cell = ws[label_range.split(":")[0]]
        value_cell = ws[value_range.split(":")[0]]

        label_cell.value = label
        label_cell.font = Font(bold=True, color=WHITE)
        label_cell.fill = PatternFill("solid", fgColor=BLUE)
        label_cell.alignment = Alignment(horizontal="center")

        value_cell.value = value
        value_cell.number_format = number_format
        value_cell.font = Font(size=16, bold=True, color=NAVY)
        value_cell.fill = PatternFill("solid", fgColor=PALE_BLUE)
        value_cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("E8:H8")
    ws["E8"] = "TOP PERFORMING PRODUCT"
    ws["E8"].font = Font(bold=True, color=WHITE)
    ws["E8"].fill = PatternFill("solid", fgColor=BLUE)
    ws["E8"].alignment = Alignment(horizontal="center")

    ws.merge_cells("E9:H10")
    ws["E9"] = products.iloc[0]["Product"] if not products.empty else "N/A"
    ws["E9"].font = Font(size=16, bold=True, color=NAVY)
    ws["E9"].fill = PatternFill("solid", fgColor=PALE_BLUE)
    ws["E9"].alignment = Alignment(horizontal="center", vertical="center")

    # Monthly revenue chart
    if not monthly.empty:
        start_row = 13
        ws.cell(start_row, 1, "Month")
        ws.cell(start_row, 2, "Revenue")

        for i, row in monthly.iterrows():
            ws.cell(start_row + 1 + i, 1, row["Month"])
            ws.cell(start_row + 1 + i, 2, float(row["Revenue"]))

        chart = LineChart()
        chart.title = "Monthly Revenue Trend"
        chart.y_axis.title = "Revenue"
        chart.x_axis.title = "Month"
        chart.height = 8
        chart.width = 15

        data = Reference(
            ws, min_col=2, min_row=start_row,
            max_row=start_row + len(monthly)
        )
        labels = Reference(
            ws, min_col=1, min_row=start_row + 1,
            max_row=start_row + len(monthly)
        )
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(labels)
        ws.add_chart(chart, "A12")

    # Category revenue chart
    if not categories.empty:
        start_row = 13
        ws.cell(start_row, 10, "Category")
        ws.cell(start_row, 11, "Revenue")

        for i, row in categories.iterrows():
            ws.cell(start_row + 1 + i, 10, row["Category"])
            ws.cell(start_row + 1 + i, 11, float(row["Revenue"]))

        chart = BarChart()
        chart.type = "bar"
        chart.title = "Revenue by Category"
        chart.x_axis.title = "Revenue"
        chart.y_axis.title = "Category"
        chart.height = 8
        chart.width = 15

        data = Reference(
            ws, min_col=11, min_row=start_row,
            max_row=start_row + len(categories)
        )
        labels = Reference(
            ws, min_col=10, min_row=start_row + 1,
            max_row=start_row + len(categories)
        )
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(labels)
        ws.add_chart(chart, "I12")

    for col in range(1, 12):
        ws.column_dimensions[get_column_letter(col)].width = 15

    ws.freeze_panes = "A3"


def main():
    df = load_sales()

    monthly, products, categories, representatives, regions = (
        build_summaries(df)
    )

    with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Sales Data", index=False)
        monthly.to_excel(writer, sheet_name="Monthly Analysis", index=False)
        products.to_excel(writer, sheet_name="Product Analysis", index=False)
        categories.to_excel(writer, sheet_name="Category Analysis", index=False)
        representatives.to_excel(
            writer, sheet_name="Sales Rep Analysis", index=False
        )
        regions.to_excel(writer, sheet_name="Regional Analysis", index=False)

    wb = load_workbook(EXCEL_FILE)

    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = False
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        for cell in ws[1]:
            cell.font = Font(bold=True, color=WHITE)
            cell.fill = PatternFill("solid", fgColor=NAVY)
            cell.alignment = Alignment(horizontal="center")

        for column_cells in ws.columns:
            max_length = max(
                len(str(cell.value or "")) for cell in column_cells
            )
            ws.column_dimensions[
                get_column_letter(column_cells[0].column)
            ].width = min(max(max_length + 3, 12), 28)

        if ws.title in [
            "Sales Data", "Monthly Analysis", "Product Analysis",
            "Category Analysis", "Sales Rep Analysis", "Regional Analysis"
        ]:
            if ws.max_row > 1 and ws.max_column > 0:
                table = Table(
                    displayName="Table_" + ws.title.replace(" ", ""),
                    ref=ws.dimensions
                )
                table.tableStyleInfo = TableStyleInfo(
                    name="TableStyleMedium2",
                    showFirstColumn=False,
                    showLastColumn=False,
                    showRowStripes=True,
                    showColumnStripes=False
                )
                ws.add_table(table)

        for row in ws.iter_rows(min_row=2):
            for cell in row:
                if cell.value is not None:
                    cell.alignment = Alignment(vertical="center")

    # Apply currency formatting
    for sheet_name in [
        "Sales Data", "Monthly Analysis", "Product Analysis",
        "Category Analysis", "Sales Rep Analysis", "Regional Analysis"
    ]:
        ws = wb[sheet_name]
        headers = {cell.value: cell.column for cell in ws[1]}

        for field in ["Revenue", "Total_Cost", "Profit"]:
            if field in headers:
                for row in range(2, ws.max_row + 1):
                    ws.cell(row, headers[field]).number_format = CURRENCY_FORMAT

        if "Unit_Price" in headers and "Unit_Cost" in headers:
            for row in range(2, ws.max_row + 1):
                ws.cell(row, headers["Unit_Price"]).number_format = CURRENCY_FORMAT
                ws.cell(row, headers["Unit_Cost"]).number_format = CURRENCY_FORMAT

        if "Profit_Margin" in headers:
            for row in range(2, ws.max_row + 1):
                ws.cell(row, headers["Profit_Margin"]).number_format = PERCENT_FORMAT

    make_dashboard(
        wb, df, monthly, products, categories, representatives, regions
    )

    wb.save(EXCEL_FILE)

    total_revenue = float(df["Revenue"].sum())
    total_profit = float(df["Profit"].sum())
    total_orders = int(df["Order_ID"].nunique())
    total_units = int(df["Quantity"].sum())

    summary = {
        "Total Revenue": round(total_revenue, 2),
        "Total Profit": round(total_profit, 2),
        "Total Orders": total_orders,
        "Units Sold": total_units,
        "Profit Margin": f"{(total_profit / total_revenue if total_revenue else 0):.2%}",
        "Average Order Value": round(
            total_revenue / total_orders if total_orders else 0, 2
        ),
        "Top Performing Product": (
            str(products.iloc[0]["Product"])
            if not products.empty else "N/A"
        )
    }

    create_pdf_report(
        "Sales Performance Dashboard",
        "Professional business sales analysis report.",
        df,
        str(PDF_FILE),
        summary=summary
    )


if __name__ == "__main__":
    main()

# Sales Performance Dashboard

A set of Excel sales reporting workbooks (V1 and V2) for analysing revenue, profit, products, sales representatives and regional performance using fictional sample sales data.

## Project Overview

This project transforms sales records into organized analysis sheets, management KPIs and charts. V1 provides a static sample report; V2 adds formula-driven dashboard filters, prepared input capacity and a compact top 10 product chart.

## V2 Workbook Sheets

1. **Dashboard** – KPIs, monthly revenue/profit chart, Top 10 products-by-revenue chart, and date/product/region/representative filters.
2. **Sales Data** – Original records plus calculated revenue, total cost, profit, profit margin and month.
3. **Monthly Trends** – Monthly revenue, profit, distinct orders and units.
4. **Product Analysis** – Revenue, profit, units and distinct orders by product.
5. **Region Analysis** – Revenue, profit, distinct orders and units by region.
6. **Rep Analysis** – Revenue, profit, distinct orders and units by sales representative.
7. **Instructions** – Workbook usage guidance.
8. **Chart Data** – Visible formula-driven chart source data; do not edit its formulas. It is kept visible to reduce hidden-sheet chart dependencies in mobile spreadsheet apps.
9. **Lists** – Visible editable lists for dropdowns and category analysis.

V1 is a separate earlier workbook and has its own sheet layout.

## Key Features

- Revenue, cost, profit and profit-margin calculations.
- Average order value and top-product KPI.
- Monthly trend analysis and product/region/representative summaries.
- Dashboard filters for date, product, region and sales representative.
- Two dashboard charts: monthly revenue/profit and the top 10 products by revenue.
- Distinct-order counting that handles multiple line items belonging to one order.
- Structured Sales Data table and formula columns prepared for up to 2,000 data rows, with separate input/calculated visual cues.
- Print-ready Sales Data layout that fits all 15 columns across the page. Its default print area covers the current sample rows; expand the print area when additional records are added.
- Up to 50 products, regions and sales representatives in the editable Lists sheet.
- PDF report from V1.

## Project Files

- `generate.py` – V1 workbook and PDF generator.
- `generate_v2.py` – V2 interactive workbook generator.
- `sales_logic.py` – Shared sales calculations and input validation.
- `test_sales.py` – Calculation, formula, chart and integration regression tests.
- `sample_data/sales.csv` – Fictional sample sales dataset.
- `sales_performance_dashboard.xlsx` and `sales_performance_dashboard.pdf` – V1 sample outputs.
- The latest V2 workbook is published in the **sales-performance-dashboard-files** GitHub Actions artifact.

## Input Rules and Order Counting

`Order_Date` must use ISO `YYYY-MM-DD` format in the source CSV. Numeric fields must be finite and non-negative. Both V1 and V2 support multiple line items per order. Overall order metrics count distinct `Order_ID` values within the active filters; product, region and representative summaries count an order once within each relevant group.

V2 uses formula-driven distinct-order calculations, so dashboard KPIs and analysis tables respond to the date, product, region and representative filters.

## How to Use V2

1. Open the **Dashboard** sheet and select the date range and optional filters.
2. Review the KPI cards, monthly trend and top 10 product chart.
3. Review the analysis sheets for detailed breakdowns.
4. Add new sales records in the next blank row of **Sales Data**, up to the prepared 2,000-row capacity. Columns A:J are inputs and K:O are calculated fields. Before printing added records, expand the Sales Data print area to include the last populated row.
5. If a record uses a new product, region or representative, add that exact name to the next blank row in the matching column of **Lists**.
6. Keep calculated columns K:O intact; they contain prefilled formulas.
7. To extend the monthly timeline beyond the months in the original CSV, update the source CSV and regenerate V2.

## Product Chart and New Products

The dashboard product chart shows the **top 10 products by revenue**. The Product Analysis sheet and visible Lists sheet still support up to 50 products. The visible Chart Data helper sheet ranks those products using ordinary spreadsheet formulas and feeds the chart through a fixed 10-row cell range. This avoids dynamic chart names that did not render consistently in LibreOffice.

When a new product is added to Lists and used in Sales Data, its analysis values and ranking recalculate. It appears in the dashboard chart when it enters the top 10 by revenue. Products outside the top 10 remain available in Product Analysis and the dashboard product filter.

The recalculation script uses LibreOffice to calculate worksheet formulas, then restores the authored chart and drawing XML, adds cached chart values from the recalculated cells, and verifies chart references, axis positions, anchors and sizes. The visible Chart Data sheet avoids relying on chart references to a hidden worksheet. These measures improve mobile-app compatibility while keeping live worksheet references; they do not guarantee identical rendering in every spreadsheet application.

## Compatibility and Limitations

- Microsoft Excel remains the primary compatibility target. The V2 chart package also uses a mobile-friendly structure: standard 2-D column/bar charts, visible chart-source cells, explicit axis positions, and embedded chart-value caches alongside live worksheet references.
- WPS Office on Android is an explicit secondary target. The workbook is designed to avoid hidden-sheet chart dependencies, but a physical check in the WPS Android app is still required before claiming confirmed compatibility. Automated tests and LibreOffice rendering do not prove identical WPS behavior.
- The monthly timeline initially covers the months in the source CSV. Regenerate from an expanded CSV to add months outside that range.
- Prepared input capacity is finite: 2,000 sales rows and 50 entries per product, region and representative list.
- Formula-driven charts and dashboard results depend on the spreadsheet application recalculating formulas when edited.

## Tools and Technologies

- Python
- Pandas
- OpenPyXL
- LibreOffice for formula recalculation in the workflow
- Microsoft Excel / compatible spreadsheet applications
- GitHub Actions

## Data Disclaimer

All customer names, sales records and business figures are fictional and provided for demonstration purposes only.

## Download the Latest Generated Files

Run [Generate Selected Portfolio Project](https://github.com/mubashir091/fiver-fiverr-spreadsheet-portfolio-/actions/workflows/generate-files.yml) and select **sales-performance-dashboard** or **all-projects**. Download the **sales-performance-dashboard-files** artifact for the latest generated V1/V2 workbooks and PDF.

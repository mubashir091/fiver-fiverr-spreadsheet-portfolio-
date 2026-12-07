# Sales Performance Dashboard

A set of Excel sales reporting workbooks (V1 and V2) for analysing revenue, profit, products, sales representatives and regional performance using fictional sample sales data.

## Project Overview

This project transforms sales records into organized analysis sheets, management KPIs and charts. V1 provides a static sample report; V2 adds formula-driven dashboard filters and prepared input capacity.

## V2 Workbook Sheets

1. **Dashboard** – KPIs, monthly revenue/profit chart, product revenue chart, and date/product/region/representative filters.
2. **Sales Data** – Original records plus calculated revenue, total cost, profit, profit margin and month.
3. **Monthly Trends** – Monthly revenue, profit, distinct orders and units.
4. **Product Analysis** – Revenue, profit, units and distinct orders by product.
5. **Region Analysis** – Revenue, profit, distinct orders and units by region.
6. **Rep Analysis** – Revenue, profit, distinct orders and units by sales representative.
7. **Instructions** – Workbook usage guidance.
8. **Lists** – Visible editable lists for dropdowns and category analysis.

V1 is a separate earlier workbook and has its own sheet layout.

## Key Features

- Revenue, cost, profit and profit-margin calculations.
- Average order value and top-product KPI.
- Monthly trend analysis and product/region/representative summaries.
- Dashboard filters for date, product, region and sales representative.
- Two dashboard charts: monthly revenue/profit and revenue by product.
- Distinct-order counting that handles multiple line items belonging to one order.
- Structured Sales Data table and formula columns prepared for up to 2,000 data rows.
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
2. Review the KPI cards and both charts.
3. Review the analysis sheets for detailed breakdowns.
4. Add new sales records in the next blank row of **Sales Data**, up to the prepared 2,000-row capacity.
5. If a record uses a new product, region or representative, add that exact name to the next blank row in the matching column of **Lists**.
6. Keep calculated columns K:O intact; they contain prefilled formulas.
7. To extend the monthly timeline beyond the months in the original CSV, update the source CSV and regenerate V2.

## Dynamic Product Chart

The product chart uses workbook-defined dynamic ranges. The ranges count populated product labels in Product Analysis, so the chart focuses on the products currently listed instead of reserving a visible category for every unused prepared slot. When a new product is added to Lists and used in Sales Data, the analysis formulas and dynamic chart range expand.

The recalculation script uses LibreOffice to calculate worksheet formula results, then restores the authored chart XML and verifies that both chart definitions and the dynamic product references remain present. This avoids losing the product chart's named-range references during recalculation. Automated checks verify the workbook structure and formulas; they do not guarantee identical chart rendering in every spreadsheet application.

## Compatibility and Limitations

- Microsoft Excel is the primary compatibility target.
- WPS Office on Android still requires a physical check on the target device. Automated tests do not prove identical WPS behavior.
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

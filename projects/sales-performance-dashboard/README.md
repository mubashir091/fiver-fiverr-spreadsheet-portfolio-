
# Sales Performance Dashboard

A set of Excel sales reporting workbooks (V1 and V2) for analysing revenue, profit, products, sales representatives and regional performance using sample sales data.

## Project Overview

This project transforms raw sales records into organized business reports and a management dashboard. It helps users understand sales performance across different periods and business categories.

## Workbook Sheets

1. **Dashboard** – Key performance indicators, monthly revenue trend, and category revenue chart.
2. **Sales Data** – Original sales records with calculated revenue, total cost, profit, and profit margin.
3. **Monthly Analysis** – Monthly orders, revenue, profit, and units sold.
4. **Product Analysis** – Sales and profit performance by product.
5. **Category Analysis** – Performance comparison across product categories.
6. **Sales Rep Analysis** – Revenue, profit, orders, and units sold by representative.
7. **Regional Analysis** – Sales performance across business regions.

## Key Features

- Revenue and profit calculations.
- Profit margin analysis.
- Average order value.
- Monthly sales trend analysis.
- Product and category comparisons.
- Sales representative performance analysis.
- Regional sales analysis.
- Excel charts and KPI dashboard.
- Structured Excel tables, filters, and frozen header rows.
- Currency and percentage formatting.
- PDF report generation.

## Project Files

- `generate.py` – Python script used to process data and generate reports.
- `sample_data/sales.csv` – Fictional sample sales dataset.
- `sales_performance_dashboard.xlsx` – V1 Excel dashboard and analysis workbook.
- `sales_performance_dashboard.pdf` – V1 PDF report.
- `output/sales_performance_dashboard_v2.xlsx` – V2 workbook with interactive product, region, representative and date filters.

Input data requirements: `Order_Date` must use ISO `YYYY-MM-DD` format. Numeric fields must be valid and non-negative. Both V1 and V2 support multiple line items per order. All order metrics count distinct `Order_ID` values within the active filters; product, category, region and representative summaries count an order once within each relevant group. V2 uses formula-driven distinct-order calculations, so dashboard and analysis counts respond to the date, product, region and representative filters.

## Tools and Technologies

- Python
- Pandas
- OpenPyXL
- Excel
- PDF generation

## How to Use

1. Open the Excel workbook.
2. Start with the Dashboard sheet for an overview.
3. Explore the analysis sheets for detailed business insights.
4. Review the original records in the Sales Data sheet.
5. Use the sample CSV as the input dataset when generating updated reports.

## Data Disclaimer

All customer names, sales records, and business figures in this project are fictional and provided for demonstration purposes only.


## V2 Dashboard chart behavior and compatibility

- V2 charts use direct worksheet-cell references to the generated Monthly Trends and Product Analysis summary rows. This avoids relying on workbook-defined INDEX/COUNTA names as chart sources, which some spreadsheet applications may not preserve consistently.
- Changing existing Sales Data values or the Dashboard date/product/region/representative filters recalculates the linked summary formulas; the charts reference those summary cells directly.
- Chart categories are created from the source dataset at generation time. If the source CSV gains a new month or product, rerun the generator to rebuild the summary rows and chart ranges. The workbook does not automatically create new summary categories from newly typed raw-data rows.
- Microsoft Excel is the primary compatibility target. WPS Office still requires a physical check on the target device; no cross-application behavior is claimed without testing.
- Automated tests inspect both charts and verify that their series use direct summary-cell references. Structural tests do not replace opening the workbook and testing it in Excel or WPS.

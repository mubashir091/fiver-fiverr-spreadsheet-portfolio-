
# E-Commerce Inventory Management Dashboard

A professional Excel-based inventory management solution designed to help small businesses monitor products, track stock levels, identify reorder requirements, and understand inventory value.

## Project Overview

Managing inventory manually can lead to stock shortages, unnecessary purchases, and poor visibility into product availability.

This workbook provides a structured system for organizing product information, monitoring inventory, and reviewing important business metrics through a management dashboard.

**This project uses fictional sample data for demonstration purposes.**

## Workbook Features

### 1. Product Catalogue
- Centralized product database
- Product IDs and SKU tracking
- Product categories and supplier information
- Unit prices and stock quantities
- Data validation for numerical entries
- Excel table formatting and filters

### 2. Inventory Tracker
- Automatic stock status calculations
- Reorder alerts based on stock thresholds
- Suggested order quantities
- Formula-based links to the product catalogue
- Conditional formatting for stock monitoring

### 3. Management Dashboard
- Total product count
- Total units in stock
- Products requiring reorder
- Estimated inventory value
- Product category breakdown
- Stock health summary
- Category performance chart

### Print and PDF Output
- Dashboard is set to one landscape A4 page, including its chart.
- Product Catalogue and Inventory Tracker print in landscape, fit to one page wide, with the title and column headings repeated on continuation pages.
- Instructions print on one landscape A4 page.
- The GitHub Actions workflow exports a PDF preview alongside the Excel workbook.
- If products are added after generation, update the table/formula ranges as described below and extend the relevant print area before printing so the new rows are included.

### 4. Instructions
- Workbook usage guidance
- Explanation of inventory calculations
- Instructions for updating product records
- Data quality recommendations

## Tools and Technologies

- Microsoft Excel
- Python
- OpenPyXL
- CSV data processing
- Excel formulas
- Conditional formatting
- Excel tables and charts
- GitHub Actions

## Automated Workbook Generation

The workbook is generated using a Python script.

The GitHub Actions workflow can:
1. Retrieve the project files.
2. Set up the Python environment.
3. Install required dependencies.
4. Generate the Excel workbook.
5. Save the generated workbook as a downloadable artifact.

The generated workbook and PDF preview are saved in `projects/ecommerce-data-management/output/` and are available as a downloadable GitHub Actions artifact. The project root does not contain the current generated files.

## Project Structure

ecommerce-data-management/
│
├── sample_data/
│   └── products.csv
│
├── output/
│   └── ecommerce_inventory_dashboard.xlsx
│
├── create_workbook.py
├── requirements.txt
└── README.md

## How to Use

1. Download the generated Excel workbook.
2. Open it in Microsoft Excel or a compatible spreadsheet application.
3. Review the Product Catalogue.
4. Monitor inventory using the Inventory Tracker.
5. Use the Dashboard to review business metrics.
6. Follow the Instructions sheet when updating the workbook.
7. To add new products, update the source CSV and regenerate the workbook so formulas and dashboard summaries include the new records.

## Business Value

This solution helps businesses:

- Organize product information.
- Monitor inventory more efficiently.
- Identify products that need replenishment.
- Review inventory value.
- Reduce repetitive manual calculations.
- Make more informed inventory decisions.

## Future Improvements

Potential extensions include:

- Sales tracking and revenue reporting.
- Purchase order management.
- Supplier performance analysis.
- Low-stock notifications.
- Advanced reporting and forecasting.
- Google Sheets integration.
- PDF reporting and export options.

## Project Information

**Project Type:** Business Spreadsheet Automation  
**Category:** E-Commerce / Inventory Management  
**Primary Output:** Excel Workbook  
**Automation:** Python and GitHub Actions  
**Data:** Fictional demonstration data

---

*Developed as part of a professional business spreadsheet and data management portfolio.*

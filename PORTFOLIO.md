# Professional Data & Spreadsheet Portfolio

I build organized business spreadsheets, clean and validate datasets, and turn raw information into practical reports and dashboards.

These are demonstration projects using fictional data. They show the types of reusable tools and client-specific deliverables that can be prepared; they are not presented as completed client engagements.

---

## 1. Customer Database Cleaning

A data-quality workflow for standardizing customer records and flagging questionable entries.

**Features**
- Text and email standardization.
- Exact duplicate detection.
- Missing and invalid field checks.
- Date normalization with ambiguous numeric dates flagged for confirmation rather than guessed.
- Separate raw, cleaned and validation data.
- Excel workbook, validation CSV and PDF reports.

**Project files**
- [Project README](projects/customer-database-cleaning/README.md)
- Latest generated Excel workbook, validation CSV and PDF reports: download the **customer-database-cleaning-files** artifact from [GitHub Actions](https://github.com/mubashir091/fiver-fiverr-spreadsheet-portfolio-/actions/workflows/generate-files.yml).

---

## 2. E-commerce Inventory Management

An inventory workbook for maintaining product records, monitoring stock and reviewing reorder needs.

**Features**
- Product catalogue and supplier details.
- Inventory tracker with formula-driven stock status.
- Suggested reorder quantities.
- Dashboard KPI cards, category summary and chart.
- Interactive category filter with an **All** reset option that updates the dashboard metrics.
- Instructions and structured tables.

**Project files**
- [Project README](projects/ecommerce-data-management/README.md)
- Latest generated Excel inventory dashboard and PDF print export: download the **ecommerce-data-management-files** artifact from [GitHub Actions](https://github.com/mubashir091/fiver-fiverr-spreadsheet-portfolio-/actions/workflows/generate-files.yml).

---

## 3. Sales Performance Dashboard

A sales reporting solution for revenue, profitability, products, categories, regions and sales representatives.

**Features**
- Revenue, cost, profit and margin calculations.
- Monthly sales trends.
- Product, category, regional and representative analysis.
- Dashboard KPIs and charts.
- Interactive filters in V2, each with an **All** reset option.
- PDF reports from V1 and V2.

**Project files**
- [Project README](projects/sales-performance-dashboard/README.md)
- [Sales Dashboard V1 workbook](projects/sales-performance-dashboard/sales_performance_dashboard.xlsx)
- Latest V2 workbook and PDF print export: download the **sales-performance-dashboard-files** artifact from [GitHub Actions](https://github.com/mubashir091/fiver-fiverr-spreadsheet-portfolio-/actions/workflows/generate-files.yml).
- [PDF sales report](projects/sales-performance-dashboard/sales_performance_dashboard.pdf)

---

## 4. Business Finance Manager V2

A 16-sheet small-business finance management workbook designed as a configurable starting point for business-specific workflows.

**Features**
- Editable business name, reporting year, currency code and categories.
- Live Reconciliation sheet comparing key registers, reports and Journal balances.
- Dashboard KPI cards, date/category filters and monthly charts.
- Transactions, double-entry journal and chart of accounts.
- Receivables, payables, bank statement matching and payroll estimates.
- Tax assumptions, inventory costing, monthly budget, profit and loss, cash flow.
- Generated PDF management report.

**Project files**
- [Project README](projects/business-finance-manager/README.md)
- The latest generated Excel workbook and PDF report are included in the **business-finance-manager-files** artifact from [GitHub Actions](https://github.com/mubashir091/fiver-fiverr-spreadsheet-portfolio-/actions/workflows/generate-files.yml).

**Important:** This is a management workbook, not a statutory accounting, payroll or tax filing engine. Client-specific rules and professional review are required.

---

## 5. Professional Small Business CRM

A macro-free, 12-sheet Excel CRM for managing leads, customers, contacts, deals, activities, follow-ups and sales targets.

**Features**
- Connected Leads, Customers and Contacts registers with fixed IDs and duplicate safeguards.
- Deals and pipeline tracking with stage probabilities and weighted forecasts.
- Activities, follow-up tasks and overdue-work monitoring.
- Dashboard with eight KPIs, four live Settings-linked filters, including **All** reset options for owner, lead source and deal stage, plus two charts.
- Sales targets, management reports, import staging and validation checks.
- Excel 2019+ compatible formulas; no VBA or external workbook links.

**Project files and generated workbook**
- [Project README](projects/professional-excel-crm/README.md)
- Run **Generate Selected Portfolio Project** and select **professional-excel-crm** or **all-projects**, then download the **professional-small-business-crm** artifact.
- The standalone [Build Integrated CRM Workbook](https://github.com/mubashir091/fiver-fiverr-spreadsheet-portfolio-/actions/workflows/build-crm-workbook.yml) workflow also generates and validates this workbook.

---
## Services Demonstrated

- Excel spreadsheet creation and formatting.
- Data entry, cleaning and organization.
- Data validation and duplicate detection.
- Inventory and customer database management.
- Sales reporting and dashboards.
- Business finance tracking.
- PDF reports and document formatting.
- Spreadsheet automation using Python.

## Work Approach

1. Confirm the client's workflow, input format and required outputs.
2. Inspect and preserve the original data.
3. Clean and validate without inventing missing information.
4. Configure the workbook for the client's categories and business rules.
5. Test calculations with sample and edge-case records.
6. Review the generated files and explain editable versus formula-driven areas.

## Quality and Privacy

- Flag uncertain or ambiguous values instead of silently guessing.
- Keep sample data fictional.
- Work from a separate copy for each client.
- Do not expose client-confidential data in a public repository or reuse it without permission.
- Document spreadsheet compatibility limitations.

---

[Return to repository README](README.md)


## Downloadable generated files

Run [Generate Selected Portfolio Project](https://github.com/mubashir091/fiver-fiverr-spreadsheet-portfolio-/actions/workflows/generate-files.yml) to create separate, freshly generated project artifacts. Download the matching artifact from the completed workflow run rather than relying on older workbook snapshots stored in the repository.

Select **all-projects** to generate all five projects and the **complete-portfolio-zip** artifact. The combined package contains the generated deliverables, source scripts, tests, sample data and documentation.

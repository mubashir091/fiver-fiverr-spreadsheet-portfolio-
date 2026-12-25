# Fiverr Spreadsheet & Data Management Portfolio

A collection of practical, reusable business spreadsheet and data-management projects built with Python, Excel, OpenPyXL, Pandas and ReportLab.

The portfolio demonstrates data cleaning, inventory operations, sales reporting and small-business finance workflows. Each project uses fictional sample data and is intended as a starting point for client-specific customization, not as a claim of prior client engagements.

## Featured Projects

| Project | Main deliverables | Highlights |
|---|---|---|
| [Customer Database Cleaning](projects/customer-database-cleaning/README.md) | Excel workbook, validation CSV, PDF reports | Standardization, duplicate detection, missing/invalid field checks, review flags |
| [E-commerce Data Management](projects/ecommerce-data-management/README.md) | Excel inventory workbook | Product catalogue, stock monitoring, reorder suggestions, dashboard and category chart |
| [Sales Performance Dashboard](projects/sales-performance-dashboard/README.md) | Excel dashboards V1/V2, PDF report | Revenue, profit, monthly trends, product, category, regional and representative analysis |
| [Business Finance Manager V2](projects/business-finance-manager/README.md) | Excel finance workbook, PDF management report | Transactions, journal, receivables, payables, budgets, cash flow, inventory and configurable setup |
| [Professional Small Business CRM](projects/professional-excel-crm/README.md) | Integrated Excel CRM workbook | Leads, customers, contacts, deals, activities, tasks, sales targets, dashboard and management reports |

## Reusable Client-Delivery Approach

A shared visual toolkit and structured worksheet-template library lives in `template/`. It provides reusable Dashboard, Data Entry, Report and Form foundations. Dashboard quality is a portfolio-wide requirement wherever a dashboard adds business value, including CRM and future Power BI work. Each dashboard must use meaningful KPIs, purposeful charts, readable composition, working filters/interactions where appropriate, and evidence-based insights. See [the design-system guide](template/DESIGN_SYSTEM.md).

The projects are being upgraded toward a consistent client-delivery standard:

- Editable business settings and configurable categories or workflows where appropriate.
- Clear separation of sample data, client inputs, calculations and reports.
- Reusable templates with documented input formats and capacity limits.
- Formula-driven dashboards and client-ready outputs.
- Validation checks and clear warnings for ambiguous or invalid input.
- Instructions explaining what clients can safely edit and which formula areas should be preserved.
- Compatibility notes for Excel and WPS where tested.

Client-specific business rules, tax requirements, branding and accounting policies must be confirmed before customization. The finance workbook is a management aid, not statutory accounting or tax advice.

The CRM has its own **Test CRM Foundation** workflow on the `crm-foundation` branch. It builds one integrated 12-sheet workbook and uploads a single `professional-small-business-crm` artifact. See [Professional Small Business CRM](projects/professional-excel-crm/README.md) for scope, limitations and test status.

## Automated Generation and Quality Checks

Open **Actions → Generate Selected Portfolio Project**, select one project or `all-projects`, then run the workflow.

The workflow:
1. Compiles the Python project files.
2. Runs project-specific calculation or input tests.
3. Generates the selected workbook and reports.
4. Checks that expected files exist and can be opened.
5. Checks expected workbook sheets and embedded charts.
6. Runs the detailed Business Finance Manager validator when that project is selected.
7. Uploads each project's deliverables as a separate artifact.
8. When all projects are generated, creates and uploads one combined complete-portfolio ZIP.

Pull requests also run the full four-project generation and validation workflow automatically.

A successful automated check verifies file generation and structural integrity. It does not replace visual review in Microsoft Excel or WPS on the target device.

## Services Demonstrated

- Excel spreadsheet creation, formatting and automation.
- Data cleaning, standardization and validation.
- Customer and product database organization.
- Inventory and reorder tracking.
- Sales analysis and KPI dashboards.
- Business finance tracking and management reports.
- PDF report generation and document formatting.

## Tools

Python, Pandas, OpenPyXL, ReportLab, CSV, Excel and GitHub Actions.

## Data and Privacy

All repository sample data is fictional. Never place confidential client data in public repositories or reuse a client's data, branding or documents for another client without permission. Work on a separate copy for each client.

## Project Status

The four current sample projects have passed the latest full automated generation and validation run, including Sales V2 formula recalculation and chart checks, detailed Business Finance validation, separate project artifacts and complete-portfolio ZIP packaging. The generated workbooks have been structurally checked; Sales V2 was also opened, recalculated and rendered with LibreOffice. Microsoft Excel remains the primary target, but a native Excel-app check is still separate from these automated checks. WPS Android chart rendering for Sales V2 is not confirmed.

For project details and current deliverable links, see the [Professional Portfolio](PORTFOLIO.md).

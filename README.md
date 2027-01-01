# Fiverr Spreadsheet & Data Management Portfolio

A collection of practical, reusable business spreadsheet and data-management projects built with Python, Excel, OpenPyXL, Pandas and ReportLab.

The portfolio demonstrates data cleaning, inventory operations, sales reporting, small-business finance and CRM workflows. Each project uses fictional sample data and is intended as a starting point for client-specific customization, not as a claim of prior client engagements.

## Featured Projects

| Project | Main deliverables | Highlights |
|---|---|---|
| [Customer Database Cleaning](projects/customer-database-cleaning/README.md) | Excel workbook, validation CSV, PDF reports | Standardization, duplicate detection, missing/invalid field checks, review flags |
| [E-commerce Data Management](projects/ecommerce-data-management/README.md) | Excel inventory workbook and PDF dashboard export | Product catalogue, stock monitoring, reorder suggestions, dashboard and category chart |
| [Sales Performance Dashboard](projects/sales-performance-dashboard/README.md) | Excel dashboards V1/V2, V1 and V2 PDF reports | Revenue, profit, monthly trends, product, category, regional and representative analysis |
| [Business Finance Manager V2](projects/business-finance-manager/README.md) | 16-sheet Excel finance workbook, PDF management report | Transactions, journal, receivables, payables, budgets, cash flow, inventory and configurable setup |
| [Professional Small Business CRM](projects/professional-excel-crm/README.md) | Integrated 12-sheet Excel CRM | Leads, customers, contacts, deals, activities, follow-ups, sales targets, dashboard, reports and import validation |

## Reusable Client-Delivery Approach

The projects are being upgraded toward a consistent client-delivery standard:

- Editable business settings and configurable categories or workflows where appropriate.
- Clear separation of sample data, client inputs, calculations and reports.
- Reusable templates with documented input formats and capacity limits.
- Formula-driven dashboards and client-ready outputs.
- Validation checks and clear warnings for ambiguous or invalid input.
- Instructions explaining what clients can safely edit and which formula areas should be preserved.
- Compatibility notes for Excel and WPS where tested.

Client-specific business rules, tax requirements, branding and accounting policies must be confirmed before customization. The finance workbook is a management aid, not statutory accounting or tax advice.


The Professional Small Business CRM has a dedicated **Build Integrated CRM Workbook** workflow. It generates and validates the single 12-sheet workbook, then publishes it as the `professional-small-business-crm` Actions artifact. See the CRM project README for workbook scope, limitations and the final verification record.

## Automated Generation and Quality Checks

Open **Actions → Generate Selected Portfolio Project**, select one project or `all-projects`, then run the workflow.

The workflow:
1. Compiles the Python project files.
2. Runs project-specific calculation or input tests.
3. Generates the selected workbook and reports.
4. Checks that expected files exist and can be opened.
5. Checks expected workbook sheets and embedded charts.
6. Runs the detailed Business Finance Manager validator when that project is selected.
7. Runs the CRM unit suite, builds the integrated workbook and validates its structure and formulas when CRM is selected.
8. Uploads each project's deliverables, including PDF exports where provided, as a separate artifact.
9. When all projects are generated, creates and uploads one combined complete-portfolio ZIP.

Pull requests run the full five-project generation and validation workflow automatically, including the CRM unit suite and integrated workbook build.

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

The repository contains five sample projects. The combined workflow now generates and validates all five, uploads each project's artifact, and packages the CRM source and generated workbook with the other four projects in the complete-portfolio ZIP. The four original projects have prior recorded automated validation; the CRM has its own final release verification record in its project README. The pull-request run for this integration will provide the first combined five-project verification. The generated workbooks have been structurally checked; Sales V2 was also opened, recalculated and rendered with LibreOffice. Microsoft Excel remains the primary target, but a native Excel-app check is still separate from these automated checks. WPS Android chart rendering for Sales V2 is not confirmed.

For project details and current deliverable links, see the [Professional Portfolio](PORTFOLIO.md).

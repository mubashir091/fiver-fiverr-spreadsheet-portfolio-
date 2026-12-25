# Professional Small Business CRM

An Excel-first, macro-free CRM workbook for small businesses. The integrated workbook is generated from Python/OpenPyXL and is designed for Microsoft Excel desktop and Excel for the web. WPS is a secondary target that must be tested separately.

## Current deliverable

The integrated workbook builder is:

- \`scripts/build_complete_crm.py\` — generates one workbook containing all 12 approved worksheets.
- \`scripts/validate_complete_crm.py\` — checks workbook structure, register tables, preassigned IDs, dashboard charts, validations and key formula cells.
- \`output/Professional_Small_Business_CRM.xlsx\` — generated output; the GitHub Actions artifact is the downloadable copy.

Run locally from this directory:

\`\`\`bash
python -m pip install openpyxl
python scripts/build_complete_crm.py
python scripts/validate_complete_crm.py
\`\`\`

Or open **Actions → Test CRM Foundation** on the \`crm-foundation\` branch. The workflow now builds and validates the integrated workbook and uploads one artifact named \`professional-small-business-crm\`, alongside the existing foundation review artifact.

## Workbook structure

Exactly 12 visible worksheets:

1. Dashboard
2. Leads
3. Customers
4. Contacts
5. Deals & Pipeline
6. Activities
7. Follow-ups & Tasks
8. Reports
9. Sales Targets
10. Import & Validation
11. Settings
12. Instructions

The workbook includes:
- Seven structured registers with Excel tables, filters and fixed capacities.
- Static preassigned IDs, avoiding volatile row-number-based ID formulas.
- Dropdowns for common workflow fields and date validation.
- Deal-stage probability and weighted forecast calculations.
- Lead/customer activity and follow-up summary formulas.
- Sales target actuals, attainment and remaining target calculations.
- Dashboard KPI cards and two charts.
- Management summaries, import staging checks, settings and operating instructions.
- Fictional starter records to demonstrate the connected registers.

## Approved product boundaries

- One integrated macro-free workbook; no Office Add-in, central API, hosted database or cloud synchronization.
- Direct entry in register tables; no Quick-entry Save button.
- Created Date, Last Updated Date and Last Completed Date are manually maintained.
- Excel desktop and Excel web are the primary intended clients. WPS is secondary.
- The workbook does not provide multi-user permissions, background notifications, email/SMS reminders or an Android app.

## ID limitation — read before use

IDs are preassigned static values within this workbook copy. They survive sorting and filtering, but an ordinary standalone workbook cannot guarantee permanent non-reuse across independently copied files or after a user clears an ID or deletes a row. Do not edit or clear IDs and do not delete register rows; retire records through status fields. If strict permanent identity, multi-user access or audit history is required, use a database-backed CRM rather than separate workbook copies.

## Capacity

| Register | Maximum rows |
|---|---:|
| Leads | 300 |
| Customers | 300 |
| Contacts | 500 |
| Deals & Pipeline | 500 |
| Activities | 1,000 |
| Follow-ups & Tasks | 500 |
| Sales Targets | 100 |

## Testing status

The integrated workbook passed GitHub Actions Test CRM Foundation run #502, including Python compilation, workbook generation, structural/formula validation, the existing CRM unit tests and the LibreOffice report-filter checks. The dedicated Build Integrated CRM Workbook run #13 also passed and published the single `professional-small-business-crm` artifact. A separate LibreOffice recalculation of the downloaded workbook returned zero formula errors and confirmed the dashboard, report, follow-up and Sales Target sample calculations. A native Microsoft Excel app check is still outstanding; automated and LibreOffice checks do not replace opening the delivered file in Excel and checking the dropdowns, formulas, filters, charts and print layout.

All sample names, emails and business figures are fictional. Do not put confidential client information in a public repository.

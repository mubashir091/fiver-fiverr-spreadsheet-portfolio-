# Professional Small Business CRM

An Excel-first, macro-free CRM workbook for small businesses. The integrated workbook is generated from Python and OpenPyXL. Microsoft Excel desktop and Excel for the web are the primary intended clients; WPS is a secondary target that still needs separate app testing.

## Current deliverable

- **scripts/build_complete_crm.py** generates one workbook containing all 12 approved worksheets.
- **scripts/validate_complete_crm.py** checks structure, tables, fixed-ID safeguards, formulas, sample KPIs, LibreOffice recalculation and edge cases.
- **output/Professional_Small_Business_CRM.xlsx** is the generated workbook. The dedicated GitHub Actions build publishes one artifact named **professional-small-business-crm**.

The dedicated **Build Integrated CRM Workbook** workflow builds, validates and uploads the single workbook. The **Test CRM Foundation** workflow runs compilation, integrated workbook validation and the focused Python unit tests; it no longer generates a large set of separate review workbooks.

For a local build, install Python's openpyxl package and LibreOffice Calc, then run:

    python scripts/build_complete_crm.py
    python scripts/validate_complete_crm.py

Run those commands from the projects/professional-excel-crm directory.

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
- Fixed preassigned IDs with duplicate-stop validation and red conditional-formatting warnings for duplicates pasted around validation.
- Dropdowns for common workflow fields and date validation.
- Deal-stage probability and weighted forecast calculations.
- Lead/customer activity and follow-up summary formulas.
- Sales target actuals, attainment and remaining-target calculations.
- Eight Dashboard KPIs, four live Settings-linked filters, a pipeline-by-stage chart and a lead-status-mix chart.
- KPI safeguards: Active Customers requires a populated identifying field; pipeline totals include only configured stages; Won Deal Value requires an Actual Close Date.
- Management summaries, import staging checks, settings and operating instructions.
- Fictional starter records to demonstrate the connected registers.

## ID handling — read before use

Every register row has a fixed preassigned ID. Do not edit, clear or reuse an ID, and do not delete physical register rows. To retire a record, clear only its non-ID fields and leave that ID reserved. Use a status field where one exists. Duplicate-ID validation blocks ordinary typed duplicates; red highlighting is the fallback warning if pasted data bypasses validation.

Relationship dropdowns contain the reserved ID sequence, including IDs for unused rows. Before selecting a linked ID, confirm that the related record has actually been entered.

IDs remain fixed within this workbook copy. A standalone workbook cannot guarantee global non-reuse across separate copies, shared users or independently maintained files. For permanent identity, multi-user permissions or an audit history, a database-backed CRM is required.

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

## Product boundaries

- This workbook artifact is the current macro-free Excel release. An Office Add-in and central record database are separate future architecture work and are not implemented in this workbook; do not advertise them as available until built and tested. The workbook by itself does not provide cloud synchronization or multi-user permissions.
- Direct entry in register tables; no Quick-entry Save button.
- Created Date, Last Updated Date and Last Completed Date are manually maintained.
- Import & Validation is a staging/review sheet; accepted rows are copied manually into registers.
- No multi-user permissions, background notifications, email/SMS reminders or Android app.

## Testing status

Final release verification (27 December 2026): the checked workbook contains 12 worksheets, 3,265 formulas, 25 defined names, 8 tables and 2 Dashboard charts. Structural and formula checks found no `#REF!` formulas, external workbook links or VBA. A LibreOffice open/recalculation and PDF layout review passed with both charts present.

The user also completed manual Excel checks: all four Dashboard filters and combined filters; Reports and Sales Targets calculations; Import & Validation staging formulas; duplicate-email prevention within Leads, Customers and Contacts; and the intended allowance for the same email in Leads and Customers when a lead is converted. Saving, closing and reopening the workbook preserved dropdowns and validations without a workbook-repair warning. WPS has not been separately verified.

All sample names, emails and business figures are fictional. Do not put confidential client information in a public repository. Do not put confidential client information in a public repository.

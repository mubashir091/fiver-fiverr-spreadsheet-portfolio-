# Small Business CRM — Excel-First

An expandable, client-customizable CRM workbook for small businesses. This project is being developed in independently tested stages. All demonstration records must be fictional.

## Approved workbook structure

The first release contains exactly these 11 worksheets:

1. Dashboard
2. Leads
3. Customers
4. Deals & Pipeline
5. Activities
6. Follow-ups & Tasks
7. Sales Targets
8. Reports
9. Import & Validation
10. Settings
11. Instructions

Do not add a separate Companies worksheet. Company information belongs in the relevant Leads and Customers records.

## Design principles

- Excel is the primary compatibility target; test WPS as a secondary target where practical.
- Build a reusable client-delivery product, not a one-off demonstration workbook.
- Keep the system expandable without unnecessary complexity or enterprise-CRM overbuilding.
- Client-provided workflows, fields, branding, examples and layout requirements take priority over internal defaults.
- Include useful reusable templates as components of the relevant CRM worksheets; do not inflate the worksheet count with separate template sheets.
- Use fictional sample data only. Keep client data separate and confidential.
- Clearly distinguish editable inputs, calculated fields, protected formula areas and instructions.
- Provide useful dashboards and reports that update from the underlying records; do not add decorative or unnecessary interactivity.

## Approved record identity and relationship rules — Part B1

- Leads, Customers, Deals, Activities and Tasks use distinct permanent text IDs (for example, LEAD-0001, CUST-0001, DEAL-0001, ACT-0001 and TASK-0001).
- IDs must not depend on worksheet row numbers, sorting or filtering.
- Never reuse deleted or archived IDs.
- Imports must preserve valid existing IDs, reject duplicate IDs and never silently overwrite existing records.
- Lead conversion creates or links a Customer record while retaining the original Lead ID and conversion history.
- Existing Deals and Activities must remain traceable to the original Lead and, where applicable, the resulting Customer.
- Duplicate checks use normalized email and phone as strong matches; name plus company is a possible-match review, not an automatic rejection.
- Track Last Contact Date, Next Follow-up Date and Last Updated Date as distinct concepts.
- Import validation must check required fields, dates, duplicate IDs, duplicate contact details and linked-record integrity, with an actionable import report.

## Useful template components

Include practical components within the relevant worksheets: lead-entry layout, customer profile fields, deal pipeline tracker, activity log, follow-up/task tracker, sales target tracker, import template and report layouts. The Dashboard is an integral CRM worksheet, not a separate standalone template.

## Development and quality gates

Build in small stages. For each stage:
1. Define expected behaviour and acceptance checks.
2. Implement only that stage.
3. Run focused tests and inspect generated workbook output.
4. Check regressions and connected-sheet effects before proceeding.

After all stages, run a complete workbook audit covering formulas, validations, relationships, data-entry behaviour, dashboard/report outputs, print layouts, instructions and Excel compatibility.

Do not claim a feature is verified until the relevant test or inspection has actually passed.

## Scope notes

This is a practical small-business CRM, not a complete enterprise CRM platform. Avoid unnecessary integrations, macros, external services or complex infrastructure unless a demonstrated client need justifies them.

## Implementation location

The approved product specifications and decisions live in `projects/customer-relationship-management/`. The Python implementation package, shared foundation modules, workbook generators and automated tests live in `projects/professional-excel-crm/`. The implementation must follow the approved specifications. See [the modular architecture and foundation plan](specs/00-modular-architecture.md).

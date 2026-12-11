# CRM Stage 1 — Leads Worksheet Specification

Status: Draft implementation specification based on the approved CRM plan and Part B1 identity rules.

## Purpose

The Leads sheet is the central place to capture and qualify potential customers before conversion. It must support sorting, filtering, follow-up visibility, duplicate review and conversion to Customers without losing history.

## Table structure and column order

Use one Excel Table for the lead register, with a single header row and filters. Keep one lead per row.

| Order | Column | Type | Entry / calculation | Rules |
|---:|---|---|---|---|
| 1 | Lead ID | Permanent text ID | System allocated | Required, unique, immutable; format LEAD-0001. Never based on row number. |
| 2 | Date Added | Date | Default to entry date; editable only for legitimate backdating/import | Required; valid date. |
| 3 | First Name | Text | User entry | Required. |
| 4 | Last Name | Text | User entry | Required. |
| 5 | Job Title | Text | User entry | Optional. |
| 6 | Company | Text | User entry | Optional; no separate Companies sheet. |
| 7 | Email | Text | User entry | Optional; normalize for duplicate checks. |
| 8 | Phone | Text | User entry | Optional; store as text to preserve +, leading zeroes and country codes. Normalize for duplicate checks. |
| 9 | Website | Text / URL | User entry | Optional. |
| 10 | Lead Source | Dropdown | Settings list | Examples: Website, Referral, Social Media, Email, Phone, Event, Other. Client can customize. |
| 11 | Lead Owner | Dropdown / text | Settings-managed owner list | Optional if a solo-user workflow; configurable. |
| 12 | Status | Dropdown | Controlled list | New, Contacted, Qualified, Unqualified, Converted, Lost. |
| 13 | Priority | Dropdown | Controlled list | High, Medium, Low. |
| 14 | Estimated Value | Currency | User entry | Optional; non-negative; currency format follows Settings. |
| 15 | Qualification Notes | Text | User entry | Optional; concise reason / needs / fit. |
| 16 | Last Contact Date | Date | Derived from completed Activities | Do not manually overwrite; blank when no completed contact activity exists. |
| 17 | Next Follow-up Date | Date | Derived from open linked Tasks | Earliest due date among relevant open tasks; blank if none. |
| 18 | Customer ID | Permanent text ID | Set during conversion | Blank until converted; must link to an existing Customer. |
| 19 | Conversion Date | Date | Set during conversion | Blank until converted. |
| 20 | Lost Reason | Dropdown / text | User entry when Status = Lost | Required for Lost; options configurable, with Other / notes. |
| 21 | Last Updated Date | Date | System-maintained | Update on meaningful record edits; not changed by sorting/filtering or recalculation alone. |

## Status and workflow rules

- New: captured but not yet meaningfully contacted.
- Contacted: at least one contact attempt has occurred; activity history remains in Activities.
- Qualified: meets the business's configured qualification criteria and may proceed to a deal or customer conversion.
- Unqualified: reviewed and not a current fit; keep the record for history and reporting.
- Converted: linked to a Customer record with Customer ID and Conversion Date.
- Lost: no longer being pursued; Lost Reason is required.
- A status change must not delete the lead or its related Activities, Tasks or Deals.
- Do not automatically convert a lead merely because its status is set to Qualified.
- Conversion should be a controlled workflow that creates or links the Customer and preserves the Lead ID. If a matching Customer already exists, prompt for review/linking rather than silently creating a duplicate.

## Relationships

- Activities link to Lead ID and may also link to Customer ID after conversion.
- Follow-up Tasks link to Lead ID and may also link to Customer ID after conversion.
- Deals may link to Lead ID before conversion and retain that Lead ID after conversion; set Customer ID when applicable.
- Customer ID must never be fabricated from a row number or copied from Lead ID.
- A converted lead remains visible in Leads and is not moved or deleted.

## Validation and duplicate review

- Lead ID is required and unique. Imported duplicate IDs are rejected.
- First Name and Last Name are required.
- Date Added must be a valid date.
- Estimated Value must be blank or a valid non-negative number.
- Status, Priority and Lead Source must use configured lists.
- Lost Reason is required when Status is Lost.
- Converted status requires a valid Customer ID and Conversion Date; non-converted status should not have a conversion date.
- Email matching is case-insensitive and ignores surrounding spaces.
- Phone matching uses a normalized comparison while preserving the original displayed value.
- Same normalized email or phone is a strong duplicate warning.
- Same contact name plus company is a possible-match warning for manual review, not automatic rejection.
- Missing email or phone alone is not a duplicate.
- Never silently overwrite an existing lead during import.

## Usability and presentation

- Freeze the header row and the identifying columns where practical.
- Enable table filters and sensible column widths; wrap long notes.
- Visually distinguish editable inputs from calculated / system-maintained columns.
- Use conditional formatting for overdue follow-up visibility only where it is meaningful; the actual task status and due date remain the source of truth.
- Include a compact Lead Entry area or clearly formatted first-entry row pattern within this worksheet; do not create a separate template worksheet.
- Keep the main register suitable for real client data and larger lists; avoid merged cells inside the data table.
- Protect formula/system-maintained columns without blocking ordinary data entry, filtering or sorting. Any protection design must be tested in Excel.

## Acceptance checks before this sheet is considered complete

1. New leads receive unique permanent IDs that do not change after sorting or filtering.
2. Required-field, date, dropdown and non-negative value validation works.
3. Duplicate email / phone warnings and name-plus-company review flags behave as specified.
4. Last Contact Date follows the latest completed linked contact Activity.
5. Next Follow-up Date follows the earliest due open linked Task and ignores completed/cancelled tasks.
6. Converting a lead creates or links a Customer, retains the Lead ID and records Customer ID and Conversion Date.
7. Related Activities, Tasks and Deals remain traceable after conversion.
8. Lost requires a reason; Converted requires a valid customer link and conversion date.
9. Sorting, filtering, row additions and imports do not break formulas, IDs or relationships.
10. The sheet remains usable in Excel; secondary WPS checks are recorded separately.

## Dependencies

- Settings: dropdown lists, owners, currency and configurable client values.
- Customers: customer ID allocation and conversion link.
- Activities: completed contact dates.
- Follow-ups & Tasks: open task due dates.
- Deals & Pipeline: linked lead/customer references.
- Import & Validation: duplicate, required-field and relationship checks.

Do not implement cross-sheet formulas until the dependent sheet structures and relationship rules are defined. This specification defines expected behaviour; it is not yet evidence that the workbook implementation has passed these checks.

# CRM Stage 1 — Leads Worksheet Specification

Status: Revised draft implementation specification based on the approved CRM plan and Part B1 identity rules.

## Purpose

The Leads sheet is the central place to capture and qualify potential customers before conversion. It must support reliable data entry, sorting, filtering, follow-up visibility, duplicate review and conversion to Customers without losing history.

A lead may represent a known individual, a company whose contact person is not yet known, or both. Do not force users to invent a contact name just to save a legitimate company lead.

## Table structure and column order

Use one Excel Table for the lead register, with a single header row and filters. Keep one lead per row. Retain this column order unless implementation testing identifies a concrete usability or relationship issue.

| Order | Column | Type | Entry / calculation | Rules |
|---:|---|---|---|---|
| 1 | Lead ID | Permanent text ID | Controlled system allocation | Required, unique, immutable; format LEAD-0001. Never based on row number. |
| 2 | Date Added | Date | Default to entry date; editable only for legitimate backdating/import | Required; valid date. |
| 3 | First Name | Text | User entry | Optional individually; may be used with Last Name or alone when that is the known name. |
| 4 | Last Name | Text | User entry | Optional individually; may be used with First Name or alone when that is the known name. |
| 5 | Job Title | Text | User entry | Optional. |
| 6 | Company | Text | User entry | Optional individually; no separate Companies sheet. At least one of First Name, Last Name or Company must be provided. |
| 7 | Email | Text | User entry | Optional; trim surrounding spaces and normalize case for duplicate checks. |
| 8 | Phone | Text | User entry | Optional; store as text to preserve +, leading zeroes and country codes. Normalize for duplicate checks. |
| 9 | Website | Text / URL | User entry | Optional; perform a basic format check and flag likely mistakes without rejecting unusual but legitimate URLs. |
| 10 | Lead Source | Dropdown | Settings list | Examples: Website, Referral, Social Media, Email, Phone, Event, Other. Client can customize. |
| 11 | Lead Owner | Dropdown / text | Settings-managed owner list | Optional if a solo-user workflow; configurable. |
| 12 | Status | Dropdown | Controlled list | New, Contacted, Qualified, Unqualified, Converted, Lost. |
| 13 | Priority | Dropdown | Controlled list | High, Medium, Low. |
| 14 | Estimated Value | Currency | User entry | Optional; non-negative; currency format follows Settings. |
| 15 | Qualification Notes | Text | User entry | Optional; concise reason / needs / fit. |
| 16 | Last Contact Date | Date | Derived from completed contact Activities | Do not manually overwrite; latest completed contact activity date; blank when none exists. |
| 17 | Next Follow-up Date | Date | Derived from linked open Tasks | Earliest due date among relevant open tasks; includes overdue open tasks; blank if no qualifying task has a due date. |
| 18 | Customer ID | Permanent text ID | Set during conversion | Blank until converted; must link to an existing Customer. |
| 19 | Conversion Date | Date | Set during conversion | Blank until converted. |
| 20 | Lost Reason | Dropdown / text | User entry when Status = Lost | Required for Lost; configurable reason list with Other / notes. |
| 21 | Last Updated Date | Date | System-maintained | Update on meaningful record edits; not changed by sorting/filtering or recalculation alone. |

## Status and workflow rules

- New: captured but not yet meaningfully contacted.
- Contacted: at least one contact attempt has occurred; activity history remains in Activities.
- Qualified: meets the business's configured qualification criteria and may proceed to a deal or customer conversion.
- Unqualified: reviewed and not a current fit; keep the record for history and reporting.
- Converted: linked to a Customer record with Customer ID and Conversion Date.
- Lost: no longer being pursued; Lost Reason is required.

### Status transition safeguards

- Normal progression is New → Contacted → Qualified → Converted, with Unqualified or Lost available when appropriate.
- A lead may move from New or Contacted to Qualified, Unqualified or Lost when the business decision warrants it.
- Unqualified and Lost leads may be reopened to New or Contacted when follow-up resumes; retain the prior notes and activity history.
- Converted is normally a terminal status. Correcting an accidental conversion must use a controlled correction process that checks and repairs the Customer and related-record links; do not simply change the dropdown and leave orphaned records.
- A lead cannot be both Lost and Converted. Converted requires a valid Customer ID and Conversion Date; Lost requires a Lost Reason and must not retain conversion fields.
- Changing a status must never delete the lead or its related Activities, Tasks or Deals.
- Do not automatically convert a lead merely because its status is set to Qualified. Conversion is a separate controlled action.

### Lead conversion and duplicate-customer handling

1. Before creating a Customer, check for a strong or possible match in Customers using the shared duplicate rules.
2. If a likely existing Customer is found, show the match for user review. The user may link the lead to that Customer or cancel and investigate; never silently create a second Customer or silently merge records.
3. If no suitable Customer exists, create a new Customer with its own permanent Customer ID.
4. Set the original Lead's status to Converted and write the linked Customer ID and Conversion Date back to the original Lead.
5. Preserve the Lead row, Lead ID, original details, notes and activity history.
6. Keep existing Deals, Activities and Tasks linked to their original Lead ID. Add the Customer ID to those records where applicable, without replacing or deleting the Lead ID.
7. A conversion must be treated as one controlled operation: if any required step fails, show the problem and do not leave the record appearing fully converted with incomplete links.

## Relationships

- Activities link to Lead ID and may also link to Customer ID after conversion.
- Follow-up Tasks link to Lead ID and may also link to Customer ID after conversion.
- Deals may link to Lead ID before conversion and retain that Lead ID after conversion; set Customer ID when applicable.
- Customer ID must never be fabricated from a row number or copied from Lead ID.
- A converted lead remains visible in Leads and is not moved or deleted.
- The Customer sheet stores the current customer profile; it is not a replacement for the Lead's original qualification record or for the separate Activities, Tasks and Deals registers.

## Validation and duplicate review

### Required fields and data quality

- Lead ID is required, unique and immutable. Imported duplicate IDs are rejected.
- At least one of First Name, Last Name or Company must be provided. A company-only lead is valid; a partial contact name is valid when it is all that is known.
- Date Added must be a valid date.
- Estimated Value must be blank or a valid non-negative number.
- Status, Priority and Lead Source must use configured lists.
- Lost Reason is required when Status is Lost.
- Converted status requires a valid Customer ID and Conversion Date. Non-converted statuses must not retain conversion fields.
- Email receives a basic format check (for example, a plausible local part and domain). Trim spaces and normalize case for matching. Do not reject an address solely because it uses an unfamiliar but potentially valid format; flag it for review where uncertain.
- Website receives a basic URL check. Flag likely formatting problems rather than blocking unusual but legitimate business URLs.
- Phone is stored as text. Use a normalized comparison value for matching while preserving the original displayed number.

### Duplicate rules

- Same normalized email or same normalized phone is a strong duplicate warning.
- Same contact name plus company is a possible-match warning for manual review, not automatic rejection.
- Company-only records with the same company name are possible matches, not automatically the same lead; one company may have multiple opportunities or contacts.
- Missing email or phone alone is not a duplicate.
- A duplicate warning must identify the suspected matching record so the user can compare it.
- Do not silently merge, overwrite or reject an existing lead because of a possible match. The user must review the match and choose whether to continue, link or cancel.
- Never silently overwrite an existing lead during import.

## ID allocation and record integrity

- IDs are permanent text values allocated from a controlled sequence, for example LEAD-0001, LEAD-0002 and so on.
- The next ID must be allocated from a persistent counter or equivalent controlled allocator, not calculated from the current row number, sort order, visible row count or maximum ID in a filtered view.
- Once issued, an ID is never reused, including after a record is deleted or archived. If a record is removed from active use, retain an audit/archive record or otherwise preserve the issued-ID history.
- Imported valid IDs may be preserved. Duplicate IDs must be blocked and reported. Imported records without IDs must receive new IDs through the same allocator.
- The implementation must write the allocated ID as a fixed value. It must not be a volatile or row-dependent formula that changes when rows move.
- The exact allocation mechanism (for example, a protected counter plus a controlled new-record action) will be selected during workbook architecture and tested in Excel. Do not claim automatic allocation until that mechanism is implemented and verified.

## Date calculation rules

- Last Contact Date is the latest date among completed linked Activities classified as contact attempts or completed contacts. Future, planned, cancelled or incomplete Activities do not count.
- Next Follow-up Date is the earliest due date among linked Tasks that are still open. Include overdue open tasks because they still require attention.
- Exclude completed and cancelled Tasks. Exclude open Tasks with no due date from the date calculation, but keep them visible in the Tasks sheet for users to correct.
- If several open Tasks share the earliest due date, show that date once; task details remain in Follow-ups & Tasks.
- These dates are calculated summaries, not editable source fields. The Activities and Follow-ups & Tasks sheets remain the source of truth.
- Last Updated Date changes only when meaningful lead data is edited, not because a formula recalculates or a user sorts/filters the table.

## Usability and presentation

- Use a compact, clearly labelled Lead Entry area for adding a lead, with the main register kept as a separate, standard Excel Table on the same worksheet. The entry area must not be inserted as merged cells inside the table.
- The entry area must explain that a contact name, company, or both may be entered, and should make the minimum required information clear.
- Keep the main register suitable for real client data and larger lists; avoid merged cells inside the data table.
- Freeze the table header and, where practical, the Lead ID and key identifying columns without freezing so much of the sheet that normal browsing becomes awkward.
- Enable table filters, sensible column widths and wrapped notes. Keep dates, phone numbers and IDs in suitable formats.
- Visually distinguish editable inputs from calculated / system-maintained columns using the shared workbook style system.
- Use conditional formatting for meaningful states such as overdue follow-up, Lost and Converted. Formatting must support, not replace, the actual status and task data.
- Protect formula/system-maintained columns without blocking ordinary data entry, filtering or sorting. Test the chosen protection approach in Excel, including table expansion and sort/filter behaviour.
- Do not rely on macros or features that have not been approved and tested. If the selected ID allocation or entry workflow requires automation, document the requirement and provide a safe fallback before implementation.

## Acceptance checks before this sheet is considered complete

1. A company-only lead can be saved without inventing a contact name; a record with no name and no company is blocked.
2. Partial contact names and complete contact names are accepted when the minimum identity rule is met.
3. New leads receive unique permanent IDs that do not change after sorting, filtering, row insertion or deletion.
4. Imported valid IDs are preserved; duplicate IDs are blocked and reported; records without IDs receive new IDs without reusing previously issued IDs.
5. Required-field, date, dropdown, URL/email warning and non-negative value checks behave as specified.
6. Duplicate email / phone warnings and name-plus-company or company-only possible-match reviews identify the matching record and do not silently merge or overwrite it.
7. Last Contact Date follows the latest completed linked contact Activity and ignores planned, incomplete or cancelled Activities.
8. Next Follow-up Date follows the earliest due open linked Task, includes overdue open Tasks, and ignores completed/cancelled tasks and undated tasks.
9. Conversion either links a reviewed existing Customer or creates a new one, retains the Lead ID, records Customer ID and Conversion Date, and does not leave incomplete relationships if an operation fails.
10. Existing Deals, Activities and Tasks remain traceable by Lead ID and gain the Customer ID where applicable after conversion.
11. Lost requires a reason; Converted requires a valid customer link and conversion date; conflicting status combinations are prevented or clearly flagged.
12. Reopening Unqualified or Lost leads preserves the prior record and history; accidental conversion correction follows the controlled correction process.
13. Sorting, filtering, row additions and imports do not break formulas, IDs or relationships; protected columns do not block normal use.
14. The sheet remains usable in Excel; secondary WPS checks are recorded separately.

## Dependencies

- Settings: dropdown lists, owners, currency, persistent ID counter / allocation configuration and configurable client values.
- Customers: customer ID allocation, duplicate review and conversion link.
- Activities: activity types, completion status and completed contact dates.
- Follow-ups & Tasks: task statuses and due dates.
- Deals & Pipeline: linked lead/customer references.
- Import & Validation: duplicate, required-field, ID and relationship checks.

Do not implement cross-sheet formulas until the dependent sheet structures and relationship rules are defined. This specification defines expected behaviour; it is not evidence that the workbook implementation has passed these checks.

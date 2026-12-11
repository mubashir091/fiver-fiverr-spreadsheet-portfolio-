# CRM Stage 2 — Customers Worksheet Specification

Status: Draft implementation specification aligned with the approved CRM plan, Part B1 identity rules and the Leads worksheet specification.

## Purpose

The Customers sheet is the current master register of people and businesses that have become customers. It stores each customer's current profile and status. It must support direct customer creation, controlled lead conversion, duplicate review, reliable links to Deals, Activities and Tasks, and practical sorting and filtering.

Do not create a separate Companies worksheet. A business customer and its known contact details belong in one customer record. A business may be recorded even when its contact person is not yet known.

## Table structure and column order

Use one standard Excel Table for the customer register, with one customer per row and filters. Keep any customer-entry form or profile layout outside the table on the same worksheet.

| Order | Column | Type | Entry / calculation | Rules |
|---:|---|---|---|---|
| 1 | Customer ID | Permanent text ID | Controlled system allocation | Required, unique and immutable; format CUST-0001. Never based on row number. |
| 2 | Date Added | Date | Default to entry date; editable for legitimate backdating/import | Required valid date; records when the customer record was created in this CRM. |
| 3 | Origin Lead ID | Permanent text ID | Set during first lead conversion; otherwise blank | Optional reference to the lead that first created the customer. Must reference an existing Lead when populated. It is not a list of every related lead. |
| 4 | First Name | Text | User entry / conversion | Optional for Business customers when the contact is unknown; required for Individual customers unless Last Name alone is genuinely all that is known. |
| 5 | Last Name | Text | User entry / conversion | Optional individually; may be used alone when that is the known name. |
| 6 | Job Title | Text | User entry | Optional; title of the main contact, not the business. |
| 7 | Company | Text | User entry / conversion | Required for Business customers; optional for Individual customers. No separate Companies sheet. |
| 8 | Customer Type | Dropdown | Settings list | Individual or Business. Required; controls the minimum identity checks. |
| 9 | Email | Text | User entry / conversion | Optional; trim spaces and normalize case for duplicate checks. |
| 10 | Phone | Text | User entry / conversion | Optional; store as text to preserve +, leading zeroes and country codes. Normalize only for matching. |
| 11 | Website | Text / URL | User entry | Optional; flag likely formatting problems without rejecting unusual but legitimate URLs. |
| 12 | Customer Since | Date | Default to conversion date or direct-entry date | Required valid date; represents the start of the customer relationship. Preserve a legitimate earlier date during import or migration. |
| 13 | Customer Status | Dropdown | Settings list | Active, Inactive or On Hold. Required; client-configurable if needed. |
| 14 | Customer Owner | Dropdown / text | Settings-managed owner list | Optional for solo users; configurable. |
| 15 | Last Contact Date | Date | Derived from completed contact Activities | Latest completed linked contact activity; blank when none exists. |
| 16 | Next Follow-up Date | Date | Derived from linked open Tasks | Earliest due date among open linked tasks, including overdue tasks; blank when none qualifies. |
| 17 | Customer Notes | Text | User entry | Optional current-profile or relationship notes. Keep detailed interaction history in Activities, not here. |
| 18 | Last Updated Date | Date | System-maintained | Changes on meaningful customer-profile edits; not because of sorting, filtering or formula recalculation alone. |

## Customer creation and lead conversion

Customers may be created in two ways:

1. **Lead conversion:** A user converts a Lead through the controlled conversion process defined in the Leads specification. The new Customer receives its own permanent Customer ID. The Origin Lead ID records the first lead that created the customer.
2. **Direct creation:** A user adds an existing customer who was not previously tracked as a Lead. Origin Lead ID remains blank.

### Conversion and shared-customer rules

- Before creating a Customer from a Lead, check existing Customers for strong and possible matches using the duplicate rules below.
- If a suitable Customer already exists, let the user review and link the Lead to that Customer, or cancel. Never silently create a duplicate or merge records.
- When a Lead is linked to an existing Customer, do not replace the Customer's established profile automatically with the Lead's values. Show conflicting or missing values for review; the user chooses what, if anything, to update.
- When a new Customer is created from a Lead, carry across the available relevant name, company, job title, email, phone and website values. Do not invent missing details.
- Keep the original Lead row and Lead ID. The Lead stores the resulting Customer ID and Conversion Date.
- A Customer may be related to more than one Lead. Each related Lead keeps its own Lead ID and stores the same Customer ID. Origin Lead ID is only the first lead that created the Customer; it is not intended to contain every related Lead ID.
- Existing Deals, Activities and Tasks keep their original Lead ID and gain the Customer ID where applicable. Do not replace or erase historical Lead references.
- Conversion must be handled as one controlled operation. If a required step fails, report the issue and do not leave a Lead marked Converted with incomplete links.

## Customer identity, status and validation

### Minimum identity rules

- Customer Type is required and must be Individual or Business.
- For an Individual customer, at least one of First Name or Last Name must be present.
- For a Business customer, Company is required. A contact name may be blank when unknown.
- Do not require an email address or phone number simply to create a valid customer.
- Customer ID is required, unique and immutable. Date Added and Customer Since must be valid dates.
- Customer Status must use the configured list.
- Website receives a basic URL check. Flag likely mistakes for review rather than blocking unusual but legitimate URLs.
- Email receives a basic plausibility check. Trim spaces and normalize case for matching; flag uncertain formats rather than rejecting unfamiliar but potentially valid addresses.
- Phone is stored as text. Preserve the displayed value and use a normalized comparison value only for duplicate detection.
- Do not add address, tax, billing, credit-limit or payment terms fields to the first release by default. Add them only when a clear client workflow requires them.

### Customer status meanings

- **Active:** Current customer relationship; normal business activity may continue.
- **Inactive:** No current activity is expected, but retain the customer and its history.
- **On Hold:** Relationship or work is temporarily paused; retain the record and history.

Changing a Customer's status must not delete or disable its historical Deals, Activities or Tasks. Do not automatically mark a customer Inactive merely because no recent activity exists; show inactivity through reporting so the user can decide.

## Duplicate detection and review

- Same normalized email or same normalized phone as another Customer is a strong duplicate warning.
- Same contact name plus company is a possible-match warning for manual review, not automatic rejection.
- Same company name alone is a possible match only. A business may have multiple contacts or separate customer records when the business workflow requires them.
- During Lead conversion, compare against both existing Customers and relevant Lead records. A Lead that already links to a Customer must not create another Customer.
- Missing email or phone alone is not a duplicate.
- Warnings must identify the suspected matching record so the user can compare it.
- Do not silently merge, overwrite or reject a record based only on a possible match. Let the user review and choose whether to continue, link or cancel.
- Never silently overwrite an existing Customer during import.

## Relationships and source-of-truth rules

- Customer ID is the permanent key used to connect Deals, Activities, Tasks and related Leads.
- Leads retain their own Lead IDs after conversion and store Customer ID as the link to the current customer profile.
- Deals may link to a Lead before conversion and retain that Lead ID afterward; they also store Customer ID when applicable.
- Activities and Tasks may link to a Lead, a Customer, or both when the interaction relates to a converted Lead. Do not create duplicate activity or task records merely because a Lead is converted.
- Customer profile details belong in Customers. Detailed interaction history belongs in Activities; task details belong in Follow-ups & Tasks; opportunity details belong in Deals & Pipeline.
- Origin Lead ID is an optional historical reference, not the relationship mechanism for all Leads. The Leads table's Customer ID field is the authoritative way to find every Lead associated with a Customer.
- A Customer must not be deleted while linked records exist. Use an approved inactive/archive process that preserves the Customer ID and all relationships.

## Date calculation rules

- Last Contact Date is the latest date among completed linked Activities classified as contact attempts or completed contacts. Planned, future, cancelled or incomplete Activities do not count.
- Next Follow-up Date is the earliest due date among linked Tasks that are still open. Include overdue open tasks because they still require attention.
- Exclude completed and cancelled Tasks. Exclude open Tasks with no due date from the date calculation, but keep them visible in Follow-ups & Tasks for correction.
- If multiple open Tasks share the earliest due date, show that date once; task details remain in the Tasks sheet.
- Activities and Follow-ups & Tasks are the source of truth. These dates are calculated summaries, not manually editable Customer fields.
- Last Updated Date changes only when meaningful customer-profile data is edited, not because a formula recalculates or a user sorts/filters the table.

## Usability and presentation

- Provide a compact Customer Entry / Profile area outside the main register, on the same worksheet. It must make the Individual versus Business minimum identity rules clear.
- Keep the register as a standard Excel Table. Do not place merged cells inside the table.
- Enable filters, sensible column widths, wrapped notes and appropriate date, phone and ID formats.
- Freeze the table header and, where practical, Customer ID and key identifying columns without freezing so much of the sheet that normal browsing becomes awkward.
- Visually distinguish editable inputs from calculated and system-maintained columns using the shared workbook style system.
- Use conditional formatting for meaningful states such as Active, Inactive, On Hold and overdue follow-up. Formatting must not replace the underlying status or task data.
- Protect calculated/system-maintained columns without blocking normal data entry, filtering or sorting. Test table expansion and sort/filter behaviour in Excel.
- Do not rely on unapproved macros or untested automation. If Customer ID allocation or controlled conversion requires automation, document the requirement and provide a safe fallback before implementation.

## Import rules

- Preserve valid existing Customer IDs during import; reject and report duplicate IDs.
- Imported records without IDs receive new IDs through the same persistent allocator used for direct entry.
- Validate Customer Type, minimum identity fields, dates, status values, email/phone formats and Origin Lead ID references.
- Check duplicate email/phone and possible name/company matches against existing Customers and relevant Leads.
- Do not silently overwrite existing profiles. Present conflicting values for review.
- Report accepted, rejected and flagged rows with actionable reasons. An import must not leave broken Lead, Deal, Activity or Task references.

## Acceptance checks before this sheet is considered complete

1. A Business customer can be created with a Company and no contact name; a Business customer without a Company is blocked.
2. An Individual customer requires at least one name field; a valid partial name is accepted.
3. Email and phone may both be blank; neither is falsely treated as a duplicate merely because it is missing.
4. New Customers receive unique permanent IDs that do not change after sorting, filtering, row insertion or deletion.
5. Imported valid IDs are preserved; duplicate IDs are blocked and reported; new IDs are allocated without reusing previously issued IDs.
6. Directly created Customers may have a blank Origin Lead ID; a converted Customer records the first originating Lead ID.
7. Lead conversion can link to a reviewed existing Customer or create a new one, preserves the Lead and its history, and does not leave incomplete relationships after failure.
8. Multiple Leads can link to one Customer without losing their distinct Lead IDs; Origin Lead ID is not mistaken for a complete list of related Leads.
9. Strong duplicate warnings, possible-match reviews and cross-checks during conversion identify the suspected record without silent merge or overwrite.
10. Customer Status and Customer Type accept only configured values; changing status does not remove linked history.
11. Last Contact Date follows the latest completed linked contact Activity and ignores planned, incomplete or cancelled Activities.
12. Next Follow-up Date follows the earliest due open linked Task, includes overdue tasks, and ignores completed/cancelled and undated tasks.
13. Last Updated Date changes only on meaningful profile edits.
14. Imports validate IDs, identity fields, dates, statuses and linked references, and produce an actionable accepted/rejected/flagged report.
15. Sorting, filtering, table expansion and ordinary data entry do not break IDs, formulas or relationships; protected fields do not block normal use.
16. The sheet remains usable in Excel; secondary WPS checks are recorded separately.

## Dependencies

- **Settings:** Customer Type and Customer Status lists, owner list, persistent Customer ID counter, currency/date conventions and other configurable values.
- **Leads:** Lead ID, Customer ID and Conversion Date; controlled conversion and duplicate review.
- **Deals & Pipeline:** Customer ID and optional Lead ID references.
- **Activities:** Customer ID and completed contact activity types/statuses.
- **Follow-ups & Tasks:** Customer ID and task status/due-date rules.
- **Import & Validation:** ID, required-field, duplicate and relationship checks.
- **Reports and Dashboard:** customer counts/status, linked activity, follow-up and conversion reporting.

Do not implement cross-sheet formulas until the dependent sheet structures and relationship rules are defined. This specification defines expected behaviour; it is not evidence that workbook implementation has passed these checks.

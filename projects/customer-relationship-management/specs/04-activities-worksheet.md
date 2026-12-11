# CRM Stage 4 — Activities Worksheet Specification

Status: Draft implementation specification aligned with the approved CRM plan and the Leads, Customers, and Deals & Pipeline specifications.

## Purpose

The Activities sheet is the chronological interaction history for the CRM. It records what happened with a Lead, Customer or Deal, when it happened, who handled it, and the outcome.

Activities are historical interaction records and a source of truth for Last Contact Date. They are not a replacement for Follow-ups & Tasks: an Activity records an interaction or event; a Task records work that someone still needs to do.

Examples include calls, emails, meetings, demonstrations, proposal presentations, customer visits and important internal notes.

## Table structure and column order

Use one standard Excel Table for the activity register, with one activity per row and filters. Keep any Activity Entry area outside the table on the same worksheet.

| Order | Column | Type | Entry / calculation | Rules |
|---:|---|---|---|---|
| 1 | Activity ID | Permanent text ID | Controlled system allocation | Required, unique and immutable; approved format ACT-0001. Never based on row number. |
| 2 | Activity Date | Date | User entry; default to current date for a new completed activity | Required valid date; represents when the interaction occurred or is scheduled. |
| 3 | Activity Time | Time | User entry | Optional; use the workbook's configured time format. |
| 4 | Activity Type | Dropdown | Settings-managed list | Required; examples: Call, Email, Meeting, Demo, Proposal Sent, Customer Visit, Message, Note, Other. |
| 5 | Subject | Text | User entry | Required; concise description of the interaction. |
| 6 | Activity Details | Long text | User entry | Optional; useful context, discussion summary or outcome details. Avoid repeating full customer profile information. |
| 7 | Activity Status | Dropdown | Settings-managed list | Required; default values: Completed, Planned, Cancelled. |
| 8 | Direction | Dropdown | User entry | Optional; Inbound, Outbound, Internal or Not Applicable. Configurable where useful. |
| 9 | Outcome | Dropdown / text | User entry | Optional for Planned or Cancelled; recommended for Completed contact activities. Values managed in Settings, with Other / notes. |
| 10 | Lead ID | Permanent text ID | User selection / linked from related record | Optional; if populated, must reference an existing Lead. Preserve after conversion. |
| 11 | Customer ID | Permanent text ID | User selection / linked from related record | Optional; if populated, must reference an existing Customer. May be added after Lead conversion without replacing Lead ID. |
| 12 | Deal ID | Permanent text ID | User selection / linked from related record | Optional; if populated, must reference an existing Deal. |
| 13 | Task ID | Permanent text ID | User selection / linked from related record | Optional; links the Activity to the Follow-up Task it completes or relates to. Must reference an existing Task and have consistent Lead, Customer and Deal links. Task ID alone does not satisfy the required CRM-record link. |
| 14 | Contact Person | Text | User entry | Optional; name of the person spoken to when different from the main record name. This is descriptive text, not a separate contact record. |
| 15 | Activity Owner | Dropdown / text | Settings-managed owner list | Optional for a solo-user workflow; configurable. |
| 16 | Duration (Minutes) | Whole number | User entry | Optional; non-negative whole number. Do not require a duration for email, message or note activities. |
| 17 | Created Date | Date | Fixed value captured at record creation | Required valid date; records when the Activity row was first created, not when it occurred. Must not be a TODAY()/NOW() formula that changes later. |
| 18 | Last Updated Date | Date | Fixed value updated through the controlled update workflow | Required valid date; records the latest known edit date. Must not use a volatile TODAY()/NOW() formula. Direct Excel edits without an approved helper require manual updating; do not claim automatic edit tracking. |

## Activity types and status rules

### Default Activity Types

- **Call** — phone or voice conversation.
- **Email** — email sent or received.
- **Meeting** — scheduled or completed business meeting.
- **Demo** — product or service demonstration.
- **Proposal Sent** — proposal, quotation or offer delivered.
- **Customer Visit** — in-person visit.
- **Message** — business message through another channel.
- **Note** — important internal note or record update.
- **Other** — another activity type defined by the user.

The Activity Type list must be editable through Settings. Settings should also identify whether each type counts as a contact for Last Contact Date calculations. For example, a completed Call, Email, Meeting or Customer Visit normally counts as contact; an internal Note normally does not. Clients may adjust this mapping to their workflow.

### Activity Status

- **Completed:** The interaction or event has taken place. This is the normal status for recording historical activity.
- **Planned:** The activity is scheduled but has not happened. It must not count as a completed contact or update Last Contact Date.
- **Cancelled:** The planned activity did not take place. It must not count as a completed contact or update Last Contact Date.

A future action that needs an owner, due date, priority or completion tracking should normally be recorded in Follow-ups & Tasks. Planned Activities may be used for a scheduled meeting or appointment when the user wants it shown in the interaction timeline. Do not create duplicate Tasks and Activities for the same event unless each record serves a distinct purpose.

### Status safeguards

- A Completed Activity must not have a future Activity Date unless the user is recording a legitimate imported or corrected historical record; flag future-dated completed entries for review.
- A Planned Activity should normally have a current or future Activity Date; flag a past-dated Planned entry for review.
- A Cancelled Activity remains in the history for audit and must not be deleted merely because it did not occur.
- Changing a Planned Activity to Completed should make it eligible for Last Contact Date only if its Activity Type is configured to count as contact.
- Changing a Completed Activity to Cancelled or correcting its date/type must recalculate linked Last Contact Date summaries.
- Do not use Activity Status to represent a Deal stage or Lead/Customer status. Those values belong to their own worksheets.

## Record linking and relationship rules

An Activity must be linked to at least one valid CRM record: Lead ID, Customer ID or Deal ID. Task ID is an additional traceability link, not a substitute for a Lead, Customer or Deal link.

- An Activity may link to a Lead before conversion. Keep its Lead ID after conversion.
- After Lead conversion, add the resulting Customer ID to the existing Activity where applicable. Do not create a second Activity merely to reflect the new Customer relationship.
- An Activity may link directly to a Customer when no Lead exists.
- An Activity may link to a Deal and also to its related Lead and/or Customer.
- If a Deal ID is populated, any Lead ID and Customer ID also populated on that Activity must agree with the Deal's own relationships. Flag mismatches; do not silently replace IDs.
- If Task ID is populated, it must reference an existing Task. Any Lead ID, Customer ID or Deal ID shared by the Activity and Task must agree. Where the Task is linked to a CRM record, the Activity must not point to a conflicting record. Task ID remains optional.
- If both Lead ID and Customer ID are populated, they must represent a valid relationship. For a converted Lead, the Lead's Customer ID must match the Activity's Customer ID.
- One Lead, Customer or Deal may have many Activities. Multiple Activities are expected and must never be rejected as duplicates solely because they refer to the same record.
- A single Activity may relate to a Lead and its converted Customer and a Deal, where all links are valid.
- Do not fabricate missing IDs or infer a Customer ID from a Lead ID.
- If a linked record is marked Inactive, Lost or Closed, retain its historical Activities. Do not remove history or block legitimate historical corrections.

## Last Contact Date calculation

Activities are the source of truth for the Last Contact Date shown on Leads and Customers.

- A qualifying contact Activity must have Activity Status = Completed.
- Its Activity Type must be configured in Settings as counting as contact.
- Its Activity Date is used for the date calculation.
- Planned and Cancelled Activities are excluded.
- Completed internal Notes or other non-contact types are excluded unless the client explicitly configures them as contact.
- The Last Contact Date for a Lead is the latest qualifying Activity Date linked to that Lead ID.
- The Last Contact Date for a Customer is the latest qualifying Activity Date linked to that Customer ID.
- After Lead conversion, an Activity retaining only the Lead ID contributes to the Lead's Last Contact Date. Once the Customer ID is added through the controlled conversion process, it also contributes to the Customer's Last Contact Date.
- A Deal-linked Activity contributes to a Lead or Customer Last Contact Date only when the corresponding Lead ID or Customer ID is also populated and valid. Do not infer those links from Deal ID for this summary.
- If no qualifying Activity exists, Last Contact Date remains blank.
- These are calculated summary fields on Leads and Customers; users must not type over them.
- Correcting or cancelling an Activity must cause affected summaries to recalculate. Do not leave stale dates.

## Duplicate review

- Repeated interactions with the same Lead, Customer or Deal are valid.
- Two calls or emails on the same date are not automatically duplicates.
- A possible duplicate warning may be raised when the same related record, Activity Date, Activity Type and normalized Subject match an existing Activity.
- A possible match is a review warning, not automatic rejection. The user may intentionally record repeated contact.
- Imported duplicate Activity IDs must be blocked and reported.
- Never silently merge, overwrite or delete an Activity based only on a possible duplicate warning.

## Validation and data quality

- Activity ID is required, unique and immutable.
- Activity Date, Activity Type, Subject and Activity Status are required.
- At least one valid Lead ID, Customer ID or Deal ID is required.
- All populated IDs (Lead ID, Customer ID, Deal ID and optional Task ID) must exist in their respective source tables.
- If multiple related IDs are supplied, the relationship must be consistent across Leads, Customers, Deals and the linked Task.
- Activity Type and Activity Status must use configured values.
- Direction must use the configured list when enabled.
- Duration must be blank or a non-negative whole number.
- Activity Date, Created Date and Last Updated Date must be valid dates; Activity Time must be a valid time when supplied.
- Created Date must be retained as a fixed value. Last Updated Date must be on or after Created Date and refreshed by the controlled update workflow when a record is edited. Direct spreadsheet edits cannot reliably auto-stamp a date without macros or approved automation; otherwise the user must update it manually.
- Outcome is recommended for Completed contact Activities and may be required by a client-configured activity type, but should not be forced for every Note or non-contact entry.
- Planned and Cancelled Activities must not update Last Contact Date.
- Invalid or missing relationship IDs must be flagged and excluded from affected summary calculations until corrected.
- Do not silently discard an Activity because its related Lead or Customer later becomes inactive or its Deal closes.

## Relationships with other worksheets

- **Leads:** Lead ID links interaction history to the prospect. Completed qualifying contact Activities drive Last Contact Date.
- **Customers:** Customer ID links interaction history to the current customer profile. Completed qualifying contact Activities drive Last Contact Date.
- **Deals & Pipeline:** Deal ID connects an interaction to a specific opportunity. Stage changes and important deal decisions should be traceable as Activities when useful.
- **Follow-ups & Tasks:** Tasks hold future actions, owners, due dates, priority and completion status. Activity Task ID optionally links an interaction to the Task it completes or relates to. Stage 5 must decide whether each Task also stores an optional Completed Activity ID; avoid requiring duplicate two-way entry if one reliable link is sufficient.
- **Reports and Dashboard:** Activity counts, completed contact volume, activity types, owner activity and contact recency may be summarized. Planned and Cancelled Activities must be separated from completed activity counts.
- **Settings:** configurable Activity Types, whether each type counts as contact, Activity Status values, Direction values, Outcome values, owner list and persistent Activity ID counter.
- **Privacy:** Activity Details and Outcome notes must contain only information necessary for business follow-up. Never store passwords, payment-card details, authentication codes or other credentials. Avoid unnecessary sensitive personal information and follow the client's data-handling and retention requirements.

## Usability and presentation

- Provide a compact Activity Entry area outside the register, on the same worksheet. Make the required link to at least one Lead, Customer or Deal clear.
- Keep the activity register as a standard Excel Table; do not use merged cells inside it.
- Enable filters and sensible column widths; wrap Subject and Activity Details.
- Use suitable formats for IDs, dates, time and duration.
- Keep Created Date and Last Updated Date as fixed date values, not volatile formulas.
- Freeze the table header and, where practical, Activity ID and Activity Date without making horizontal browsing difficult.
- Visually distinguish editable fields from calculated/system-maintained fields using the shared workbook style system.
- Use conditional formatting to distinguish Completed, Planned and Cancelled entries and highlight missing or invalid links. Formatting must not replace actual status values or validation.
- Keep newest activities easy to find through a useful default sort/view, but never reorder source records in a way that breaks IDs or linked data.
- Protect system-maintained fields without blocking normal data entry, filtering or sorting.
- Test table expansion, sorting, filtering, date calculations and cross-sheet summaries in Excel. Record WPS compatibility separately.
- Do not rely on unapproved macros or untested automation.
- Allocate permanent Activity IDs through the shared persistent ID service or an approved controlled entry/import helper that reserves the next unused ID and writes it as a value. Never derive IDs from row numbers or volatile formulas. If users add records directly in Excel without the helper, provide and test a documented safe manual ID-allocation procedure; never reuse retired IDs.
- Capture Created Date as a fixed value when a record is committed through the controlled entry/import workflow. Update Last Updated Date through that workflow on edits. Direct Excel edits without an approved helper require a manual Last Updated Date update; do not imply that ordinary macro-free formulas can reliably detect every edit.

## Import rules

- Preserve valid existing Activity IDs during import; reject and report duplicate IDs.
- Allocate new IDs through the same persistent allocator used for direct entry.
- Validate required fields, dates, time, Activity Type, Status, Direction, Duration and all populated relationship IDs.
- Check possible duplicates using related record, date, type and normalized Subject, but do not silently reject or merge them.
- Do not silently overwrite existing Activities or silently repair mismatched Lead, Customer or Deal links.
- Produce an actionable report of accepted, rejected and flagged rows. An import must not leave broken references or misleading Last Contact Date summaries.

## Acceptance checks before this sheet is considered complete

1. A Completed Activity can be recorded against a Lead, a Customer or a Deal.
2. An Activity may optionally link to a valid Task ID; the Task relationship is checked for consistency and Task ID alone cannot satisfy the required CRM-record link.
3. Created Date is stored as a fixed value and does not change when the workbook recalculates.
4. Last Updated Date is refreshed by the approved update workflow; direct edits without that helper are documented as requiring a manual date update.
5. Activity IDs are permanent values allocated through the shared persistent allocator or documented safe fallback, never through row-derived or volatile formulas.
6. Activity Details and Outcome notes follow the privacy rule: no credentials or payment-card details, and no unnecessary sensitive personal information.
7. An Activity without at least one valid Lead ID, Customer ID or Deal ID is blocked.
8. A Lead-linked Activity retains its Lead ID after conversion and can receive the correct Customer ID without creating a duplicate Activity.
9. Activities linked to multiple records are accepted only when Lead, Customer and Deal relationships agree.
10. One Lead, Customer or Deal can have many Activities without false duplicate rejection.
11. New Activities receive unique permanent IDs that remain unchanged after sorting, filtering, row insertion and deletion.
12. Imported valid IDs are preserved; duplicate IDs are blocked and reported; new IDs are allocated without reusing retired IDs.
13. Activity Types, contact-count mapping, Status, Direction and Outcome lists can be customized through Settings without rewriting worksheet-generation code.
14. Completed contact Activities update the correct Lead and Customer Last Contact Date summaries.
15. Planned, Cancelled and non-contact Activities do not update Last Contact Date.
16. Correcting or cancelling the latest qualifying Activity recalculates the Last Contact Date to the next latest qualifying Activity, or blank if none remains.
17. Activities with invalid linked IDs or mismatched relationships are flagged and excluded from affected summaries until corrected.
18. Possible duplicates are flagged for review but are not silently merged, overwritten or rejected.
19. Planned and Cancelled Activities remain visible in history and are excluded from completed activity reporting.
20. Duration, date, time, type, status and direction validations work without blocking legitimate optional values.
21. Sorting, filtering, table expansion and ordinary data entry do not break IDs, relationships or summary formulas; protected fields do not block normal use.
22. The sheet remains usable in Excel; secondary WPS checks are recorded separately.

## Dependencies

- **Settings:** configurable Activity Types and their contact-count flag, Status, Direction, Outcome, owner list, time/date conventions and persistent Activity ID counter.
- **Leads:** Lead ID validation and Last Contact Date summary.
- **Customers:** Customer ID validation, Lead conversion relationship and Last Contact Date summary.
- **Deals & Pipeline:** Deal ID validation and consistency checks against linked Lead and Customer IDs.
- **Follow-ups & Tasks:** future-action tracking remains separate from historical Activity records; do not duplicate tasks as completed interactions.
- **Import & Validation:** ID, required-field, duplicate and relationship checks.
- **Reports and Dashboard:** activity volumes and completed contact measures must distinguish Completed, Planned and Cancelled records.
- **Modular CRM foundation:** activity fields, validation rules, activity-type metadata and contact-count mapping must be represented in shared schema/configuration modules rather than duplicated as hard-coded values in worksheet-generation code. Client-customizable Activity Types, status values, outcomes and owners must be driven from Settings/configuration. Task relationship validation and fixed-date/ID allocation must use shared services rather than worksheet-specific hard-coded logic.

Do not implement cross-sheet formulas until dependent sheet structures and relationship rules are defined. This specification defines expected behaviour; it is not evidence that workbook implementation has passed these checks.

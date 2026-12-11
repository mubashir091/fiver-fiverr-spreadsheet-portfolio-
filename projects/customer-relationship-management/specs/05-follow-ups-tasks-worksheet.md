# CRM Stage 5 — Follow-ups & Tasks Worksheet Specification

Status: Draft implementation specification aligned with the approved CRM plan and Stages 1–4.

## Purpose

The Follow-ups & Tasks sheet is the action register for work that still needs to be done. It tracks ownership, due dates, priority, progress and completion. It is separate from Activities, which records interactions and events that have happened (or scheduled meetings the user explicitly wants on the activity timeline).

Examples:
- “Call the lead on Friday” is an open Task.
- After the call, record the conversation in Activities and link its Task ID to the original Task.
- Mark the Task Completed when the action is finished. The Activity records what happened; the Task records whether the planned action was completed.

The sheet must support reliable follow-up visibility, lead/customer/deal relationships, sorting, filtering, imports and client customization without becoming a full project-management system.

## Table structure and column order

Use one standard Excel Table for the task register, with one task per row. Keep any Task Entry area outside the table on the same worksheet. Retain this column order unless implementation testing identifies a concrete usability or relationship issue.

| Order | Column | Type | Entry / calculation | Rules |
|---:|---|---|---|---|
| 1 | Task ID | Permanent text ID | Controlled system allocation | Required, unique and immutable; format TASK-0001. Never based on row number. |
| 2 | Task Title | Text | User entry | Required; concise action-oriented description. |
| 3 | Task Details | Long text | User entry | Optional; instructions, context or expected result. |
| 4 | Task Type | Dropdown | Settings-managed list | Required; examples: Follow-up, Call, Email, Meeting Preparation, Send Proposal, Internal Action, Other. Client-customizable. |
| 5 | Task Status | Dropdown | User entry / controlled workflow | Required; default values: To Do, In Progress, Waiting, Completed, Cancelled. |
| 6 | Priority | Dropdown | User entry | Required; default values: High, Medium, Low. Client-customizable. |
| 7 | Created Date | Date | Fixed value captured at record creation | Required valid date; must not be a volatile TODAY()/NOW() formula. |
| 8 | Due Date | Date | User entry | Optional; valid date when supplied. An undated open Task remains visible but must be flagged because it cannot appear in date-based follow-up views. |
| 9 | Due Time | Time | User entry | Optional; only meaningful when Due Date is supplied. |
| 10 | Assigned To | Dropdown / text | Settings-managed owner list | Required for multi-user workflows; may be optional for a configured solo-user workflow. |
| 11 | Lead ID | Permanent text ID | User selection / linked from related record | Optional individually; if populated, must reference an existing Lead. Preserve after conversion. |
| 12 | Customer ID | Permanent text ID | User selection / linked from related record | Optional individually; if populated, must reference an existing Customer. May be added after Lead conversion without replacing Lead ID. |
| 13 | Deal ID | Permanent text ID | User selection / linked from related record | Optional; if populated, must reference an existing Deal and agree with any Lead/Customer links. |
| 14 | Completion Activity ID | Permanent text ID | Optional link to the Activity documenting completion | If populated, must reference an existing Completed Activity whose Task ID points back to this Task. It is the designated completion record, not the only Activity that may relate to the Task. |
| 15 | Last Completed Date | Date | Fixed value set when the Task is completed | Blank until first completion; records the most recent completion date if a Task is later reopened and completed again. Must not be a volatile formula. |
| 16 | Completion Notes | Text | User entry | Optional; short result or reason for completion/cancellation. Detailed interaction notes belong in Activities. |
| 17 | Reminder Date | Date | User entry | Optional; an internal planning date only. Do not imply that a notification will be sent unless a separately approved reminder mechanism is implemented and tested. |
| 18 | Last Updated Date | Date | Fixed value updated through the controlled update workflow | Required valid date; updated on meaningful edits, not sorting/filtering or recalculation alone. Direct edits without an approved helper require manual updating. |

## Task types and configuration

Default Task Types:
- **Follow-up** — a future contact or check-in that should contribute to Next Follow-up Date.
- **Call** — a planned call or call-related action.
- **Email** — an email that needs to be drafted, sent or checked.
- **Meeting Preparation** — preparation required before a meeting.
- **Send Proposal** — prepare or send a proposal/quotation.
- **Internal Action** — an internal business action not necessarily involving customer contact.
- **Other** — a client-defined task type.

Settings must allow each Task Type to be configured with an explicit **Include in Next Follow-up Date** flag. This prevents internal actions, meeting preparation or unrelated work from incorrectly appearing as customer follow-up dates. The default Follow-up, Call, Email and Send Proposal types may be configured to count when they relate to a Lead or Customer; clients can change the mapping.

Task Types, status values, priority values and owner lists must be driven by shared configuration/Settings, not hard-coded independently in worksheet-generation code.

## Status and workflow rules

- **To Do:** created and not yet started.
- **In Progress:** work has started but is not complete.
- **Waiting:** blocked or waiting for a response, approval or external event. It remains open and must remain visible.
- **Completed:** the required action has been finished.
- **Cancelled:** the action is no longer required. Keep the record for history; do not delete it simply because it was cancelled.

Rules:
- To Do, In Progress and Waiting are open statuses.
- Completed and Cancelled are closed statuses.
- Overdue is a calculated condition, not a Task Status. An open Task with Due Date earlier than the current date is overdue. A Task due today is due today, not overdue.
- A Task may move between open statuses without losing its original Created Date or Task ID.
- A Completed Task may be reopened to To Do, In Progress or Waiting when additional work is genuinely required. Preserve its prior Last Completed Date, Completion Activity ID and completion notes as the most recent completion history; do not erase the linked Activity.
- If a reopened Task is completed again, update Last Completed Date to the new completion date and update Completion Activity ID only when a new designated completion Activity is supplied.
- A Cancelled Task may be reopened through a normal status change, retaining its history.
- Do not automatically complete a Task merely because an Activity is linked to it. The user must confirm the Task status.
- Do not automatically cancel or delete Tasks when a Lead, Customer or Deal becomes Lost, Inactive or Closed. Retain history and let the user review outstanding work.
- Completion Notes are useful but should not be mandatory for every Task. A client may configure a completion reason requirement for selected Task Types or cancellation reasons.

## Activity relationship — Stage 4 connection

Use a controlled, traceable relationship between Tasks and Activities:

1. The Activity sheet's optional Task ID links an Activity to the Task it relates to. Multiple Activities may reference the same Task, for example an attempted call followed by a successful call.
2. This Task sheet's optional Completion Activity ID identifies one designated Activity that documents the Task's completion.
3. When Completion Activity ID is populated, that Activity must have Activity Status = Completed and its Task ID must equal this Task's Task ID.
4. The Activity's Lead ID, Customer ID and Deal ID must not conflict with the corresponding Task links. If both records contain the same relationship field, the values must agree. A Task linked to a converted Lead may contain both the original Lead ID and its resulting Customer ID.
5. A Task may be completed without a Completion Activity ID when the work does not require a customer interaction (for example, an internal preparation task). Do not create a meaningless Activity merely to satisfy a link.
6. If an Activity is created for the action, record it in Activities and set its Task ID. Do not duplicate the Activity's detailed notes in Completion Notes.
7. If the designated Completion Activity is corrected, cancelled or deleted through an approved correction process, flag the Task's broken Completion Activity ID for review. Do not silently clear or replace the reference.

The Activity Task ID relationship is many Activities to one Task. The Task's Completion Activity ID is a single optional pointer to the designated completion record; it does not limit the number of related Activities.

## CRM record relationships

A Task should link to at least one valid CRM record: Lead ID, Customer ID or Deal ID. However, a Task whose configured Task Type is **Internal Action** may be saved without a CRM-record link; do not force users to invent a Lead, Customer or Deal just to record legitimate internal work. Other Task Types require at least one valid CRM-record link. Internal-only Tasks remain simple action records and do not contribute to Lead/Customer follow-up summaries.

- A Task may link to a Lead before conversion and must retain its Lead ID after conversion.
- After Lead conversion, add the resulting Customer ID to the Task where applicable. Do not replace the Lead ID.
- A Task may link directly to a Customer when no Lead exists.
- A Task may link to a Deal and also to its related Lead and/or Customer.
- If Deal ID is populated, any Lead ID and Customer ID also populated must agree with that Deal's relationships.
- If both Lead ID and Customer ID are populated, they must represent a valid conversion relationship.
- One Lead, Customer or Deal may have many Tasks. Repeated follow-ups are expected and must not be rejected as duplicates solely because they refer to the same CRM record.
- A single Task may relate to a Lead and its converted Customer and a Deal when all links are valid.
- Do not fabricate missing IDs or infer a Customer ID from a Lead ID.
- If a linked record becomes Inactive, Lost or Closed, retain the Task and its historical links. Flag open Tasks for review where appropriate, but do not silently remove them.

## Due dates, reminders and follow-up summaries

### Due dates and overdue logic
- Due Date is optional so users can record a legitimate action before agreeing a date.
- Open Tasks without a Due Date remain in the task register and must be flagged as **Date Needed** or equivalent. They are excluded from date-based Next Follow-up Date calculations until a date is entered.
- A Task is overdue only when Status is To Do, In Progress or Waiting and Due Date is earlier than the workbook's current date.
- A Task due on the current date is shown as Due Today.
- Completed and Cancelled Tasks are never overdue.
- Due Time is optional and must not be used without a Due Date.
- Store dates as actual date values, not text strings.

### Reminder Date
- Reminder Date is a planning field, not a notification service.
- It may be earlier than, equal to or later than Due Date; if it is later than Due Date, flag it for review rather than silently changing it.
- Do not claim the workbook sends alerts, emails, push notifications or calendar events unless a separate approved integration is implemented and tested.

### Next Follow-up Date on Leads and Customers
- The Tasks sheet is the source of truth for Next Follow-up Date summaries on Leads and Customers.
- A qualifying Task must have an open status (To Do, In Progress or Waiting), a valid Due Date, and a Task Type configured in Settings to count as a follow-up.
- The Task must have a valid Lead ID and/or Customer ID matching the record whose summary is being calculated. A Deal-only Task does not contribute to a Lead/Customer summary unless the corresponding Lead ID or Customer ID is also explicitly populated and valid.
- The Next Follow-up Date is the earliest Due Date among qualifying Tasks linked to that Lead or Customer.
- Include overdue open Tasks because they still require attention.
- Exclude Completed and Cancelled Tasks, undated Tasks and Task Types configured not to count as follow-ups.
- If several qualifying Tasks share the earliest Due Date, show the date once; task details remain in this sheet.
- Correcting a Task's status, due date, Task Type or relationship must recalculate affected summaries. Do not leave stale dates.
- These summary dates are calculated fields on Leads and Customers; users must not type over them.

## Duplicate review and data quality

- Task ID is required, unique and immutable. Imported duplicate Task IDs must be blocked and reported.
- Repeated Tasks for the same Lead, Customer or Deal are valid. Two follow-ups on the same date are not automatically duplicates.
- A possible duplicate warning may be raised when the same related record, normalized Task Title and Due Date match an existing open Task. This is a review warning, not automatic rejection.
- The warning must identify the suspected matching Task. The user may keep both if they represent distinct actions.
- Never silently merge, overwrite or delete a Task based only on a possible duplicate warning.
- Task Title, Task Type, Task Status, Priority and Created Date are required.
- At least one valid Lead ID, Customer ID or Deal ID is required for every Task Type except Internal Action. Internal Action Tasks may have no CRM-record link; if links are supplied, they must still be valid and consistent.
- All populated Lead, Customer and Deal IDs must exist and their relationships must agree.
- Completion Activity ID, when supplied, must exist, be Completed, point back to this Task through Activity Task ID and have consistent CRM links.
- Due Date, Due Time and Reminder Date must be valid when supplied. Due Time requires Due Date.
- Last Completed Date must be blank before first completion and a valid date on/after Created Date once completed. When a Task is reopened, preserve its most recent completion date as history.
- Last Updated Date must be a valid date on/after Created Date and refreshed through the controlled update workflow when the record is edited.
- Task Status, Priority, Task Type and Assigned To must use configured values when dropdowns are enabled.
- Invalid or missing relationship IDs must be flagged and excluded from affected follow-up summaries until corrected.
- Do not block a legitimate Task merely because its linked Lead, Customer or Deal is now inactive, lost or closed.

## ID allocation and fixed-date rules

- Task IDs use the shared permanent text ID system, for example TASK-0001, TASK-0002 and so on.
- Allocate IDs through a shared persistent ID service or approved controlled entry/import helper backed by a monotonic sequence counter and a durable issued-ID registry. Write each issued ID as a fixed value.
- The sequence counter and issued-ID registry must be stored independently of the visible task rows, so sorting, filtering, deletion, archiving or removing the highest-numbered Task cannot make an issued ID available again.
- Never derive IDs from row numbers, sort order, visible row count, filtered views or a scan of currently visible rows alone.
- Never reuse an ID, including after cancellation, deletion or archiving. Preserve issued-ID history in the durable registry.
- Imported valid Task IDs may be preserved. Duplicate IDs must be blocked and reported. Imported rows without IDs receive new IDs through the same allocator.
- Created Date is captured as a fixed value when the record is committed through the controlled entry/import workflow.
- Last Completed Date is captured as a fixed value when the Task is marked Completed, not as a TODAY() formula that changes later.
- Last Updated Date is refreshed through the controlled update workflow on meaningful edits. Direct Excel edits without an approved helper require manual updating; do not claim ordinary macro-free formulas can reliably detect every edit.
- The current foundation helper that chooses the next ID by scanning existing IDs is not sufficient by itself to guarantee that deleted or erased highest-numbered IDs are never reused. The modular architecture must add and test a persistent counter/issued-ID registry before claiming this guarantee.
- The exact implementation mechanism will be selected in the modular architecture and tested in Excel. Do not claim automatic ID allocation or timestamping until it has been implemented and verified.

## Usability and presentation

- Provide a compact Task Entry area outside the register on the same worksheet. Make the required link to at least one Lead, Customer or Deal clear.
- Keep the register as a standard Excel Table with filters; do not use merged cells inside it.
- Provide useful views or filter guidance for Open Tasks, Overdue, Due Today, Upcoming, Waiting, Completed and Cancelled. These may be table filters or formula-driven summary areas; do not create unnecessary extra sheets.
- Use conditional formatting to distinguish open/closed statuses, overdue Tasks, due-today Tasks, missing due dates and high priority. Formatting must support actual status/date data, not replace it.
- Keep Task Title and key dates easy to scan. Wrap Task Details and Completion Notes.
- Freeze the table header and, where practical, Task ID and Task Title without making horizontal browsing difficult.
- Use appropriate formats for IDs, dates and time.
- Visually distinguish editable inputs from calculated/system-maintained fields using the shared workbook style system.
- Protect formula/system-maintained fields only if protection does not block normal data entry, filtering, sorting or table expansion. Test in Excel.
- Do not rely on macros or untested automation. Any controlled entry/update helper must have a safe documented fallback.
- Keep the sheet focused on CRM follow-ups, not a general project-management board.

## Import rules

- Preserve valid existing Task IDs during import; reject and report duplicate IDs.
- Allocate new IDs through the same persistent allocator used for direct entry.
- Validate required fields, dates, time, Task Type, Status, Priority, owner values and all populated relationship IDs.
- Validate Completion Activity ID against the Activities table and verify the Activity's Task ID points back to the imported Task.
- Check possible duplicates using related record, normalized Task Title and Due Date, but do not silently reject or merge them.
- Do not silently overwrite existing Tasks or silently repair mismatched Lead, Customer, Deal or Activity links.
- Produce an actionable report of accepted, rejected and flagged rows. Imports must not leave broken references or misleading Next Follow-up Date summaries.

## Reporting and Dashboard connections

The Dashboard and Reports may summarize:
- Open Tasks by status and priority.
- Overdue Tasks and Tasks due today.
- Upcoming Tasks by configurable time window.
- Open Tasks by owner.
- Completion volume over time.
- Tasks by type and linked CRM record.
- Undated open Tasks requiring a due date.

All counts must distinguish open, Completed and Cancelled Tasks. Do not count a Task as completed merely because a linked Activity exists. Avoid exposing detailed private notes in dashboard summaries.

## Privacy

Task Details and Completion Notes must contain only information necessary to complete the business action. Do not store passwords, payment-card details, authentication codes or other credentials. Avoid unnecessary sensitive personal information and follow client data-handling and retention requirements.

## Acceptance checks before this sheet is considered complete

1. A Task can be created for a valid Lead, Customer or Deal. An Internal Action Task may be created without a CRM-record link; other Task Types without at least one valid CRM-record link are blocked.
2. Tasks receive unique permanent TASK IDs that remain unchanged after sorting, filtering, row insertion and deletion; deleting or archiving the highest-numbered Task must not allow its ID to be reused.
3. Imported valid IDs are preserved; duplicate IDs are blocked and reported; new IDs are allocated without reusing retired IDs.
4. Required fields, configured Task Types, Task Task Status, Priority and owner values are validated.
5. All populated Lead, Customer and Deal IDs must exist and agree with the related Deal and Lead-conversion relationships.
6. A Task linked to a Lead retains its Lead ID after conversion and can receive the correct Customer ID without losing history.
7. To Do, In Progress and Waiting are treated as open; Completed and Cancelled are treated as closed.
8. Overdue logic flags only open Tasks with Due Date earlier than today; due-today Tasks are not marked overdue.
9. Open Tasks without Due Dates remain visible and are flagged as Date Needed, not silently discarded.
10. Due Time without Due Date is flagged or blocked.
11. Next Follow-up Date uses the earliest due date among open Tasks whose Task Type is configured to count as a follow-up, includes overdue Tasks and excludes closed, undated and non-follow-up Tasks.
12. Updating a Task's status, due date, type or relationship recalculates the correct Lead/Customer Next Follow-up Date and removes stale dates.
13. Multiple Tasks may link to the same Lead, Customer or Deal without false duplicate rejection.
14. Possible duplicate Tasks are flagged for review but are not silently merged, overwritten or rejected.
15. An Activity may link to a Task through Activity Task ID; multiple Activities can relate to one Task.
16. A supplied Completion Activity ID must point to a Completed Activity whose Task ID points back to the Task and whose CRM links are consistent.
17. A Task can be completed without a Completion Activity ID when no interaction Activity is appropriate.
18. Reopening a Completed or Cancelled Task preserves its ID, dates and prior Activity history; a later completion updates the most recent completion date.
19. Created Date, Last Completed Date and Last Updated Date are fixed values, not volatile formulas; any controlled update method and manual fallback are documented.
20. Reminder Date is treated as a planning field only; no notification or calendar integration is claimed without implementation and testing.
21. Sorting, filtering, table expansion, imports and normal data entry do not break IDs, relationships or summary formulas.
22. The sheet remains usable in Excel; secondary WPS compatibility checks are recorded separately.
23. Privacy rules are followed and dashboard summaries do not expose unnecessary detailed notes.

## Dependencies

- **Settings:** configurable Task Types and their Include in Next Follow-up Date flag, Status, Priority, owner list, date/time conventions and persistent Task ID counter.
- **Leads:** Lead ID validation and Next Follow-up Date summary.
- **Customers:** Customer ID validation, Lead conversion relationship and Next Follow-up Date summary.
- **Deals & Pipeline:** Deal ID validation and consistency checks against linked Lead and Customer IDs.
- **Activities:** Activity ID validation, Task ID back-link, Completed status and optional Completion Activity ID relationship.
- **Import & Validation:** ID, required-field, duplicate and relationship checks.
- **Dashboard and Reports:** open, overdue, due-today, upcoming and completion summaries.
- **Modular CRM foundation:** Task fields, Task Type metadata, status configuration, relationship validation, fixed-date handling and permanent ID allocation must use shared configuration/schema/services rather than worksheet-specific hard-coded logic. Client-customizable lists and rules must be changeable without rewriting worksheet-generation code.

Do not implement cross-sheet formulas until dependent sheet structures and relationship rules are defined. This specification defines expected behaviour; it is not evidence that workbook implementation has passed these checks.

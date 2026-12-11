# CRM Stage 10 — Instructions Worksheet Specification

Status: Approved design specification. This document defines client-facing guidance for the first-release CRM; it is not evidence that the worksheet or workbook has been implemented or tested.

## 1. Purpose and design principles

The Instructions worksheet is the built-in, client-facing operating guide for the 11-sheet, Excel-first small-business CRM. It must help a first-time, non-technical user set up the workbook, follow normal workflows, understand results and resolve common problems.

Keep it practical, concise, searchable by clear headings and readable on screen and in print. Explain what users should do, where they should do it, what they should expect and when they should stop and investigate. Do not repeat the full technical specifications or expose implementation details.

The instructions must:
- Use plain language, short steps, clear examples and consistent names matching the actual worksheet headings.
- Distinguish user-entered, calculated and system-managed information.
- Explain warnings and blocking errors without encouraging users to bypass them.
- Be customizable for client branding and terminology without changing the meaning of system states or calculations.
- Remain accurate for the tested workbook version. Include a visible guide/workbook version or last-reviewed version reference maintained during release.
- Never claim an action is automatic unless the released workbook actually performs it and the behavior has been tested.

## 2. Quick Start — Start Here

Place this section at the top. Include:
1. Save an untouched backup copy of the supplied CRM template before setup.
2. Open the workbook in the supported Microsoft Excel version and enable editing only when the file source is trusted. Do not instruct users to enable macros; the first release is macro-free.
3. Enter Business Name and Reporting Currency in Settings. Explain that the workbook uses one reporting currency and changing it does not convert or reinterpret existing amounts.
4. Review configured dropdown options, Deal stages and probabilities, Task Types, Activity Types, Owners and Teams. Deactivate options that should no longer be used rather than deleting options with historical use.
5. Confirm date display preferences and understand that imported ambiguous dates still need explicit source-format confirmation.
6. Review Instructions and the data-entry rules before importing or entering real records.
7. Start by adding a Lead or a Customer, then record interactions as Activities and future work as Tasks.
8. Review Dashboard and Reports after entering a small, checked sample.

Add a short pre-use warning: make a backup before large imports, structural changes or significant Settings changes. Use fictional data for practice; protect real customer information and share the workbook only with authorized people.

## 3. Worksheet Guide — all 11 worksheets

Explain each worksheet in a compact table with purpose, what users do there and what they should not do there.

| Worksheet | Purpose and user action | Important boundary |
|---|---|---|
| Dashboard | Quick view of pipeline, activity, tasks, targets and key business indicators. | Review and filter; do not treat estimates as realized revenue. |
| Leads | Capture, qualify and track potential customers. | Keep the original Lead after conversion; do not delete its history. |
| Customers | Maintain current profiles for Individual and Business customers. | Do not create duplicate customers when converting a Lead; review matches. |
| Deals & Pipeline | Track opportunities, stages, values, expected close dates and outcomes. | Closed Won and Closed Lost require the defined close information; weighted pipeline is an estimate. |
| Activities | Record completed, planned or cancelled interactions and their outcomes. | Record what happened; do not use an Activity as a substitute for a future Task. |
| Follow-ups & Tasks | Track actions, ownership, due dates and completion. | Due Date is optional; open undated tasks remain visible and may need attention. |
| Sales Targets | Set individual or team goals and review calculated achievement. | Actuals come from qualifying Closed Won Deals, not cash receipts or recognized revenue. |
| Reports | Review filtered detail and summaries across CRM records. | Reports are read-only views; check filters, date ranges and eligibility warnings. |
| Import & Validation | Map, stage, validate, preview and confirm supported data imports. | Do not treat preview as an import; do not bypass blocking errors or assume rollback. |
| Settings | Configure business details, approved lists, owners, teams and supported customization. | Do not edit protected system areas, ID records or semantic workflow meanings. |
| Instructions | Learn the workbook and troubleshoot normal use. | Follow the guide version that matches the workbook release. |

Use internal navigation links only if implemented and verified in the actual workbook. Provide a visible return-to-guide route where practical.

## 4. Daily CRM workflow

Explain the following end-to-end sequence, with short numbered steps and one small fictional example.

### A. Capture and qualify a Lead
1. Open Leads and add a new record.
2. Enter at least one known identity value: First Name, Last Name or Company. A company-only lead is allowed.
3. Select a configured Lead Source, Status and Priority; assign an Owner if applicable.
4. Save and use the generated/permanent Lead ID to identify the record.
5. Record contact attempts and conversations in Activities; do not overwrite the history in Qualification Notes.
6. Move the Lead through the configured fixed semantic statuses: New, Contacted, Qualified, Unqualified, Converted or Lost. Explain the meaning of each and that Qualified does not automatically convert a Lead.
7. If Lost, provide a Lost Reason. Unqualified or Lost records may be reopened when appropriate without deleting history.

### B. Convert a Lead into a Customer
1. Search Customers for an existing match before creating a new customer.
2. Review any duplicate warning. Link to an appropriate existing Customer or cancel and investigate; do not silently merge records.
3. If no suitable match exists, create a Customer through the controlled conversion process.
4. Confirm the Customer ID and Conversion Date are written to the original Lead and that its status is Converted.
5. Keep the Lead and its history. Existing Deals, Activities and Tasks remain traceable through their Lead ID; add Customer links where the workflow supports them.
6. If conversion reports a problem, stop and review the record links rather than manually forcing the status to Converted.

### C. Manage a Deal
1. Create a Deal linked to its Lead and/or Customer where applicable.
2. Enter the Deal Value, Owner, Expected Close Date, stage and next step.
3. Explain that stage probability is configured in Settings and Weighted Forecast Value is Deal Value multiplied by the configured probability.
4. When closing, use Closed Won or Closed Lost and enter the required Actual Close Date; provide a Lost Reason for Closed Lost.
5. Explain that Closed Won Deal Value is the Stage 6 bookings basis for Actual Won Sales; it is not proof of payment or accounting revenue recognition.

### D. Record Activities and Tasks
1. Record an interaction in Activities with its date, type, status, direction, outcome and at least one valid Lead ID, Customer ID or Deal ID. A Task ID alone is not a sufficient CRM-record link.
2. Use Completed only when the interaction has occurred; Planned for future interactions; Cancelled when it will not take place.
3. Create a Task for future work, assign it and link it to at least one relevant CRM record unless it is an allowed internal action.
4. Due Date is optional. Explain that an open task without a Due Date is not included in Next Follow-up Date and should be reviewed.
5. Complete a Task using the supported completion workflow. A Completion Activity link is optional; if one is supplied, it must point to a Completed Activity that links back to the Task and has consistent CRM-record links.
6. Explain overdue and due-today indicators. Reminder Date is a planning field and does not itself send a notification.

### E. Review performance
1. Review Dashboard KPIs and note the selected filters and reporting period.
2. Open Reports for detail and use report-specific filters.
3. Check warnings, excluded invalid records and capacity messages before relying on totals.
4. Compare Sales Targets with qualifying Closed Won Deals; do not interpret pipeline estimates as actual sales.

## 5. Data-entry rules and field legend

Include a small, consistent legend:
- Editable input: user may enter or change the value.
- Calculated: derived from other records; do not type over it.
- System-managed: assigned or maintained by a controlled process; do not edit directly.
- Optional: may be left blank unless a specific workflow condition makes it required.

Explain:
- Use dropdowns for configured values. Do not type a different spelling when a dropdown is available.
- IDs are permanent text identifiers, not row numbers. Do not edit, copy to another record or generate IDs manually.
- Store phone numbers as text to preserve leading zeroes, plus signs and country codes.
- Enter dates as valid dates; use the displayed date convention. Imported dates with ambiguous day/month order must be confirmed during import.
- Enter non-negative values where specified and preserve legitimate zero values.
- Use the workbook's single Reporting Currency. Do not mix currencies without an approved conversion process.
- Keep detailed interaction history in Activities and future actions in Tasks.
- Required fields may depend on record type or status (for example, Lost Reason for Lost Leads and Closed Lost Deals; conversion fields for Converted Leads).
- Do not delete a record merely to correct a mistake. Use the documented correction workflow and preserve linked history.

The actual legend colors, labels and examples must match the implemented shared visual system. Never rely on color alone; use text labels or icons as well.

## 6. Filtering, sorting and navigation

Provide only instructions for operations that have been tested in the released workbook:
- Use the Excel Table filter controls to narrow records and clear filters to restore the full list.
- Sort the entire table using its table headers; do not select and sort only one column or partial range.
- Keep complete rows together so IDs and relationships remain attached to the correct record.
- Do not sort protected backend or system-managed areas.
- Use Find/Search for a record ID or distinctive name where supported.
- Explain how to clear filters and return to the normal worksheet view.
- If protection prevents a permitted operation, do not tell users to defeat protection; use the supported workflow or contact the workbook provider.

If navigation links, buttons, slicers or other controls are not implemented and tested, do not document them as available.

## 7. Settings and customization

Explain the user-editable Settings areas:
- Business Name, Reporting Currency, date display and locale preferences.
- Approved dropdown lists and display order.
- Deal stage names/probabilities within the permitted semantic rules.
- Activity Types and whether completed Activities count as contact.
- Task Types and whether open Tasks contribute to Next Follow-up Date.
- Owners, Teams and effective-dated primary-team membership.
- Sales Target scope and period options.
- Supported custom fields and client-specific display preferences.

Important safeguards:
- Stable IDs are keys; changing an Owner or Team display name does not create a new identity.
- Deactivate options instead of deleting values used by historical records.
- Do not remove or redefine required semantic states such as Converted, Closed Won, Closed Lost, Completed or Cancelled.
- Closed Won must remain a Won category with 100% probability; Closed Lost must remain a Lost category with 0% probability. Open-stage probabilities must stay within 0–100%.
- Calendar month, calendar quarter and calendar year meanings follow Stage 6; custom periods use explicit start and end dates.
- Do not change reporting currency expecting historical amounts to be converted.
- Custom fields are limited to the actual tested release capacity; do not promise unlimited fields or imply they automatically affect standard reports.
- The Configuration Change Log is manually maintained if included; do not describe it as automatic.

## 8. Importing existing data

Explain the Stage 8 workflow:
1. Prepare a clean source file and make a backup of the CRM.
2. Choose one supported target register.
3. Map source columns to the CRM fields; review unmapped columns and custom-field compatibility.
4. Stage the batch and validate it before committing.
5. Review the validation summary, row-level errors, warnings and information messages.
6. Correct blocking errors. Review and acknowledge warnings where the workflow allows continuation.
7. Inspect the Import Preview and confirm the intended records and values.
8. Explicitly confirm the import.
9. Review accepted, rejected, warning and failed counts and the batch history.
10. If an import is interrupted or partially completed, use the recorded Batch ID and results to reconcile before retrying.

Explain the distinctions:
- Blocking error: the affected record cannot be imported until corrected.
- Warning: a potential issue requiring review; continuation is permitted only where the import workflow explicitly allows it.
- Information: a notice such as a generated ID or ignored calculated field.
- Preview: a review of staged values; it does not mean records have been committed.
- Batch ID: the unique reference used to identify an import attempt and its history.

Never promise automatic rollback. Do not re-import a completed batch blindly. A retry must reconcile records already committed and must not create duplicates. Ambiguous dates require explicit source-format confirmation. Duplicate IDs are blocked; possible duplicate contacts are reviewed, not silently merged or overwritten. Foreign-currency values require the approved per-row conversion/confirmation process or separate batches.

## 9. Understanding Dashboard and Reports

Provide short definitions using the exact released KPI names and formulas:
- Lead conversion: converted Leads under the applicable cohort and as-of-date rules; not simply all Leads with a current status.
- Pipeline: valid open Deals included by the report's criteria.
- Weighted Forecast Value: open Deal Value multiplied by configured stage probability; an estimate, not a guarantee.
- Closed Won / Actual Won Sales: qualifying Closed Won Deal Value attributed according to the approved close-date and Owner/Team rules; not cash received or recognized revenue.
- Win Rate: Won Deals divided by Won plus Lost Deals for the selected period; open Deals are excluded and a zero denominator is handled explicitly.
- Sales Target Achievement: qualifying Actual Won Sales compared with the target under Stage 6 rules; when both sales and deal-count goals are set, both must be met.
- Last Contact Date: latest qualifying completed contact Activity.
- Next Follow-up Date: earliest due date among qualifying open Tasks; overdue Tasks remain included, completed/cancelled Tasks and undated Tasks are excluded.

Add a note that report filters, selected date ranges, invalid-record exclusions and report capacity can change displayed totals. Users should read the report's filter and warning area before comparing results.

## 10. Troubleshooting

Use a compact symptom / likely cause / safe next step table. Include at least:
- Required field missing → complete the required field for that record type/status.
- Invalid dropdown value → choose an active configured option; ask an administrator/provider before changing semantic options.
- Duplicate warning → open the referenced match and compare; do not merge or overwrite automatically.
- Duplicate ID or invalid relationship → stop the import or edit, correct the source/reference and validate again.
- Converted Lead missing Customer link → stop; use the controlled correction process.
- Closed Lost record missing Lost Reason → enter a valid configured reason.
- Open Task has no Due Date → it remains open but does not contribute to Next Follow-up Date; add a date if appropriate.
- Unexpected Next Follow-up Date or Last Contact Date → inspect linked Tasks/Activities, their statuses, types, dates and Settings inclusion flags.
- Unexpected Dashboard or Report total → check filters, period, duplicate/invalid records, source records and report warnings.
- Import partially completed → use Batch ID and history to reconcile committed rows before retrying; do not assume rollback.
- ID allocation unavailable or duplicate ID detected → stop creating/importing affected records and use the documented safe fallback; never invent an ID.
- Capacity warning → do not add rows/fields beyond the supported limit; archive/export or contact the workbook provider for a tested extension.
- Protection blocks an ordinary action → do not unprotect system areas or edit backend data; follow the supported workflow.

## 11. Data safety, backups and compatibility

Explain:
- Keep an untouched template and dated backup copies before major imports, structural edits or configuration changes.
- Store working copies in an access-controlled location. Share only with people authorized to see customer data.
- Avoid sending real customer data in public examples, screenshots or support requests; use fictional or anonymized examples.
- Do not store passwords, API keys or other secrets in CRM fields or Settings notes.
- Do not delete Leads, Customers, Deals, Activities or Tasks merely to tidy the workbook; linked history and reporting may depend on them.
- Keep the workbook macro-free in the first release. Do not instruct users to enable macros or run unapproved scripts.
- Microsoft Excel is the primary supported target. WPS is secondary and must have separately documented test results and limitations.
- Python or LibreOffice generation tests do not by themselves prove that all Excel/WPS interactions work. The release notes should state the versions and manual compatibility checks actually completed.

## 12. Glossary

Include plain-language definitions for:
- Lead — a potential customer not yet recorded as a Customer.
- Customer — an individual or business the company currently tracks as a customer.
- Deal — a potential or completed sale/opportunity.
- Pipeline — open Deals being pursued.
- Conversion — the controlled process of linking a Lead to a Customer.
- Activity — a recorded interaction, such as a call, meeting, email or note.
- Task — a future or ongoing action that someone needs to complete.
- Follow-up — a planned next action to continue a customer or sales conversation.
- Owner — the person responsible for a record, identified by a stable Owner ID.
- Team — a group of owners identified by a stable Team ID.
- Stage Probability — the configured estimated chance that an open Deal will be won.
- Weighted Forecast Value — Deal Value multiplied by Stage Probability.
- Closed Won — a Deal recorded as successfully won.
- Closed Lost — a Deal recorded as not won, with a Lost Reason.
- Actual Won Sales — qualifying Closed Won Deal Value under Stage 6 attribution rules; not cash received or accounting revenue.
- Win Rate — Won Deals divided by Won plus Lost Deals for the selected reporting period.
- Sales Target Achievement — actual qualifying sales compared with the configured target.
- Duplicate warning — a possible match that a user must review; it does not mean records are automatically merged.
- Import Batch — one identifiable group of source records processed through Import & Validation.
- Validation — checks that data is complete, correctly formatted and linked to valid records.
- System-managed field — a value maintained by a controlled process rather than ordinary manual editing.

## 13. Presentation and maintenance

- Keep the guide on one worksheet with a compact contents/navigation area and clearly separated sections.
- Use the shared CRM visual system and the same field legend as other worksheets.
- Use readable column widths, wrapped text, restrained highlighting and consistent numbered steps.
- Avoid merged cells in any structured table; do not obstruct filters or other controls.
- Set print area, page orientation, scaling and repeated headings so the guide is legible in PDF/print output. Do not shrink text to an unreadable size to force one page.
- Add a clear version identifier and a review/update responsibility in the release process; update the guide whenever a shipped workflow, field name, control or calculation changes.
- Keep generic instructions separate from client-specific terminology and examples. Client customization must not change underlying system meanings.
- Verify every internal navigation link and cross-reference after workbook generation.

## 14. Acceptance checks

The Instructions worksheet is not complete until these checks pass:

1. The workbook contains exactly 11 worksheets and the guide names all 11 correctly.
2. Quick Start is first and gives a safe setup sequence.
3. Backup and confidentiality guidance appears before import and major configuration actions.
4. All worksheet purposes and boundaries are accurate.
5. The Lead capture instructions allow company-only records and do not require invented contact details.
6. Lead status meanings and controlled conversion steps match Stage 1.
7. Customer Individual/Business rules and duplicate review match Stage 2.
8. Deal creation, stage probability and close requirements match Stage 3.
9. Activity status, date and contact classification match Stage 4.
10. Task due-date optionality, completion, overdue and follow-up rules match Stage 5.
11. Sales Target periods, actuals, attribution and achievement rules match Stage 6.
12. Report definitions, filters, cohorts, win rate and weighted pipeline match Stage 7.
13. Import staging, validation severity, preview, explicit confirmation, Batch ID and partial-retry guidance match Stage 8.
14. Settings instructions match Stage 9 and do not permit users to redefine semantic system states.
15. Editable, calculated, system-managed and optional fields are clearly distinguished.
16. ID instructions prohibit manual invention, editing and reuse.
17. Sorting instructions preserve whole rows and are documented only after testing.
18. No unsupported slicer, navigation button, automatic reminder, notification, rollback, reset or audit-log feature is described as available.
19. Weighted Forecast Value is clearly described as an estimate.
20. Actual Won Sales is not described as cash received or recognized revenue.
21. Due Date remains optional and Reminder Date is not described as an automatic notification.
22. The guide includes common errors, safe remedies and escalation points.
23. Glossary definitions are understandable to a non-technical small-business user.
24. Internal navigation links work, if included.
25. Print/PDF layout remains readable and does not truncate essential instructions.
26. Guide version matches the released workbook version.
27. Client-specific branding and terminology can be applied without changing system meanings.
28. Excel behavior is checked against the released workbook; WPS is separately checked and limitations are stated.
29. The guide does not imply the workbook is implemented or tested merely because the specification is approved.
30. The final guide is reviewed against all nine preceding worksheet specifications after architecture and workbook changes are complete.

## 15. Dependencies and release timing

The Instructions worksheet depends on the final approved behavior of Stages 1–9 and on the implementation choices made during architecture review. It may be drafted now, but the final client-facing wording, screenshots (if any), navigation links, button names, compatibility claims and version number must be verified against the actual generated workbook before release.

The Instructions worksheet is the final worksheet specification. After it is saved and verified, the next project phase is the planned architecture/foundation review—not immediate workbook implementation. Reconcile the approved specifications, folder layout, ID allocation, stable Owner/Team identity, fixed timestamps, import history, custom-field capacity, shared templates, protection, validation and testing approach before writing workbook-generation code.

This specification defines expected user guidance. It is not evidence that the Instructions worksheet or CRM workbook has been implemented or passed testing.

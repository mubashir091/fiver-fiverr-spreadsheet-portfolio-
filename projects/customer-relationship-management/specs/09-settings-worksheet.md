# CRM Stage 9 — Settings Worksheet Specification

**Status:** Approved design specification; saved for architecture alignment and later implementation.  
**Worksheet:** Settings  
**Scope:** One Settings worksheet containing business configuration tables and protected system-managed configuration data. No additional worksheet is created.

## 1. Purpose

The Settings worksheet controls the configurable values and business identity data used across the CRM's other ten worksheets.

It must let a client adapt the CRM to their business without changing the meaning of core workflows, weakening validation, breaking formulas, corrupting historical reporting or creating inconsistent identifiers.

Settings is a configuration source, not a place to store ordinary Leads, Customers, Deals, Activities, Tasks or Sales Targets.

### Design principles

- Keep exactly one Settings worksheet; do not create extra visible worksheets for configuration.
- Use structured Excel Tables with stable table names and clearly labelled sections.
- Use stable internal option keys and Owner/Team IDs. Display names and labels may change without changing identity.
- Prefer deactivation over deletion so historical records remain understandable.
- Keep required workflow states and their calculation meanings protected.
- Separate user-editable business settings from protected system-maintained values.
- Do not claim automatic ID allocation, audit logging, reminders or edit tracking until the chosen mechanism is implemented and tested.
- Client-provided terminology, lists, branding and workflows take priority where they do not conflict with data integrity or technical limits.
- Excel is the primary target; WPS compatibility must be checked separately.
- No macros in the first release.

## 2. Worksheet layout

The Settings worksheet contains ten user-facing configuration sections:

1. General Workbook Settings
2. Lead Settings
3. Customer Settings
4. Deal & Pipeline Settings
5. Activity Settings
6. Tasks & Follow-up Settings
7. Owners & Teams
8. Sales Target Settings
9. ID & Record Management
10. Customization & Configuration

Use a compact navigation area linking to each section. Keep each configuration list in its own structured table; do not combine unrelated lists into one ambiguous table.

A separate protected system-managed area may hold counters, issued-ID records and other technical metadata. It must remain on the Settings worksheet or in an approved non-worksheet backend mechanism. It must not create an additional visible worksheet.

The worksheet must clearly distinguish:
- Client-editable settings.
- System-maintained values.
- Protected technical records.
- Explanatory instructions and examples.

## 3. General Workbook Settings

### Required settings

| Setting | Purpose | Rules |
|---|---|---|
| Business Name | Name shown in workbook headings and reports | Editable text; may be blank until configured. |
| Reporting Currency Code | Single workbook-wide reporting currency | Required ISO-style currency code; one currency only in V1. |
| Currency Symbol | Display symbol associated with the reporting currency | Display aid only; the currency code remains authoritative because symbols such as $ can be ambiguous. |
| Currency Decimal Places | Number of decimal places used for displayed amounts | Use a supported non-negative whole number; default follows the selected currency unless deliberately overridden. |
| Date Display Format | Controls how dates appear in the workbook | Presentation only; does not change stored dates or determine the meaning of imported source dates. |
| Default Report Period | Initial period shown when a report is opened or refreshed | A default only; users may select another supported period in Reports. |
| Workbook Version | Identifies the generated CRM version | System-maintained; not an ordinary client-editable setting. |

### Currency rules

- All Deal Values and Sales Target amounts use the one configured reporting currency.
- Currency symbols must not be used as the only indication of currency in reports; show the currency code where ambiguity is possible.
- Foreign-currency imports must follow Stage 8 confirmation and conversion rules.
- Do not add automatic exchange-rate retrieval, live conversion or per-deal multi-currency storage in this release.
- Changing the reporting currency after records exist must trigger a clear warning. It must never silently reinterpret existing amounts. A currency change requires a controlled migration or confirmation process and must preserve the meaning of historical values.

### Date and locale rules

- Date Display Format changes presentation only.
- Do not add a global locale setting that silently determines how imported dates are interpreted.
- Stage 8 must obtain the source date format or locale for each import batch when needed. A saved default import preference may be offered as a prefill only; it must never resolve an ambiguous date without user confirmation.
- Do not add a fiscal-year start setting in V1. Stage 6 defines Monthly, Quarterly and Annual target periods using calendar months, calendar quarters and calendar years. Custom targets use explicit start and end dates.

## 4. Lead Settings

Provide separate configuration tables for:

### A. Lead Sources

Default examples:
- Website
- Referral
- Social Media
- Email
- Phone
- Event
- Other

Each option has:
- Option Key — permanent internal identifier.
- Display Label — client-editable text.
- Active — controls availability for new records.
- Display Order.
- Optional Description.

Clients may add, rename or deactivate source options. Deactivated values remain valid for historical records and reporting; they are not offered for new records.

### B. Lead Statuses

The required semantic status keys are:
- New
- Contacted
- Qualified
- Unqualified
- Converted
- Lost

The displayed labels may be customized, but their underlying meanings and conversion/loss safeguards must not change. Required system states cannot be deleted or deactivated. Additional custom statuses are outside V1 unless architecture defines and tests their effect on workflow, reporting and imports.

### C. Lead Priorities

Default values:
- High
- Medium
- Low

Labels and display order may be customized. The system must retain a valid priority choice for records where Priority is required.

### D. Lost Reasons

Provide a configurable list of reasons for Leads marked Lost. Include an Other option and a way to capture explanatory notes. A lost reason remains required for a Lost Lead.

Do not add a Lead Type or lead-scoring configuration in this specification because neither is a defined field in the approved Stage 1 worksheet. Any unused legacy lead-scoring constants must be reconciled during architecture review rather than exposed as unsupported Settings.

## 5. Customer Settings

Provide separate tables for:

### A. Customer Types

Required semantic options:
- Individual
- Business

These types control the identity validation rules in Stage 2. Their labels may be customized, but their meanings cannot be changed or removed.

### B. Customer Statuses

Default semantic options:
- Active
- Inactive
- On Hold

Labels may be customized while the underlying meanings remain stable. Existing historical records must remain understandable if a status is no longer offered for new records.

### C. Customer Owners

Use the shared Owners table in Section 8. Do not create a second owner list.

Do not add Industry, Contact Category or other customer classifications unless the corresponding field is first approved in the Customers worksheet specification and supported by the architecture.

## 6. Deal & Pipeline Settings

### A. Deal Stages and Probabilities

Provide a structured table containing:

| Field | Purpose |
|---|---|
| Stage Key | Stable internal stage identifier |
| Stage Name | Client-visible stage label |
| Probability | Percentage from 0% to 100% |
| Stage Category | Open, Won or Lost |
| Active | Availability for new or open Deals |
| Display Order | Order in pipeline lists |
| Description | Optional explanation |

Default stages and probabilities:

| Stage | Default Probability | Category |
|---|---:|---|
| Discovery | 10% | Open |
| Qualified | 25% | Open |
| Proposal | 50% | Open |
| Negotiation | 75% | Open |
| Closed Won | 100% | Won |
| Closed Lost | 0% | Lost |

Rules:
- These are starting defaults, not universal sales benchmarks.
- Clients may add or rename Open stages and change their probabilities.
- Probability must remain between 0% and 100%.
- The configuration must preserve the semantic distinction between Open, Won and Lost.
- The required Won and Lost terminal categories must remain available and unambiguous. Their calculation meanings cannot be changed by editing a display label.
- A Closed Won stage must resolve to 100%; a Closed Lost stage must resolve to 0%.
- A Deal's historical stage and closure outcome must remain interpretable if a stage is later renamed or deactivated.
- A stage with a missing or invalid probability must be flagged; affected Deals must not silently contribute to weighted forecasts.
- Do not let a client deactivate a stage that is still required to interpret existing records without a controlled migration or replacement mapping.

### B. Lost Reasons

Provide a configurable list for Closed Lost Deals. Include Other with explanatory notes. A valid Lost Reason is required for a Closed Lost Deal and must be blank for open and Closed Won Deals.

Do not add a Deal Type list because Stage 3 does not define a Deal Type field.

## 7. Activity Settings

Provide separate configuration tables for:

### A. Activity Types

Default examples:
- Call
- Email
- Meeting
- Demo
- Proposal Sent
- Customer Visit
- Message
- Note
- Other

Each type must include:
- Stable Activity Type Key.
- Display Name.
- **Counts as Last Contact?** (Yes/No).
- Active.
- Display Order.
- Optional Description.

The contact flag determines whether a Completed Activity of that type contributes to Last Contact Date on linked Leads or Customers.

For example, a completed Call or Meeting normally counts; an internal Note normally does not. Clients may change the mapping to match their workflow.

### B. Activity Statuses

Required semantic states:
- Completed
- Planned
- Cancelled

Their labels may be customized, but their meanings cannot be changed or removed because they control activity history and Last Contact Date calculations.

### C. Directions

Default values:
- Inbound
- Outbound
- Internal
- Not Applicable

These may be customized where useful. Direction is descriptive and must not independently determine whether an Activity counts as contact.

### D. Outcomes

Provide a configurable list of activity outcomes. Outcomes may be optional for Planned or Cancelled Activities and recommended for Completed contact Activities, following Stage 4 rules. Do not force an outcome for every internal Note or non-contact entry.

## 8. Tasks & Follow-up Settings

Provide separate configuration tables for:

### A. Task Types

Default examples:
- Follow-up
- Call
- Email
- Meeting Preparation
- Send Proposal
- Internal Action
- Other

Each Task Type must include:
- Stable Task Type Key.
- Display Name.
- **Include in Next Follow-up Date?** (Yes/No).
- Active.
- Display Order.
- Optional Description.

The flag determines whether an open Task of that type may contribute to a Lead's or Customer's Next Follow-up Date, subject to valid links and a supplied Due Date.

Default Follow-up, Call, Email and Send Proposal types may count when linked to a Lead or Customer. Internal Action and Meeting Preparation should not count by default. Clients may change these mappings.

### B. Task Statuses

Required semantic states:
- To Do
- In Progress
- Waiting
- Completed
- Cancelled

Their labels may be customized, but their meanings must remain stable. Completed and Cancelled tasks are excluded from open follow-up calculations.

### C. Priorities

Default values:
- High
- Medium
- Low

Labels and display order may be customized while preserving a valid choice for required Task Priority fields.

### D. Due Dates and Reminders

- Due Date remains optional, as required by Stage 5.
- An open Task without a Due Date remains visible and must be flagged for review; it cannot appear in date-based follow-up views.
- Due Time requires a Due Date.
- Reminder Date is an internal planning field only.
- The workbook does not send notifications or automatic reminders in V1.
- Do not add automatic reminder claims or notification settings without a separately approved and tested mechanism.

## 9. Owners & Teams

This section contains three related tables. Stable IDs are the matching keys; names are display labels only.

### A. Owners

| Field | Rules |
|---|---|
| Owner ID | Permanent unique ID; immutable and never reused. |
| Owner Name | Display name; may be updated without changing Owner ID. |
| Active Status | Active or Inactive. |
| Start Date | Optional effective start date. |
| End Date | Optional effective end date; must not precede Start Date. |

Do not require owner email addresses in V1; they are not needed for the approved CRM workflows.

Rules:
- Owner IDs must be unique and permanent.
- An inactive owner remains available for historical records and reporting.
- Inactive owners cannot be selected for new assignments.
- Historical records must continue to resolve to the same Owner ID after a name change or deactivation.
- Owner names must never be used as the underlying key for target calculations or historical attribution.

### B. Teams

| Field | Rules |
|---|---|
| Team ID | Permanent unique ID; immutable and never reused. |
| Team Name | Display name; may be updated without changing Team ID. |
| Active Status | Active or Inactive. |
| Description | Optional. |

Inactive teams remain available for historical reporting but cannot receive new assignments or new team targets unless reactivated.

### C. Team Membership History

Fields:
- Owner ID.
- Team ID.
- Effective From.
- Effective To (blank while current).
- Optional Notes.

Rules:
- Each membership row represents the owner's primary team for that effective date range.
- An owner may have only one primary team at a time in V1.
- Effective date ranges for primary-team membership must not overlap for the same Owner ID.
- A team change closes the prior membership period and creates a new period; it must not overwrite the old history.
- Historical membership must remain available after an owner or team is deactivated.
- Stage 6 team target attribution uses the owner's primary team on the Deal's Actual Close Date.
- Later membership changes must not rewrite historical Sales Target or Reports results.
- A controlled correction must preserve the prior value, corrected value, effective date and reason in an auditable record.

### Owner identity in CRM registers

The Leads, Customers, Deals, Activities, Tasks and Sales Targets specifications use owner fields. The architecture must ensure those fields resolve to stable Owner IDs (and Team IDs where relevant) while remaining readable to users. It must not rely on matching display names alone.

The exact user interface—such as a friendly display label backed by a stable ID—must be selected and tested during architecture review without silently changing the approved visible worksheet columns.

## 10. Sales Target Settings

Provide configuration for:

### A. Target Scope

Required options:
- Individual
- Team

The underlying identity must resolve to a stable Owner ID or Team ID.

### B. Period Types

Required options:
- Monthly
- Quarterly
- Annual
- Custom

Rules:
- Monthly means the first through last day of a calendar month.
- Quarterly means the first through last day of a calendar quarter.
- Annual means January 1 through December 31 of the selected calendar year.
- Custom means a user-defined valid date range.
- Period Start Date must be on or before Period End Date.
- Do not use a fiscal-year setting to redefine these Stage 6 period meanings.
- Overlapping target periods are permitted and must not be automatically blocked.
- Target Status (Upcoming, In Progress, Achieved, Missed) is calculated by Stage 6 rules; it is not a user-editable dropdown.
- Sales Target remains mandatory and greater than zero. Won Deals Target remains optional and, when supplied, must be a positive whole number.
- Settings may provide defaults and validation lists but must not redefine the Stage 6 achievement calculations.

## 11. ID & Record Management

### A. Canonical CRM ID formats

Use the following canonical prefixes to align with the approved Stages 1–6 worksheet specifications:

| Record Type | Prefix | Example |
|---|---|---|
| Leads | LEAD | LEAD-0001 |
| Customers | CUST | CUST-0001 |
| Deals | DEAL | DEAL-0001 |
| Activities | ACT | ACT-0001 |
| Tasks | TASK | TASK-0001 |
| Sales Targets | TGT | TGT-0001 |

Use four-digit sequence numbers initially. If a sequence exceeds the supported width, the architecture must define a safe expansion rule that preserves uniqueness and existing IDs.

The existing foundation currently uses LED and CUS for Leads and Customers. Architecture must update the foundation to LEAD and CUST and align all relevant code, tests and documentation. Do not silently change already-issued IDs if any real records exist; migration must preserve identity and references.

### B. Protected ID allocation data

The system-managed ID area must maintain:
- Record Type.
- Canonical Prefix.
- Next Sequence Number.
- Issued ID.
- Issue Date.
- Record Status or archive reference where available.

Rules:
- Use a persistent monotonic counter and durable issued-ID registry.
- Never derive the next ID from row number, visible row count, filtered records or the maximum currently visible ID.
- Never reuse an ID after deletion, cancellation, archiving or removal of the source row.
- Preserve and register valid imported IDs.
- Block duplicate IDs within an import batch and against the existing issued-ID registry.
- An imported ID must advance the relevant sequence safely where needed to prevent a future collision.
- The registry must be independent of ordinary visible CRM register rows.
- Protect the registry from normal editing, sorting and filtering.
- The registry must not be exposed as a normal client-editable dropdown or ordinary configuration table.

### C. Implementation limitation

The exact ID issue mechanism must be selected during architecture review. A macro-free workbook formula alone must not be claimed to guarantee permanent, non-repeating ID allocation or reliable registry updates.

The architecture may use a protected backend table and a controlled generator/import helper, with a documented safe fallback for ordinary workbook use. The mechanism must be tested in Excel before automatic allocation is advertised. WPS behavior must be tested separately.

### D. Other record integrity rules

- Owner IDs and Team IDs follow the same stable-identity principle and must not be reused.
- Configuration option keys must remain stable when display labels change.
- Do not delete issued IDs or historical option mappings when a user removes an active record from normal use.
- Import Batch IDs and their history belong to the Stage 8 import-history design; do not duplicate the full import log in Settings.

## 12. Customization & Configuration

### A. Custom fields

The first-release design may support a limited number of client-defined fields. Use a target capacity of **up to five custom fields per supported record type**, subject to architecture and workbook compatibility tests. This is a design target, not a promise of unlimited or already-implemented customization.

Supported record types may include Leads, Customers, Deals, Activities, Tasks and Sales Targets, provided the architecture can support them consistently.

Each custom field definition must contain:
- Custom Field Key — stable internal identifier.
- Record Type.
- Display Label.
- Data Type: Text, Number, Date, Dropdown or Yes/No.
- Required or Optional.
- Active or Inactive.
- Dropdown Source, where Data Type is Dropdown.
- Display Order.

Rules:
- Custom fields must not replace standard CRM fields.
- Custom fields must not change IDs, core relationships, standard workflow states, standard calculations or historical attribution.
- Custom fields must not silently enter Dashboard or Reports calculations.
- Import mapping may use custom fields only where the architecture supports their data type and validation.
- Inactive custom fields must remain interpretable for existing records; do not delete their definitions while values remain.
- Do not promise a custom-field capacity until the actual workbook layout, imports, validation, sorting, filtering, formulas and Excel/WPS behavior have passed tests.
- If five fields per record type cannot be supported reliably, reduce the capacity and document the tested limit rather than silently breaking the workbook.

### B. Custom dropdown options

Custom dropdowns may be used for approved custom fields and configurable descriptive lists such as Lead Sources, Lost Reasons, Activity Outcomes and Task Types.

They must use stable option keys, display labels, active status and display order. Do not allow a custom option to replace or alter a required semantic system state.

### C. Display preferences

Where technically supported, allow client-level preferences such as section labels, display order, visible optional fields and default report period. Preferences must not change data meaning or calculation rules.

### D. Client configuration notes

Provide a notes area for documenting client-specific terminology, requested list changes, approved custom fields and configuration decisions. Do not store passwords, API keys or other secrets in this area.

### E. Configuration Change Log

Provide a simple manually maintained table for important configuration changes:

- Change Date.
- Changed By.
- Setting Group.
- Setting or Option Key.
- Previous Value.
- New Value.
- Reason / Approval Note.

This is a manual audit aid only. Do not claim that ordinary macro-free formulas automatically detect or log every Settings edit. Critical owner/team history corrections and other system-level corrections must use the controlled audit mechanism defined by architecture.

## 13. Protection, usability and compatibility

- Use the shared CRM visual system: consistent typography, restrained colors, spacing, table styles, section headings and clear editable/calculated distinctions.
- Provide a compact navigation area and clear instructions for changing settings safely.
- Use Excel Tables or another tested structure for each editable configuration list.
- Prevent duplicate stable keys and invalid references.
- Warn before changing settings that affect existing records, reports or calculations.
- Protect formulas, stable keys, counters, issued-ID records and system-maintained metadata.
- Protection must not prevent ordinary users from editing permitted configuration fields, using dropdowns or reviewing history.
- Sorting or filtering one configuration table must not damage another table or any dependent worksheet.
- Expanding a configuration table must update supported dropdown sources safely.
- Deactivated options remain readable for historical records but are not offered for new entries.
- Do not silently replace an invalid or inactive value with a different option.
- Do not promise one-click reset, automatic change logging or automated notifications unless implemented and tested.
- Keep the worksheet usable in Excel. Test WPS separately and record any limitations.

## 14. Acceptance checks

The Settings worksheet and its connected configuration behavior are not complete until the following checks pass:

1. Exactly one Settings worksheet is created; no extra visible configuration worksheet is added.
2. All ten approved sections are present and clearly navigable.
3. Each editable list uses a distinct, clearly named configuration table.
4. Business Name appears correctly in supported workbook headings and reports.
5. Reporting Currency Code, symbol and decimal places display consistently.
6. Changing the reporting currency cannot silently reinterpret existing amounts.
7. Date Display Format changes appearance only and does not alter stored dates.
8. Ambiguous imported dates still require Stage 8 source-format confirmation.
9. Calendar month, calendar quarter and calendar year target periods follow Stage 6 definitions.
10. Lead Source options can be added, renamed, reordered and deactivated safely.
11. Required Lead Status meanings remain intact and cannot be accidentally removed.
12. Lead Priority values remain valid for required records.
13. Lost Leads require a valid configured Lost Reason.
14. Customer Type retains Individual and Business semantic meanings.
15. Customer Status values remain historically readable after a label change or deactivation.
16. Lead and Customer owner selections resolve to stable Owner IDs.
17. Deal stages resolve to valid probabilities between 0% and 100%.
18. Closed Won and Closed Lost retain their required semantic categories and probability rules.
19. Open stage changes update probability mappings without corrupting historical outcomes.
20. Closed Lost Deals require a configured Lost Reason.
21. Activity Types correctly control the Counts as Last Contact flag.
22. Only Completed qualifying contact Activities contribute to Last Contact Date.
23. Activity Status meanings remain stable.
24. Task Types correctly control the Include in Next Follow-up Date flag.
25. Completed and Cancelled Tasks do not contribute to Next Follow-up Date.
26. Due Date remains optional; open undated Tasks remain visible and are flagged.
27. Reminder Date does not imply automatic notification.
28. Owner IDs and Team IDs are unique, stable and never reused.
29. Renaming an Owner or Team does not change historical identity or attribution.
30. Inactive Owners and Teams remain available for historical reporting but are unavailable for new assignments.
31. Team membership history preserves previous effective date ranges.
32. Overlapping primary-team assignments for one owner are blocked or flagged.
33. Historical team attribution uses membership on the Deal's Actual Close Date.
34. Target Scope and Period Type options match Stage 6.
35. Target Status remains calculated by Stage 6 rather than editable in Settings.
36. Canonical CRM prefixes are LEAD, CUST, DEAL, ACT, TASK and TGT.
37. Existing LED/CUS foundation constants are identified for architecture correction; no issued ID is silently rewritten.
38. The persistent ID counter and issued-ID registry survive sorting, filtering, deletion and archiving.
39. Valid imported IDs are registered and cannot later be reissued.
40. Duplicate IDs are blocked against both current records and the permanent registry.
41. The ID registry is protected and not exposed as an ordinary editable table.
42. Custom fields do not exceed the tested capacity and do not alter standard CRM calculations or relationships.
43. Custom field definitions remain interpretable when deactivated.
44. Configuration changes affecting existing records are clearly warned about.
45. The manual Configuration Change Log is not misrepresented as automatic.
46. Sorting, filtering and adding configuration options do not break dependent dropdowns or formulas.
47. Formula and system areas remain protected without blocking normal configuration use.
48. Excel behavior is tested and documented.
49. WPS behavior is tested separately and limitations are documented.
50. No macros or unsupported automation are required for the first release.

## 15. Dependencies and architecture decisions

Settings supports:
- Stages 1–2: Lead Sources, Lead Statuses, Priorities, Lost Reasons, Customer Types, Customer Statuses, owners and currency/date display.
- Stage 3: Deal stages, probabilities, Lost Reasons, owners, stable IDs and currency.
- Stage 4: Activity Types, statuses, directions, outcomes and contact classification.
- Stage 5: Task Types, statuses, priorities, owners and follow-up inclusion rules.
- Stage 6: stable Owner/Team identities, effective-dated primary-team membership, reporting currency, period types and Target ID allocation.
- Stage 7: report defaults, stable owner/team attribution and configured source lists.
- Stage 8: import target values, owners, reporting currency, ID validation and custom-field mapping where supported.

The architecture review must settle:
1. The canonical CRM folder and foundation folder relationship without silently moving or overwriting either.
2. Canonical LEAD and CUST prefixes and consistent updates to code, tests and documentation.
3. A persistent monotonic ID counter and durable issued-ID registry.
4. Stable Owner/Team ID storage and readable display labels in the approved worksheet columns.
5. Effective-dated primary-team membership and auditable historical owner corrections.
6. The macro-free mechanism for controlled IDs, fixed dates, configuration changes and import history.
7. The tested custom-field capacity and its effect on worksheet tables, imports, reports and compatibility.
8. Protection and dropdown implementation that works in Excel before any WPS compatibility claim.
9. Reconciliation of unused or conflicting legacy configuration values with the approved worksheet specifications.

This specification defines expected behavior. It is not evidence that the Settings worksheet, ID allocator, workbook or cross-sheet calculations have been implemented or passed testing.

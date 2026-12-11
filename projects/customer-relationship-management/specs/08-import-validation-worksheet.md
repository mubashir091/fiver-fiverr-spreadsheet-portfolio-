# CRM Stage 8 — Import & Validation Worksheet Specification

Status: Approved design specification. Implementation and testing are pending.

## 1. Purpose

Provide a controlled way to bring existing business data into the CRM without damaging existing records, creating duplicate IDs, breaking relationships or replacing calculated fields.

The worksheet supports six import targets:

1. Leads
2. Customers
3. Deals & Pipeline
4. Activities
5. Follow-ups & Tasks
6. Sales Targets

All six targets use one consistent import and validation process.

## 2. Worksheet structure

Exactly six sections, all on the same worksheet:

| Section | Purpose |
|---|---|
| 1. Import Instructions & Selection | Select the destination register and identify the source file/data. |
| 2. Source Column Mapping | Match source columns to CRM fields. |
| 3. Validation Summary | Show validation progress and overall results. |
| 4. Import Preview | Display the records and values that would enter the CRM. |
| 5. Error & Warning Review | Explain problems and allow corrections or acknowledgement. |
| 6. Import Results & History | Record completed, rejected, failed and previously processed batches. |

Temporary staging data must remain separate from the six CRM registers until confirmation. The exact macro-free staging mechanism and its supported capacity will be decided during architecture and implementation.

## 3. Import workflow

1. **Select import target.** Select one of the six supported CRM registers. Identify the source filename and source format.
2. **Map source columns.** Match source headings to CRM fields. Allow different source column names, show unmapped fields and preview the resulting mapping.
3. **Stage and validate.** Place source records in temporary staging. Validate the complete batch before accepting any records.
4. **Review problems.** Show errors, warnings and informational messages, including the exact source row and affected field.
5. **Preview and confirm.** Display accepted records, rejected records, warnings and relationship results. Require explicit user confirmation before importing.
6. **Commit and report.** Transfer eligible records through the controlled import process. Show accepted, rejected, failed and flagged counts.
7. **Record the outcome.** Save the Batch ID and import history. A failed or interrupted batch must not be presented as fully successful.

## 4. Column mapping rules

The mapping process must use the approved column names and definitions in Stages 1–6.

| Import target | Important fields to map |
|---|---|
| Leads | Lead ID, Date Added, names, Company, contact details, Lead Source, Lead Owner, Status, Priority, Estimated Value, Customer ID, Conversion Date and Lost Reason |
| Customers | Customer ID, Date Added, Origin Lead ID, names, Company, Customer Type, contact details, Customer Since, Customer Status and Customer Owner |
| Deals | Deal ID, Deal Name, Lead ID, Customer ID, Date Created, Deal Owner, Deal Stage, Deal Value, Expected Close Date, Actual Close Date and Lost Reason |
| Activities | Activity ID, Activity Date, Activity Time, Activity Type, Subject, Activity Details, Activity Status, Direction, Outcome, Lead ID, Customer ID, Deal ID, Task ID, Contact Person and Activity Owner |
| Follow-ups & Tasks | Task ID, Task Title, Task Details, Task Type, Task Status, Priority, Created Date, Due Date, Due Time, Assigned To, Lead ID, Customer ID, Deal ID and Completion Activity ID |
| Sales Targets | Target ID, Target Name, Target Owner, Target Scope, Period Type, Period Start Date, Period End Date, Sales Target and optional Won Deals Target |

**Calculated and system-maintained fields must not be imported as ordinary user data.**

Examples include Last Contact Date, Next Follow-up Date, Stage Probability, Weighted Forecast Value, Actual Won Sales, Actual Won Deals and Last Updated Date. These must be calculated or maintained by the CRM.

Other rules:

- Unmapped source columns must be shown to the user.
- Unknown columns must not silently enter the CRM.
- Optional client-specific fields may be mapped only where the approved architecture supports them.
- Mapping a source column to a required CRM field must not make that field optional.
- Preview must show the actual values after mapping, not just the source headings.

## 5. Validation rules

### A. Blocking errors

A record with a blocking error cannot be imported.

Examples:

- Missing required fields.
- Invalid dates or required numeric values.
- Duplicate CRM IDs.
- Invalid dropdown values.
- Invalid required relationships.
- Missing mandatory deal closure information.
- Invalid Customer Type identity requirements.
- Invalid Sales Target values.
- Invalid or conflicting Lead conversion information.
- Invalid Task or Activity links.

### B. Warnings

Warnings require user review. They do not automatically reject a record.

Examples:

- Matching normalized email or phone.
- Possible duplicate based on name and company.
- Unusual but potentially valid email or website format.
- Future-dated completed Activity.
- Past-dated Planned Activity.
- Open Task without a Due Date.
- Missing optional owner information.
- Unusual date or value patterns that require confirmation.

A warning must be acknowledged before the affected record can be accepted.

### C. Informational messages

These explain normal import behavior without requiring a correction.

Examples:

- A CRM ID was generated.
- A calculated field was excluded from the import.
- An optional field was left blank.
- A source column was not mapped.

### D. Error explanation format

Every issue must identify:

- Source row number.
- Destination CRM field.
- Problem found.
- Severity: Error, Warning or Information.
- Suggested correction where possible.

Do not show vague messages such as "Invalid record" without explaining why.

## 6. Duplicate and overwrite protection

| Situation | Required behavior |
|---|---|
| Duplicate CRM ID | Block the record |
| Same normalized email | Strong duplicate warning |
| Same normalized phone | Strong duplicate warning |
| Same contact name and company | Possible duplicate warning |
| Same company name alone | Possible match, not automatic rejection |
| Existing record with conflicting values | Never silently overwrite |
| Possible duplicate | Show the existing record for comparison |
| User decides to continue | Permit only after required warnings are acknowledged |

No automatic merging, overwriting or deletion.

The user must be able to correct the source data, exclude a record or continue with a reviewed warning where permitted.

## 7. Relationships across imported records

The import process must validate relationships against:

1. Existing records already in the CRM.
2. Other valid records in the current staged batch.

For example, a Deal may reference a Customer being imported in the same batch, provided that Customer is valid and accepted.

### Required relationship checks

- Leads and Customers must follow the conversion rules in Stages 1 and 2.
- Deals must have valid Lead and/or Customer links according to Stage 3.
- Activities must have at least one valid CRM record link; Task ID alone is insufficient.
- Tasks must have valid links and must follow the Stage 5 relationship rules.
- Completion Activity ID must point to a Completed Activity whose Task ID points back to the relevant Task.
- Sales Targets must resolve their owner or team through the stable identity rules in Settings.

**Dependent-record protection:** If a required parent record is rejected, a dependent record cannot be accepted with a broken relationship.

### Import ordering

The system should resolve dependencies rather than relying only on the order in which the user selects records.

A typical processing order is:

1. Leads and Customers
2. Deals
3. Activities and Tasks
4. Sales Targets

Circular relationships, such as a converted Lead and its Customer, must be validated together rather than incorrectly rejected because one appears first in the source file.

## 8. ID allocation and imported IDs

- Preserve an imported CRM ID only if it follows the approved CRM ID format, is valid and has not already been issued.
- Block duplicate IDs within the batch and against existing CRM records.
- Records without CRM IDs receive new permanent IDs through the shared ID allocator.
- Generated IDs must be fixed values, not row-dependent formulas.
- Imported IDs must be registered so the allocator never issues them again.
- IDs must never be reused, including after deletion or archiving.

If the source uses its own unrelated ID system, do not mistake that ID for a CRM ID. Resolve relationships through a controlled source-to-CRM ID mapping during the batch.

**Important:** The final ID prefixes and allocation method must follow the canonical rules agreed in the architecture review. This prevents conflicts between the existing foundation and the worksheet specifications.

## 9. Date, number and currency validation

### Dates

- Require an explicit source date format or locale when it is ambiguous.
- Do not guess between formats such as DD/MM/YYYY and MM/DD/YYYY.
- Flag ambiguous or impossible dates.
- Preserve legitimate historical dates where the relevant worksheet allows backdating.
- Follow the source worksheet's date requirements.

### Numbers

- Validate numeric values before importing.
- Reject invalid negative values where the relevant field requires a non-negative amount.
- Validate whole-number requirements for fields such as Won Deals Target and Duration (Minutes).
- Preserve legitimate zero values; do not confuse zero with missing information.

### Currency

- The CRM has one configured reporting currency.
- Foreign-currency values must be converted or explicitly confirmed before acceptance.
- Record the source currency, conversion rate and conversion date in the batch's import notes/history where conversion is performed.
- If a file contains multiple source currencies, require per-row conversion information or separate normalized batches.
- Never silently assume that an amount is already in the workbook currency.

No new currency columns will be added to the approved CRM registers.

## 10. Batch protection and import history

Every import receives a unique permanent Batch ID.

The history must record:

| Field | Purpose |
|---|---|
| Batch ID | Unique import identification |
| Import Date | Date the batch was processed |
| Import Type | Destination CRM register |
| Source Filename | Original file identification |
| Source Record Count | Number of source records |
| Accepted Count | Successfully imported records |
| Rejected Count | Records blocked from import |
| Warning Count | Records requiring review |
| Failed Count | Records that could not be committed successfully |
| Outcome | Completed, Partially Completed, Failed or Cancelled |

### Re-import protection

- A previously completed Batch ID cannot be silently processed again as a new batch.
- Retrying an interrupted batch must use its existing batch identity and reconcile records already committed.
- Where technically feasible, detect identical source files using a source fingerprint.
- If identical-file detection cannot be reliably implemented, show a warning and run normal duplicate validation instead.
- Filename alone must not be treated as proof that two files contain the same data.

### Partial failure

The system must not claim automatic rollback unless that behavior is implemented and tested.

If a batch partially commits:

- Show exactly which records were committed.
- Show which records failed.
- Preserve the Batch ID and outcome.
- Prevent already committed records from being silently imported again during a retry.
- Provide a reconciliation route before the batch is considered complete.

## 11. Import worksheet presentation

- Keep the six sections visually distinct.
- Use the shared CRM visual system.
- Clearly distinguish source data, mapped fields, validation results and accepted records.
- Make errors easy to locate without requiring users to inspect every source row.
- Provide clear counts and a final confirmation summary.
- Keep staging data separate from actual CRM registers.
- Protect import formulas and system-maintained areas without blocking normal review and correction.
- Do not use macros or claim automatic features that have not been tested.

## 12. Acceptance checks

The worksheet cannot be considered complete until these checks pass:

1. All six approved import targets are available.
2. Each target maps to the correct approved CRM fields.
3. Custom source column headings can be mapped correctly.
4. Unmapped columns are visible and never silently imported.
5. Calculated and system-maintained fields cannot be overwritten by imported values.
6. Missing required fields are blocked.
7. Optional fields can remain blank.
8. Ambiguous dates are flagged instead of guessed.
9. Invalid numbers and dropdown values are rejected.
10. Strong and possible duplicate warnings identify the matching record.
11. Duplicate CRM IDs are blocked within a batch and against existing CRM records.
12. Existing records are never silently overwritten or merged.
13. Relationships are checked against existing CRM records.
14. Relationships between records in the same batch are also checked.
15. Dependent records are blocked when required parent records are invalid or rejected.
16. Lead conversion relationships remain consistent.
17. Activity and Task relationships follow Stages 4 and 5.
18. Stable Owner IDs and Team IDs are resolved for Sales Targets.
19. Missing CRM IDs are generated through the permanent ID allocator.
20. Valid imported CRM IDs are preserved and registered.
21. Imported IDs cannot be reused by the allocator.
22. Foreign-currency values are converted or confirmed before acceptance.
23. Batch previews show the actual mapped values.
24. Blocking errors and warnings are clearly distinguished.
25. Warning acknowledgement is required before accepting affected records.
26. The user must explicitly confirm before records enter the CRM.
27. Accepted, rejected, warned and failed record counts are accurate.
28. Every batch receives a unique Batch ID.
29. Previously completed batches cannot be silently re-imported.
30. Interrupted batches can be reconciled without silently duplicating committed records.
31. Import history retains the required batch information.
32. Partial failure is reported honestly and does not appear as complete success.
33. Staging data cannot accidentally overwrite CRM registers.
34. Sorting, filtering and reviewing import results do not damage the worksheet.
35. The process works in the supported Excel version.
36. Any WPS compatibility claim is separately tested.
37. The import process remains macro-free unless a separate approval changes that requirement.

## 13. First-release exclusions

To keep the CRM practical, the first release will not include:

- Automatic merging of duplicate records.
- Automatic overwriting of existing CRM records.
- Continuous synchronization with external CRM platforms.
- Live integrations with third-party APIs.
- Automatic currency-rate retrieval.
- Automatic email or notification alerts.
- Unlimited import capacity without a tested limit.
- Guaranteed rollback without an implemented and tested transaction mechanism.
- Arbitrary custom database fields outside the approved architecture.

## 14. Dependencies and architecture review

Stage 8 depends on:

- Stages 1–6 for the exact field definitions and validation rules.
- Stage 7 for consistent source-data eligibility and reporting rules.
- Stage 9 Settings for dropdowns, owners, teams and reporting currency.
- The modular architecture for staging, ID allocation, batch history, source mapping and validation.
- The workbook's shared styling and protection system.

The architecture review must also settle the current ID-prefix inconsistencies, persistent ID registry, task Due Date optionality, and the precise macro-free import mechanism before implementation.

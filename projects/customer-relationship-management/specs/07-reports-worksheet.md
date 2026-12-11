# Stage 7 — Reports Worksheet Specification

**Status:** Approved design; specification saved for architecture alignment and later implementation.  
**Worksheet:** Reports  
**Scope:** One worksheet containing nine reusable report sections. No additional worksheet is created.

## 1. Purpose and design principles

The Reports worksheet provides detailed, filterable business reporting across the CRM. It complements the Dashboard rather than duplicating its headline KPIs.

The nine report templates are reusable starting points. Client-provided report fields, layouts, branding, filters, and examples take priority over defaults.

Design principles:
- Excel-first, macro-free, with WPS compatibility considered where practical.
- One Reports worksheet, with nine distinct report sections.
- Each report has its own relevant filters, summary, detail table, and print layout.
- Reports read from CRM source records and must never edit or overwrite them.
- Prefer clear, dependable formulas and structured source tables over an unnecessarily complex generic report engine.
- Show the reporting period and active filters clearly.
- Do not claim refresh, security, or automation behavior until implemented and tested.

## 2. Navigation and worksheet layout

The worksheet begins with a compact report navigation area listing all nine report names. Where reliable in the target Excel version, navigation links may jump to each report section. Provide a clear return-to-navigation link or equivalent navigation aid.

Each report section follows a consistent visual pattern while retaining report-specific columns:
1. Report title and short purpose.
2. Relevant filter controls and selected reporting period.
3. Summary figures or small comparison visuals where useful.
4. Detailed results table with clear headings.
5. Totals/subtotals and concise calculation notes where applicable.
6. Print settings and a clearly defined report print area.

Keep the nine report sections on this one worksheet. Do not force all reports into one universal output table: their fields and calculations differ. Users should be able to filter and sort each report independently without damaging another report or its formulas. The implementation must establish a practical print/export method for each section; do not assume a single print area can conveniently serve all nine.

## 3. Approved report templates

### Report 1 — Lead Pipeline & Conversion
Purpose: Review lead volume, current pipeline status, ownership, and conversion into Customers.

Potential outputs:
- Lead counts by status and owner.
- New leads within the selected creation-date period.
- Converted leads and conversion rate.
- Open/unconverted leads and their current status.
- Lead-to-customer conversion details with relevant Lead ID and Customer ID.

Rules:
- Define conversion rate as converted eligible leads divided by the eligible lead cohort for the selected period.
- Use a documented cohort rule. The default should group by Lead Created Date and count whether each lead has converted by the report's as-of date; do not divide conversions occurring in one period by unrelated leads created in that same period without explaining the cohort.
- Count each Lead ID once.
- Exclude invalid/duplicate records from calculations only with visible data-quality warnings and a documented rule; never silently omit them.

### Report 2 — Lead Source Performance
Purpose: Compare lead sources by volume and conversion outcomes.

Potential outputs:
- Lead count by source.
- Converted lead count and conversion rate by source.
- Open and unconverted leads by source.
- Optional owner or period breakdown.

Rules:
- Use the same documented cohort and conversion definition as Report 1.
- Blank or unknown sources must appear as an explicit “Unspecified” group, not disappear.
- Do not imply source causation or return on investment; this CRM does not necessarily capture marketing spend or attribution evidence.

### Report 3 — Customer Directory
Purpose: Provide a searchable, filterable customer listing for operational review.

Potential fields:
- Customer ID, customer name, customer type, status, owner, contact details, location, and relevant dates, subject to the approved Customers specification and client configuration.

Rules:
- Include only fields approved for the report and needed for the user's purpose.
- Avoid exposing unnecessary personal or confidential information.
- Do not duplicate or create customer records from this report.
- Apply customer status and owner filters where relevant.

### Report 4 — Deals & Pipeline
Purpose: Show current open pipeline and deal progression.

Potential outputs:
- Deal ID/name, linked Lead/Customer, stage, probability, Deal Value, owner/team, expected close date, and status.
- Open pipeline value by stage, owner, or team.
- Expected closing-period view.

Rules:
- Clearly distinguish open pipeline from Closed Won and Closed Lost deals.
- Do not treat weighted pipeline value as actual sales.
- If probability-weighted value is displayed, calculate it only from the approved deal probability and Deal Value, label it as an estimate, and explain the calculation.
- Expected close date is not an actual close date.

### Report 5 — Won/Lost Analysis
Purpose: Review closed deal outcomes and reasons.

Potential outputs:
- Closed Won and Closed Lost counts and values.
- Win rate with a clearly defined denominator.
- Results by owner/team, period, stage, and loss reason where configured.
- Deal-level details and close dates.

Rules:
- Use Actual Close Date for period selection.
- Define win rate as Closed Won deals divided by all eligible Closed Won plus Closed Lost deals in the same selected cohort.
- Exclude open deals from the win-rate denominator.
- Blank loss reasons remain visible as “Unspecified”; do not invent a reason.
- A deal may count once only in each relevant grouping.

### Report 6 — Sales Performance
Purpose: Compare Closed Won bookings by owner, team, and reporting period.

Potential outputs:
- Actual Won Sales and number of Closed Won deals.
- Performance by owner/team and period.
- Average Closed Won deal value where useful.
- Optional comparison with sales targets.

Rules:
- Actual Won Sales means the Deal Value of eligible Closed Won deals using Actual Close Date. It is a bookings measure, not cash received, invoiced revenue, or recognized revenue.
- Use the workbook-wide configured reporting currency. Foreign-source amounts must be converted and confirmed before acceptance into Deal Value.
- Use stable Owner IDs and Team IDs for matching; display names are for readability only.
- Preserve historical owner/team attribution according to the Deals and Sales Targets specifications.
- Do not sum the same deal more than once within a given owner/team grouping. Individual and team totals may both include the same deal where the approved attribution rules explicitly allow it; explain that these are separate views and must not be added together as if independent sales.
- Do not describe sales as profit or cash collection.

### Report 7 — Activities & Engagement
Purpose: Review logged customer and lead interactions.

Potential outputs:
- Activity counts by type, owner, date period, and linked Lead/Customer/Deal.
- Activity details such as Activity ID, activity type, date, owner, outcome, and linked record IDs.
- Completed, planned, or other activity statuses only where defined by the Activities specification.

Rules:
- Use the Activity Date or other explicitly approved event date for period filtering.
- Count each Activity ID once.
- Do not infer customer engagement quality from activity volume alone.
- Respect the Activities specification for permitted links and status values.

### Report 8 — Tasks & Follow-ups
Purpose: Identify work that needs attention and review task completion.

Potential outputs:
- Open tasks, overdue tasks, due today, upcoming tasks, completed and cancelled tasks.
- Counts by status, priority, owner, task type, and linked CRM record.
- Detailed task list with Task ID, title, due date, status, owner, and relevant linked IDs.

Rules:
- Use the approved Tasks definitions for open/closed statuses, overdue, and due-today classification.
- Undated open tasks must remain visible in a “Date Needed” or equivalent group rather than being treated as not overdue and silently hidden.
- Overdue and due-today classifications must use a controlled report as-of date. Do not rely on volatile TODAY/NOW values for permanent stored timestamps.
- Do not imply that the workbook sends reminders or notifications.

### Report 9 — Sales Targets
Purpose: Review target progress and identify targets requiring attention.

Potential outputs:
- Sales Target, Actual Won Sales, achievement percentage, remaining sales target.
- Optional Won Deals Target, Actual Won Deals, and remaining deal count.
- Target owner/team, target period, and status.

Rules:
- Follow Stage 6 exactly: Sales Target is mandatory and greater than zero; Won Deals Target is optional and, when supplied, must also be achieved for the target to be considered Achieved.
- Actuals use eligible Closed Won deals and Actual Close Date.
- Apply stable Owner ID/Team ID matching, effective-dated team membership, and historical owner-at-close rules.
- Use one workbook reporting currency.
- Do not independently recalculate target logic using different rules; the report should agree with the Sales Targets worksheet.
- Clearly identify target periods and avoid adding overlapping target records together as if they were mutually exclusive.

## 4. Filters and controls

Provide only filters relevant to each report. Depending on the report, these may include:
- Reporting start/end date or a defined period.
- Owner and Team.
- Lead source and lead status.
- Customer type and customer status.
- Deal stage and outcome.
- Activity type and outcome.
- Task status, priority, and task type.
- Target period and target status.

Filter behavior:
- Each report's controls affect only that report unless an explicitly shared control is documented and tested.
- Date filters must identify which date field they apply to.
- Validate start date <= end date.
- Provide a clear All/No Filter option where appropriate.
- Invalid filter selections must be flagged rather than silently returning misleading results.
- Do not offer a filter dimension if the source data does not contain a reliable field for it.
- Use stable IDs for matching while displaying readable names.

## 5. Source data and calculation integrity

- Source each report from its approved CRM worksheet/table and documented fields.
- Use stable record IDs to prevent double-counting and ambiguous name-based joins.
- Keep formulas and calculated report outputs separate from editable source records.
- Report totals must reconcile to the relevant source records under the displayed filters.
- Show empty-state messaging when no records match; distinguish zero from missing or invalid data.
- Define treatment of duplicates, invalid records, blank categories, and missing dates for each calculation.
- Do not silently exclude records. Where records are excluded from a metric for a documented reason, provide a visible warning or count when practical.
- Use consistent date boundaries and inclusive/exclusive rules across the reports, aligned with the source worksheet specifications.
- Report calculations must not overwrite or repair source data.

## 6. Refresh, sorting, and usability

- Reports should update when supported source records or filter selections change, using the chosen Excel-compatible implementation.
- The implementation must test both editing an existing source record and adding a new record within supported table capacity.
- Clearly document any refresh action required by the selected Excel feature; do not promise automatic refresh if a manual refresh is required.
- Sorting and filtering report tables must not break formulas, report sections, or source records.
- Do not require users to unprotect source sheets or edit formula cells for ordinary report use.
- Use Excel Tables, formulas, PivotTables, or other supported features only where appropriate and verified in the target Excel version. WPS behavior must be tested separately where compatibility is claimed.

## 7. Visual design and print/export

- Use the shared CRM visual system: consistent typography, restrained palette, section hierarchy, spacing, borders, and number/date formats.
- Make report titles, filters, summary figures, and detail tables visually distinct.
- Use conditional formatting only when it improves interpretation, such as overdue tasks, missed targets, or unusually high/low values.
- Use charts only when they add insight; do not add decorative charts to every report.
- Set practical print areas, orientation, scaling, repeated headings, and page breaks for each report section.
- Ensure users can print/export one selected report without accidentally printing all nine reports or truncating important columns.
- Include report title, selected date range, applied filters, reporting currency where relevant, and a generated/as-of date in printed output.
- Do not use a volatile formula as a permanent generated timestamp. Use the controlled date method defined in the architecture and implementation.
- PDF export may be provided through the approved workbook workflow; do not claim one-click export until implemented and tested.

## 8. Privacy and client customization

- Include only data necessary for each report's stated purpose.
- Do not expose unnecessary personal contact details, sensitive information, or confidential notes in summary reports.
- Do not claim row-level security or user-specific access restrictions unless they are implemented and verified.
- Client-provided fields, terminology, branding, report formats, and examples take priority, subject to data integrity and technical feasibility.
- Keep sample data fictional and clearly labeled.
- Never retain client-confidential data or proprietary report content in reusable templates without explicit permission.

## 9. Dependencies and architecture alignment

Before implementation, reconcile this specification with:
- Stage 1 Leads: lead source, status, creation date, conversion fields, and stable Lead IDs.
- Stage 2 Customers: customer fields, status, owner, and stable Customer IDs.
- Stage 3 Deals & Pipeline: stage, probability, Deal Value, close dates, Closed Won/Lost status, stable Deal IDs, and historical owner attribution.
- Stage 4 Activities: activity types, dates, statuses, outcomes, owner and link rules.
- Stage 5 Follow-ups & Tasks: task statuses, due-date logic, task types, priority, ownership and linked record rules.
- Stage 6 Sales Targets: approved target calculations, currency, historical team membership and ownership rules.
- Stage 8 Import & Validation: duplicate handling, invalid records, imported IDs, date validation and currency confirmation.
- Stage 9 Settings: stable owners/teams, team membership history, configured values, reporting currency and report defaults.
- Stage 10 Dashboard: avoid duplicating detailed report tables; Dashboard provides high-level summaries and interactive overview, while Reports provides detailed analysis.
- Modular architecture/foundation: reusable report layout components, formulas, source-table references, filter logic, date/as-of handling, print configuration and tests.

Any conflict between worksheet specifications must be resolved during the architecture review and approved before implementation. Do not silently change previously approved worksheet rules.

## 10. Acceptance checks

The implementation is not complete until the following are tested:

1. Exactly one Reports worksheet contains all nine report templates.
2. Navigation takes users to the intended report sections and remains usable.
3. Each report has its own relevant filters and report-specific detail columns.
4. A filter in one report does not unintentionally change another report.
5. Date filters apply to the documented date field and respect inclusive period boundaries.
6. Invalid date ranges are rejected or visibly flagged.
7. Empty result sets show a clear message and do not produce misleading totals.
8. Blank categories/sources appear in a visible unspecified group where relevant.
9. Lead conversion rate uses the documented lead cohort and counts each Lead ID once.
10. Lead source comparisons use the same conversion definition as the Lead Pipeline report.
11. Customer Directory contains only approved fields and does not modify customer records.
12. Open pipeline value excludes Closed Won and Closed Lost deals.
13. Weighted pipeline, if included, is labeled as an estimate and uses the approved probability calculation.
14. Won/Lost win rate uses only eligible Closed Won and Closed Lost deals in the same cohort.
15. Sales Performance matches the approved Closed Won bookings definition.
16. Owner and team reporting uses stable IDs, not display-name matching.
17. Historical owner/team attribution matches the Deals and Sales Targets rules.
18. Individual and team sales views do not double-count within a grouping or imply that overlapping views are additive.
19. Activity totals count each Activity ID once.
20. Task reports correctly distinguish open, overdue, due today, undated open, completed and cancelled tasks.
21. Sales Targets report agrees with the approved Sales Targets worksheet for both sales and deal-count goals.
22. All monetary report values use the configured workbook reporting currency.
23. Missing, invalid, or duplicate source records are handled according to visible documented rules.
24. Editing a source record updates the relevant report as designed.
25. Adding a new source record within supported capacity updates the relevant report as designed.
26. Sorting/filtering a report does not damage formulas, other report sections, or source records.
27. Report tables and formulas remain usable in the supported Excel version.
28. Any WPS compatibility claim is supported by a separate WPS test.
29. Each report section can be printed/exported without unintentionally printing all reports.
30. Print output includes the report title, selected period, active filters and relevant currency.
31. Print areas, page breaks, repeated headings and scaling do not clip key data.
32. The report visuals are consistent with the CRM design system and remain readable.
33. Privacy checks confirm that unnecessary personal/confidential fields are not exposed.
34. No unimplemented reminder, security, automatic refresh, or export feature is advertised as working.
35. All nine reports reconcile to their source data in representative test scenarios.

## 11. Explicit first-release exclusions

Unless separately approved, the first release does not include:
- A generic user-built report designer or arbitrary formula/query builder.
- External BI connections, SQL reporting, or cloud data integration.
- Marketing ROI or attribution requiring spend/campaign data not captured in the CRM.
- Cash collection, invoicing, recognized revenue, or profit reporting presented as CRM sales bookings.
- Automatic email reminders or notifications.
- Row-level security or access-control claims.
- Macros or untested automation.

## 12. Stage status

The Stage 7 design is approved and the specification is saved. It remains subject to cross-sheet dependency alignment during the architecture review. Approval of this specification does not mean the Reports worksheet has been implemented or tested.

# Stage 6 — Sales Targets Worksheet Specification

**Status:** Approved — Audit 1 corrections incorporated  
**Branch:** `crm-foundation`  
**Release:** First CRM release  
**Worksheet count:** 16 columns; no additional columns

## 1. Purpose

Track individual and team sales goals, compare targets against actual Closed Won deal values, and present progress in the Dashboard and Reports.

**Actual Won Sales means the Deal Value of eligible Closed Won deals in the target period.** It is a CRM closed-won sales/bookings measure. It does not represent cash collected, invoiced revenue or accounting-recognized revenue.

## 2. Worksheet structure — 16 columns

| # | Column | Definition |
|---:|---|---|
| 1 | Target ID | Permanent unique identifier, e.g. `TGT-0001`. |
| 2 | Target Name | Descriptive name for the target. |
| 3 | Target Owner | Display name of the individual or team; underlying matching uses stable Owner ID or Team ID. |
| 4 | Target Scope | Individual or Team. |
| 5 | Period Type | Monthly, Quarterly, Annual or Custom. |
| 6 | Period Start Date | First date included in the target period. |
| 7 | Period End Date | Last date included in the target period. |
| 8 | Sales Target | Required target amount; must be greater than zero. |
| 9 | Won Deals Target | Optional positive whole-number target for won deal count. |
| 10 | Actual Won Sales | Calculated from eligible deals; not manually editable. |
| 11 | Actual Won Deals | Calculated count of eligible deals; not manually editable. |
| 12 | Sales Achievement % | Actual Won Sales divided by Sales Target; may exceed 100%. |
| 13 | Remaining Sales Target | Sales amount still required, minimum zero. |
| 14 | Remaining Deals Target | Optional remaining deal count, minimum zero. |
| 15 | Target Status | Upcoming, In Progress, Achieved or Missed. |
| 16 | Last Updated Date | Fixed date the target's own input details were last changed. |

No additional worksheet columns are required for this first-release design. Stable identity and historical attribution may use shared Settings mappings and controlled audit records in the modular architecture.

## 3. Target period rules

- **Monthly:** first through last day of the selected calendar month.
- **Quarterly:** first through last day of the selected calendar quarter.
- **Annual:** January 1 through December 31 of the selected year.
- **Custom:** any valid user-defined date range.
- Period Start Date must be on or before Period End Date.
- Standard period dates must match the selected calendar period type.
- Actual Close Date is compared inclusively: deals closing on either the start date or end date are included.

## 4. Eligible deal calculations

Actuals are sourced from the Deals & Pipeline worksheet. A deal contributes only when:

- Its current valid outcome is Closed Won.
- Its Actual Close Date falls within the target period, inclusive.
- It has a valid, unique Deal ID and valid non-negative Deal Value.
- Its historical owner at closure matches the individual target or qualifies for the team target.
- Its Deal Value is denominated in the workbook's single configured reporting currency.

Exclude open deals, Lost deals, weighted pipeline values, out-of-period deals and invalid records. A Deal ID may contribute only once to any one target.

Actual Won Sales is the sum of eligible Deal Values. Actual Won Deals is the count of eligible unique Deal IDs. Actuals are calculated and must not be manually overwritten.

## 5. Individual and team targets

- An individual target includes eligible deals whose historical owner at closure matches that individual's stable Owner ID.
- A team target includes eligible deals whose historical owner belonged to that team on the deal's Actual Close Date.
- Every owner and team must have a permanent unique Owner ID or Team ID in Settings. Display names are for readability and must not be used as the underlying matching key.
- Team membership must be stored in Settings with effective start and end dates.
- Team attribution is determined using the owner's team membership on the deal's Actual Close Date.
- A person must not have overlapping primary-team assignments for the same date unless an explicitly supported multi-team allocation rule is designed and approved. For the first release, use one primary team per owner at a time.
- Preserve the Deal Owner identity that applied when a deal was closed. A later owner change must not silently rewrite historical target results.
- Changing a closed deal's owner requires a controlled correction process that preserves the previous owner, new owner, date and reason in an auditable history (for example, a linked Activity or approved audit record).
- Later changes to team membership must not rewrite historical team results.
- A deal may count toward its owner's individual target and the relevant team target, but no more than once within each target.

The existing Deals & Pipeline specification and modular architecture must be aligned with these stable owner identities and closure-time owner history before implementation.

## 6. Achievement and remaining calculations

- **Sales Achievement %** = Actual Won Sales ÷ Sales Target. Values above 100% are valid and must be displayed accurately.
- **Remaining Sales Target** = greater of zero or (Sales Target − Actual Won Sales).
- **Remaining Deals Target** = greater of zero or (Won Deals Target − Actual Won Deals), when a Won Deals Target is supplied.
- Sales Target is mandatory and must be greater than zero.
- Won Deals Target is optional; when supplied, it must be a positive whole number greater than zero. Zero, negative, fractional and invalid values are rejected.
- Because Sales Target is always required, every valid target has a sales goal.
- If only Sales Target is supplied, sales achievement determines success.
- If Won Deals Target is also supplied, both the sales target and deal-count target must be met for the target to be Achieved.
- Remaining amounts/counts must never become negative.

## 7. Target status rules

| Condition | Status |
|---|---|
| Current date is before Period Start Date | Upcoming |
| Current date is on or after Period Start Date and on or before Period End Date, and required goal(s) are not met | In Progress |
| Required goal or goals are met | Achieved |
| Current date is after Period End Date and required goal(s) were not met | Missed |

If the required goals are achieved before the period ends, status becomes Achieved immediately. At the period boundary, use the workbook's consistent current-date evaluation. Last Updated Date is a fixed date value and must not change merely because the workbook recalculates.

## 8. Currency consistency

- The first release uses one workbook-wide reporting currency configured in Settings.
- All Deal Values used by Sales Targets must be expressed in that reporting currency.
- Do not aggregate mixed currencies and do not claim per-deal currency detection in this first release.
- If a source/import value is in another currency, it must be converted to the configured reporting currency using a conversion amount/rate confirmed by the user before it is accepted as a Deal Value.
- The import and validation process must make the required reporting-currency confirmation clear and flag unconfirmed or invalid values rather than silently accepting them.
- Multi-currency storage and automated conversion are outside the first-release scope unless separately approved and designed.

This rule aligns with the current Deals & Pipeline design, which uses the workbook's configured currency rather than a separate currency field on every deal.

## 9. Corrections, recalculation and traceability

- Target actuals recalculate from the current valid state of the Deals & Pipeline worksheet.
- If a Closed Won deal is corrected, reopened or changed to Lost, its contribution is recalculated accordingly.
- Actuals are never manually editable.
- Missing or invalid Actual Close Dates must be flagged; do not infer or assign dates automatically.
- Users must be able to trace actual results to the contributing Deal IDs.
- A corrected deal must not be counted twice.
- Historical owner attribution must remain available after closure; changes require the controlled auditable correction process described above.

## 10. IDs, duplicates and overlap

- Target IDs use the `TGT` prefix and a permanent unique sequence, e.g. `TGT-0001`.
- IDs are never reused, including after deletion or archiving.
- Imports preserve valid existing IDs.
- Duplicate IDs are blocked; no silent overwrite is allowed.
- ID allocation must use the CRM's durable monotonic sequence counter and issued-ID registry. A simple scan of currently visible IDs is insufficient.
- Imported valid Target IDs must be registered in the issued-ID registry and advance the sequence safely so later generated IDs cannot collide.
- Warn about likely duplicate targets for the same stable owner/team identity, scope and period.
- Overlapping target periods are allowed and must not be automatically blocked.

## 11. Dashboard, Reports and Settings integration

**Dashboard** should summarize relevant target progress, achievement percentages, remaining amounts and statuses. It should support useful individual/team views where the shared CRM design permits.

**Reports** should provide individual and team performance summaries for selected periods and clearly label Actual Won Sales as Closed Won Deal Value, not collected or recognized revenue.

**Settings** must hold the configuration needed for stable owner/team identities, teams, effective-dated primary-team membership, reporting currency, period rules and Target ID allocation.

No commissions, salaries or incentive compensation are included in this first release.

## 12. Data-entry, update and usability requirements

- Clearly distinguish editable input cells from calculated cells.
- Use validation for scope, owner/team, period type, dates, Sales Target and optional Won Deals Target.
- Provide clear warnings for invalid dates, missing owners, invalid values and excluded records.
- Support normal Excel sorting and filtering without breaking formulas or ID integrity.
- Keep the worksheet consistent with the shared CRM visual template system.
- Client-provided workflows, labels, branding and examples may override defaults during customization, without weakening data integrity.
- Last Updated Date changes only when the target's own editable details (for example, owner, period or target amounts) are meaningfully changed. A linked Deal recalculation alone does not update it.
- Capture Last Updated Date through the controlled record-entry/update process as a fixed date value. If a user directly edits the worksheet outside that process, provide a documented manual update fallback. Do not claim ordinary macro-free formulas can reliably detect every manual edit.

## 13. Privacy

- Store only information necessary for sales-target tracking.
- Do not add salaries, commissions or unnecessary personal information.
- Treat individual performance information as confidential client business data.
- Follow the client's confidentiality, access and data-handling requirements.
- Do not claim row-level security or user-specific access restrictions unless those controls are implemented and tested.

## 14. Acceptance checks

The implementation must be tested against all of the following:

1. Create a valid individual target.
2. Create a valid team target.
3. Reject a period whose start date is after its end date.
4. Verify monthly calendar boundaries.
5. Verify quarterly calendar boundaries.
6. Verify annual calendar boundaries.
7. Accept a valid custom date range.
8. Reject zero and negative Sales Targets.
9. Accept a valid positive whole-number Won Deals Target; reject zero, negative and fractional values.
10. Generate unique permanent Target IDs.
11. Confirm deleted or archived Target IDs are never reused.
12. Confirm imported Target IDs are added to the issued-ID registry and cannot collide with later generated IDs.
13. Include eligible Closed Won sales correctly.
14. Exclude open and Lost deals.
15. Exclude deals outside the target period.
16. Include deals closing exactly on Period Start Date and Period End Date.
17. Match individual deals using stable Owner IDs.
18. Attribute team deals using effective-dated primary-team membership on Actual Close Date.
19. Confirm later team membership changes do not alter historical attribution.
20. Confirm a post-closure Deal Owner change cannot silently rewrite historical target attribution.
21. Confirm controlled owner corrections preserve previous owner, new owner, date and reason.
22. Use the single configured reporting currency and flag unconfirmed foreign-currency source values during import.
23. Recalculate correctly after a deal is corrected, reopened or changed to Lost.
24. Calculate sales achievement correctly, including values above 100%.
25. Calculate deal-count achievement correctly when Won Deals Target is supplied.
26. Require both sales and deal-count goals to be met when both are supplied.
27. Ensure remaining sales and deal counts never become negative.
28. Calculate Upcoming, In Progress, Achieved and Missed statuses correctly, including exact period boundaries.
29. Warn about duplicate targets while allowing legitimate overlapping periods.
30. Display accurate target summaries in the Dashboard and Reports.
31. Trace actual results to contributing Deal IDs.
32. Update Last Updated Date only for meaningful target-input changes, using fixed values and the documented fallback.
33. Preserve normal sorting, filtering and data-entry behaviour.
34. Follow the privacy requirements and do not claim unimplemented access controls.
35. Check workbook behaviour in Excel; check WPS as a secondary compatibility target.

These are specification acceptance requirements. They are not evidence that implementation or workbook tests have already passed.

## 15. Dependencies and architecture alignment

- **Settings:** stable Owner IDs and Team IDs, display names, effective-dated primary-team membership, reporting currency, period rules and persistent Target ID counter/issued-ID registry.
- **Deals & Pipeline:** valid Deal IDs, Deal Value in reporting currency, Actual Close Date, and historical owner-at-closure identity with auditable controlled corrections. Stage 3 must be aligned with these requirements before workbook implementation.
- **Dashboard:** target progress, achievement, remaining amounts and statuses.
- **Reports:** individual/team performance summaries with clear closed-won sales/bookings labels.
- **Import & Validation:** validate reporting-currency confirmation, owners, relationships and imported Target IDs; register preserved IDs safely.
- **Modular CRM foundation:** use shared schema/configuration and services for owner/team identity, effective-dated membership, historical attribution, fixed-date updates and permanent ID allocation. Avoid worksheet-specific hard-coded identity rules.

Do not implement cross-sheet formulas until dependent sheet structures and relationship rules are aligned. This specification defines expected behaviour; it is not evidence that workbook implementation has passed these checks.

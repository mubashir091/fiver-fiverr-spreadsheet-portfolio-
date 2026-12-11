# Stage 6 — Sales Targets Worksheet Specification

**Status:** Approved  
**Branch:** `crm-foundation`  
**Release:** First CRM release

## 1. Purpose

Track individual and team sales goals, compare targets against actual Closed Won sales, and present progress in the Dashboard and Reports.

## 2. Worksheet structure — 16 columns

| # | Column | Definition |
|---:|---|---|
| 1 | Target ID | Permanent unique identifier, e.g. `TGT-0001`. |
| 2 | Target Name | Descriptive name for the target. |
| 3 | Target Owner | Individual or team name. |
| 4 | Target Scope | Individual or Team. |
| 5 | Period Type | Monthly, Quarterly, Annual or Custom. |
| 6 | Period Start Date | First date included in the target period. |
| 7 | Period End Date | Last date included in the target period. |
| 8 | Sales Target | Required target amount; must be greater than zero. |
| 9 | Won Deals Target | Optional required number of won deals. |
| 10 | Actual Won Sales | Calculated from eligible deals; not manually editable. |
| 11 | Actual Won Deals | Calculated count of eligible deals; not manually editable. |
| 12 | Sales Achievement % | Actual Won Sales divided by Sales Target. |
| 13 | Remaining Sales Target | Sales amount still required, with a minimum of zero. |
| 14 | Remaining Deals Target | Optional remaining deal count, with a minimum of zero. |
| 15 | Target Status | Upcoming, In Progress, Achieved or Missed. |
| 16 | Last Updated Date | Fixed date of the last relevant update. |

No additional worksheet columns are required for the approved first-release design.

## 3. Target period rules

- **Monthly:** first through last day of the selected calendar month.
- **Quarterly:** first through last day of the selected calendar quarter.
- **Annual:** January 1 through December 31 of the selected year.
- **Custom:** any valid user-defined date range.
- Period Start Date must be on or before Period End Date.
- Standard period dates must match the selected calendar period type.

## 4. Eligible deal calculations

Actuals are sourced from the Deals & Pipeline worksheet. A deal contributes only when:

- Its status is Closed Won.
- Its Actual Close Date falls within the target period, inclusive.
- It has a valid, unique Deal ID and valid sales value.
- Its owner matches the individual target or qualifies for the team target.
- Its currency is compatible with the workbook reporting currency.

Exclude open deals, Lost deals, weighted pipeline values, out-of-period deals and invalid records. A Deal ID may contribute only once to any one target.

Actual Won Sales and Actual Won Deals are calculated values and must not be manually overwritten.

## 5. Individual and team targets

- An individual target includes eligible deals owned by the named individual.
- A team target includes eligible deals owned by members of that team.
- Team membership must be stored in Settings with effective start and end dates.
- Team attribution is determined using the owner's team membership on the deal's Actual Close Date.
- Later changes to team membership must not rewrite historical team results.
- A deal may count toward its owner's individual target and the relevant team target, but no more than once within each target.

## 6. Achievement and remaining calculations

- **Sales Achievement %** = Actual Won Sales ÷ Sales Target.
- **Remaining Sales Target** = greater of zero or (Sales Target − Actual Won Sales).
- **Remaining Deals Target** = greater of zero or (Won Deals Target − Actual Won Deals), when a Won Deals Target is supplied.
- Sales Target must be greater than zero; invalid or missing values must be flagged rather than causing misleading percentages.
- Won Deals Target is optional. If supplied, it must be a valid non-negative whole number.

Achievement rules:

- If only a sales target is supplied, the sales target determines achievement.
- If only a deal-count target is supplied, the deal-count target determines achievement.
- If both are supplied, both must be met.
- A target with neither a valid sales target nor a valid deal-count target is invalid. Because Sales Target is required and must be positive, every valid target has a sales goal.

## 7. Target status rules

| Condition | Status |
|---|---|
| Current date is before Period Start Date | Upcoming |
| Current date is within the period and required goal(s) are not yet met | In Progress |
| Required goal or goals are met | Achieved |
| Period has ended and required goal(s) were not met | Missed |

Status calculations must use a consistent current-date evaluation. Last Updated Date is a fixed date value, not a volatile timestamp that changes merely because the workbook recalculates.

## 8. Currency consistency

- Use the workbook's configured reporting currency.
- Do not aggregate mixed currencies without an explicitly approved conversion policy and reliable conversion data.
- Deals with missing, invalid or incompatible currency information must be flagged and excluded from affected calculations.
- Currency exclusions must be visible to users so totals are not silently understated.

## 9. Corrections, recalculation and traceability

- Target actuals recalculate from the current valid state of the Deals & Pipeline worksheet.
- If a Closed Won deal is corrected, reopened or changed to Lost, its contribution is recalculated accordingly.
- Actuals are never manually editable.
- Missing or invalid Actual Close Dates must be flagged; do not infer or assign dates automatically.
- Users must be able to trace actual results back to the contributing Deal IDs.
- A corrected deal must not be counted twice.

## 10. IDs, duplicates and overlap

- Target IDs use the `TGT` prefix and a permanent unique sequence, e.g. `TGT-0001`.
- IDs are never reused, including after deletion.
- Imports preserve valid existing IDs.
- Duplicate IDs are blocked; no silent overwrite is allowed.
- ID allocation must use the CRM's durable monotonic sequence counter and issued-ID registry. A simple scan of currently visible IDs is insufficient.
- Warn about likely duplicate targets for the same owner, scope and period.
- Overlapping target periods are allowed and must not be automatically blocked.

## 11. Dashboard, Reports and Settings integration

**Dashboard** should summarize relevant target progress, achievement percentages, remaining amounts and statuses. It should support useful individual/team views where the CRM's shared design permits.

**Reports** should provide individual and team performance summaries for the selected periods.

**Settings** must hold the configuration needed for target owners, teams, effective-dated team membership, reporting currency, period rules and Target ID allocation.

No commissions, salaries or incentive compensation are included in this first release.

## 12. Data-entry and usability requirements

- Clearly distinguish editable input cells from calculated cells.
- Use validation for scope, period type, owner, dates and optional deal-count target.
- Provide clear warnings for invalid dates, missing owners, invalid currency and calculation exclusions.
- Support normal Excel sorting and filtering without breaking formulas or ID integrity.
- Keep the worksheet consistent with the shared CRM visual template system.
- Client-provided workflows, labels, branding and examples may override defaults during customization, without weakening data integrity.

## 13. Acceptance checks

The implementation must be tested against all of the following:

1. Create a valid individual target.
2. Create a valid team target.
3. Reject a period whose start date is after its end date.
4. Verify monthly calendar boundaries.
5. Verify quarterly calendar boundaries.
6. Verify annual calendar boundaries.
7. Accept a valid custom date range.
8. Reject zero and negative Sales Targets.
9. Accept an optional valid Won Deals Target and validate its value.
10. Generate unique permanent Target IDs.
11. Confirm deleted Target IDs are never reused.
12. Include eligible Closed Won sales correctly.
13. Exclude open and Lost deals.
14. Exclude deals outside the target period.
15. Match individual deals to the correct owner.
16. Attribute team deals using membership on Actual Close Date.
17. Confirm later team membership changes do not alter historical attribution.
18. Flag incompatible or invalid currency records and exclude them from affected totals.
19. Recalculate correctly after a deal is corrected, reopened or changed to Lost.
20. Calculate sales and deal-count achievement and remaining values correctly.
21. Calculate Upcoming, In Progress, Achieved and Missed statuses correctly.
22. Warn about duplicate targets while allowing legitimate overlapping periods.
23. Display accurate target summaries in the Dashboard and Reports.
24. Trace actual results to contributing Deal IDs.
25. Preserve normal sorting, filtering and data-entry behaviour.
26. Check workbook behaviour in Excel; check WPS as a secondary compatibility target.

These are specification acceptance requirements. They are not evidence that implementation or workbook tests have already passed.

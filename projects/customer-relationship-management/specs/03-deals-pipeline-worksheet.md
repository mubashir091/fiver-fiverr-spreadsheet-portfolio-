# CRM Stage 3 — Deals & Pipeline Worksheet Specification

Status: Draft implementation specification aligned with the approved CRM plan, Leads and Customers specifications, and the modular CRM architecture.

## Purpose

The Deals & Pipeline sheet tracks sales opportunities from discovery through a final Won or Lost outcome. It must support lead-linked opportunities, customer-linked opportunities, stage-based probability, weighted forecasting, expected closing dates, ownership, and useful pipeline reporting.

A Deal is an opportunity, not a Lead or Customer. One Lead or Customer may have multiple Deals. Do not force users to create a new Lead or Customer merely to record another opportunity.

## Table structure and column order

Use one standard Excel Table for the deal register, with one deal per row and filters. Keep any Deal Entry area outside the table on the same worksheet.

| Order | Column | Type | Entry / calculation | Rules |
|---:|---|---|---|---|
| 1 | Deal ID | Permanent text ID | Controlled system allocation | Required, unique and immutable; approved format DEAL-0001. Never based on row number. |
| 2 | Deal Name | Text | User entry | Required; short, meaningful opportunity name. |
| 3 | Deal Description | Text | User entry | Optional; scope, products/services or business need. |
| 4 | Lead ID | Permanent text ID | User selection / linked from Lead | Optional if Customer ID is supplied; when populated, must reference an existing Lead. Preserve after conversion. |
| 5 | Customer ID | Permanent text ID | User selection / set during conversion | Optional while an opportunity is Lead-only; required for a direct existing-customer deal. When populated, must reference an existing Customer. |
| 6 | Date Created | Date | Default to entry date; editable for legitimate backdating/import | Required valid date. |
| 7 | Deal Owner | Dropdown / text | Settings-managed owner list | Optional for a solo-user workflow; configurable. |
| 8 | Deal Stage | Dropdown | Settings-managed stage list | Required; default stages described below. |
| 9 | Stage Probability | Percentage | Derived from the selected stage in Settings | Calculated, not typed per deal by default. Each client can customize stage probabilities in Settings. |
| 10 | Deal Value | Currency | User entry | Required non-negative value; currency format follows Settings. |
| 11 | Weighted Forecast Value | Currency | Calculated | For open Deals only: Deal Value × Stage Probability. Blank or zero for Closed Won / Closed Lost so closed outcomes do not inflate the open pipeline forecast. |
| 12 | Expected Close Date | Date | User entry | Required for open Deals; valid date. May be updated as the opportunity changes. |
| 13 | Actual Close Date | Date | User entry at closure | Required for Closed Won and Closed Lost; blank for open Deals. |
| 14 | Lost Reason | Dropdown / text | User entry when Closed Lost | Required for Closed Lost; configurable reason list with Other / notes. Must be blank for open and Closed Won Deals. |
| 15 | Next Step | Text | User entry | Optional; concise next action. Detailed dated actions belong in Follow-ups & Tasks. |
| 16 | Last Updated Date | Date | System-maintained | Changes on meaningful Deal edits; not because of sorting, filtering or formula recalculation alone. |

## Default stages and outcome rules

The initial stage list is:

1. **Discovery** — opportunity identified and initial needs are being understood.
2. **Qualified** — opportunity meets the business's qualification criteria.
3. **Proposal** — an offer, quote or proposal has been prepared or sent.
4. **Negotiation** — terms, scope or price are being discussed.
5. **Closed Won** — the opportunity was successfully won.
6. **Closed Lost** — the opportunity ended without a sale.

The stage list and stage probabilities must be editable through Settings. The initial default probabilities are:

| Deal Stage | Default Probability |
|---|---:|
| Discovery | 10% |
| Qualified | 25% |
| Proposal | 50% |
| Negotiation | 75% |
| Closed Won | 100% |
| Closed Lost | 0% |

These are starting defaults, not universal sales benchmarks. A client may change the stages and probabilities to match their actual sales process. Probability values must be valid percentages from 0% to 100%.

### Stage and closure safeguards

- Open stages are Discovery, Qualified, Proposal and Negotiation by default.
- Closed Won and Closed Lost are terminal outcomes for normal use.
- Closed Won requires a valid Actual Close Date and must not have a Lost Reason.
- Closed Lost requires a valid Actual Close Date and a Lost Reason.
- Open Deals require an Expected Close Date and must not retain an Actual Close Date or Lost Reason.
- A Deal cannot be both Won and Lost.
- Moving a Deal from one open stage to another updates its Stage Probability through Settings; users must not type over the calculated probability.
- Reopening a closed Deal or correcting an accidental closure must use a controlled correction process. It must clear or revise closure fields consistently and preserve the history of the decision in the Activities record or another approved audit mechanism.
- Changing a Deal stage must not delete the Deal or its linked Leads, Customers, Activities or Tasks.
- Do not infer Closed Won merely because a payment or activity is recorded; closure is an explicit Deal-stage decision.

## Deal creation and relationship rules

A Deal must be associated with at least one valid Lead ID or Customer ID.

- A new opportunity may be linked to a Lead before the Lead becomes a Customer. Customer ID may remain blank until conversion.
- A Deal may be created directly for an existing Customer, with Customer ID populated and Lead ID blank.
- If both Lead ID and Customer ID are populated, the Customer ID must match the Customer linked to that Lead, where the Lead has already been converted. Flag mismatches for correction; do not silently rewrite either ID.
- When a linked Lead is converted, preserve the Deal's Lead ID and populate its Customer ID with the resulting Customer ID. Do not replace the Lead ID.
- One Lead or Customer may have multiple Deals. Do not enforce one Deal per Lead or Customer.
- A Deal must not be linked to a fabricated or nonexistent Lead or Customer.
- If a linked Lead is not yet converted, keep the Deal visible in the pipeline and report it as Lead-linked / not yet customer-linked where useful.
- A Customer's profile belongs in Customers; lead qualification belongs in Leads; the opportunity and its commercial value belong in Deals & Pipeline.

## Probability and forecasting calculations

- Stage Probability is looked up from the configurable Settings stage-probability mapping. If a stage has no valid configured probability, flag the Deal and exclude it from weighted forecasts until corrected.
- Weighted Forecast Value for an open Deal = Deal Value × Stage Probability.
- Closed Won and Closed Lost Deals are excluded from the open weighted pipeline forecast.
- Report Closed Won value separately as won business; do not mix it into open pipeline value.
- Report Closed Lost value separately where useful; do not count it as open pipeline.
- Open Pipeline Value = sum of Deal Value for open Deals.
- Weighted Open Pipeline = sum of Weighted Forecast Value for open Deals.
- Forecast by expected close period must use Expected Close Date for open Deals. Closed outcomes should be reported by Actual Close Date.
- Do not count a Deal more than once in totals, even when it has both Lead ID and Customer ID.
- Empty or invalid Deal Value, probability or date values must not silently produce misleading forecast totals. Flag invalid records and exclude them from affected calculations with a visible data-quality warning.

## Duplicate review

- Multiple Deals for the same Lead or Customer are valid.
- Same normalized Deal Name for the same Customer (or same Lead when not yet converted) is a possible duplicate warning, not automatic rejection.
- Do not treat the same Deal Name across different customers as a duplicate by itself.
- A warning must identify the suspected existing Deal for comparison.
- Never silently merge, overwrite or reject a Deal based only on a possible duplicate. The user reviews and chooses whether to continue or cancel.
- Imported duplicate Deal IDs must be blocked and reported.

## Validation and data quality

- Deal ID is required, unique and immutable.
- Deal Name, Date Created, Deal Stage and Deal Value are required.
- At least one valid Lead ID or Customer ID is required.
- Deal Stage must use the configured list; Stage Probability must resolve to a valid percentage between 0% and 100%.
- Deal Value must be a valid non-negative number.
- Open Deals require Expected Close Date and must not contain Actual Close Date or Lost Reason.
- Closed Won requires Actual Close Date and no Lost Reason.
- Closed Lost requires Actual Close Date and Lost Reason.
- Dates must be valid Excel dates. Flag an Expected Close Date earlier than Date Created for review; do not automatically block legitimate backdated or corrected records.
- Owner values must use the configured list when owner dropdowns are enabled.
- Validate all linked Lead and Customer IDs against their source tables.
- Imported records must not silently overwrite existing Deals or create broken relationships.

## Relationships with other worksheets

- **Leads:** A Deal may reference a Lead before conversion. Keep that Lead ID permanently after conversion.
- **Customers:** A Deal may reference a Customer directly or receive Customer ID during Lead conversion.
- **Activities:** Activities may link to Deal ID and, where relevant, Lead ID and Customer ID. Important stage changes and closure decisions should be traceable through Activities.
- **Follow-ups & Tasks:** Tasks may link to Deal ID and may also link to the related Lead and/or Customer. Deal next steps with a due date should be managed as Tasks rather than duplicated as untracked text.
- **Sales Targets:** Won Deal values may contribute to actual sales performance only under the agreed target-measurement rules. Open weighted pipeline must not be counted as realized sales.
- **Reports and Dashboard:** Use Deal ID as the unique opportunity key. Summaries should distinguish open pipeline, weighted open pipeline, Closed Won, Closed Lost, stage distribution, owner performance and expected close periods.

## Usability and presentation

- Provide a compact Deal Entry area outside the main register, on the same worksheet. Explain that a Deal needs at least one valid Lead or Customer link.
- Keep the main register as a standard Excel Table; do not use merged cells inside it.
- Enable filters and sensible column widths; wrap Deal Description and Next Step.
- Use suitable formats for IDs, dates, currency and percentages.
- Freeze the table header and, where practical, Deal ID and Deal Name without freezing so many columns that normal browsing becomes awkward.
- Visually distinguish editable fields from calculated/system-maintained fields using the shared workbook style system.
- Use conditional formatting for meaningful states: open stages, Closed Won, Closed Lost, overdue expected close dates and missing/invalid links. Formatting must support, not replace, actual stage and validation data.
- Protect Stage Probability, Weighted Forecast Value and system-maintained fields without blocking normal data entry, filtering or sorting.
- Test table expansion, formulas, sorting, filtering and protection in Excel. Record WPS compatibility separately.
- Do not rely on unapproved macros or untested automation.

## Import rules

- Preserve valid existing Deal IDs during import; reject and report duplicate IDs.
- Allocate new IDs through the same persistent allocator used for direct entry.
- Validate required fields, stage/probability mappings, values, dates, Lead IDs and Customer IDs.
- Check possible duplicate Deals using the related Lead/Customer and normalized Deal Name.
- Do not silently overwrite existing Deal records or silently repair mismatched links.
- Produce an actionable report of accepted, rejected and flagged rows. An import must not leave broken references.

## Acceptance checks before this sheet is considered complete

1. A Deal can be created for a Lead before conversion, for a Customer directly, or for both when the relationship is valid.
2. A Deal without both a valid Lead ID and a valid Customer ID is blocked.
3. A Lead-linked Deal retains its Lead ID after conversion and receives the correct Customer ID.
4. One Lead or Customer can have multiple Deals without false duplicate rejection.
5. New Deals receive unique permanent IDs that remain unchanged after sorting, filtering, row insertion and deletion.
6. Imported valid IDs are preserved; duplicate IDs are blocked and reported; new IDs are allocated without reusing retired IDs.
7. Default stages and probabilities load from Settings and can be customized without changing the calculation code.
8. Changing a Deal Stage updates Stage Probability correctly; invalid or missing probability mappings are visibly flagged.
9. Weighted Forecast Value equals Deal Value multiplied by Stage Probability for open Deals and is excluded for closed outcomes.
10. Open Pipeline Value, Weighted Open Pipeline, Closed Won value and Closed Lost value are reported separately without double-counting.
11. Open Deals require Expected Close Date and have no Actual Close Date or Lost Reason.
12. Closed Won requires Actual Close Date and no Lost Reason; Closed Lost requires Actual Close Date and Lost Reason.
13. Duplicate warnings identify possible matches but do not silently merge, overwrite or reject records.
14. Invalid values, dates, stages and linked IDs are flagged and do not silently distort forecasts.
15. Activities and Tasks can link to the Deal and preserve related Lead/Customer references.
16. Sorting, filtering, table expansion and ordinary data entry do not break formulas, IDs or relationships; protected fields do not block normal use.
17. The sheet remains usable in Excel; secondary WPS checks are recorded separately.

## Dependencies

- **Settings:** configurable deal stages, stage probabilities, lost-reason list, owner list, currency/date conventions and persistent Deal ID counter.
- **Leads:** Lead ID and Customer ID references; conversion must preserve Lead links.
- **Customers:** Customer ID validation and customer relationship.
- **Activities:** Deal-linked activity types and history for stage changes / closure events.
- **Follow-ups & Tasks:** Deal-linked task references and due dates.
- **Sales Targets:** agreed distinction between won actuals and open weighted pipeline.
- **Reports and Dashboard:** pipeline totals, weighted forecasts, stage and owner breakdowns, and close-period summaries.
- **Modular CRM foundation:** deal fields and validation rules must be represented in shared schema/configuration modules rather than duplicated as hard-coded values in worksheet-generation code. Client-customizable stages, probabilities, owners and lost reasons must be driven from Settings/configuration.

Do not implement cross-sheet formulas until dependent sheet structures and relationship rules are defined. This specification defines expected behaviour; it is not evidence that workbook implementation has passed these checks.


## Owner identity and closure-time attribution — architecture alignment addendum (12 Dec 2026)

This section aligns the Deal Owner field with the approved Settings and Sales Targets specifications. It does not add visible worksheet columns or change the approved 16-column Deals register.

- The visible **Deal Owner** value remains a readable Settings-managed selection. It must resolve unambiguously to a permanent **Owner ID** from the shared Settings Owners table. Display names are labels, never matching keys. If display names are duplicated, the selection must be disambiguated and resolved by stable Owner ID; the system must not guess.
- The workbook keeps the existing Deal Owner column. The authoritative Owner ID relationship is maintained in the central record store / controlled identity mapping, not by adding a seventeenth visible column or relying on a row number.
- On transition to **Closed Won**, the central service records a closure-attribution snapshot containing Workspace ID, Deal ID, Actual Close Date, Owner ID at closure and the owner's primary Team ID effective on that date. This snapshot is retained independently of later Deal Owner edits or later team-membership changes.
- Team membership is resolved from the Settings Team Membership History table using inclusive Effective From / Effective To dates. There must be exactly one primary team for the owner on the Actual Close Date for team attribution. Overlapping memberships are invalid and must not be resolved by choosing one arbitrarily.
- If the Deal has a valid Owner ID but no effective primary-team membership on the Actual Close Date, individual attribution may remain valid; the Deal is excluded from team-target actuals and shown with a data-quality warning. If no valid Owner ID can be resolved, the Deal cannot contribute to individual or team targets until corrected.
- A later Owner Name or Team Name change must not change stable identity. A later team transfer must not change the Team ID captured for an already-closed Deal.
- Changing a closed Deal's owner must not overwrite its closure snapshot. A correction requires an explicit reason and an auditable event preserving the previous Owner ID and Team ID, corrected Owner ID and Team ID, effective Actual Close Date, correction date, authenticated actor ID and reason. The previous snapshot and correction history must remain retrievable.
- Correcting Team Membership History must preserve the previous and corrected Team IDs and effective date ranges, correction date, authenticated actor ID and reason. It must not silently rewrite existing Deal closure snapshots; any resulting change to a Deal's historical target attribution requires a separate explicit attribution correction.
- Reopening or changing a Closed Won Deal to another outcome removes it from current Closed Won target actuals under the Stage 6 current-valid-outcome rule, but does not erase its prior closure/correction history. If it is later closed Won again, the new closure event is recorded while prior history is retained.
- The central database must persist the snapshot and correction events transactionally. A pure Python calculation/service object or a workbook cell is not a permanent audit log.

These are required service and data-contract rules. The core/attribution.py module is a pure, non-persistent prototype; it does not yet provide central storage, authorization, immutable database constraints or an Office Add-in workflow. Do not mark the Deals or Sales Targets worksheet complete until those integration requirements and the Stage 6 acceptance checks pass.

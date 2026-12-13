# Professional Excel CRM

An Excel-first, customizable CRM for small businesses. The approved product direction is a macro-free Excel workbook with an Office Add-in and a central database as the authoritative record store. Excel Desktop and Excel for the web are the intended primary clients, subject to proof-of-concept and compatibility testing.

## Project status

Foundation prototype. The current Python modules validate records and demonstrate persistent ID behavior, but they are not a complete CRM, workbook integration, Office Add-in, central API or production database implementation. No production hosting provider or deployment model has been selected.

## Initial development setup

Use Python 3.11. Install the portfolio repository's shared dependencies when workbook generation is added.

From this project directory, run the foundation unit tests:

```bash
python -m unittest discover -s tests -v
```

## Foundation modules

- `config.py`: provisional capacities, canonical ID prefixes, approved general workbook defaults and structured default Deal stages. Unsupported legacy lead-scoring, fiscal-year and monitoring constants were removed after a repository-wide reference check; they are not V1 Settings.
- `schema.py`: shared entity identity, approved worksheet columns and conditional field requirements.
- `core/ids.py`: row-independent ID formatting and a transactional SQLite prototype for reservations, imported IDs, batch history and backups.
- `core/validation.py`: shared field, schema, duplicate and relationship validation. Workflow options support stable internal keys separated from client-editable display labels.
- `core/attribution.py`: pure prototype for stable Owner/Team ID resolution, effective-dated primary-team validation, workspace-scoped closure snapshots, and owner/team-history correction event objects requiring an authenticated actor and reason. It does not persist history; production storage belongs in the central database.
- `core/settings.py`: in-memory Settings data model and validation for stable option tables, historical option-key retention, workspace-scoped Owner/Team identities, effective-dated primary-team memberships, immutable identity changes, configurable Deal Stage probabilities/categories, and reporting currency checks. It also resolves Sales Target Owner selections to stable workspace-scoped IDs. Currency-code validation requires a current authoritative ISO 4217 catalog supplied by the caller. Currency changes with existing records are blocked unless migration is explicitly confirmed; the service does not perform that migration.
- `template/design_system.py`: imported shared Excel visual helpers from the approved `portfolio-design-system` branch. CRM workbook builders should use these shared dashboard, data-entry, report and form layouts, KPI cards, input/formula cues, chart styling and print-layout helpers rather than inventing project-specific visual styles.
- `core/record_entry.py`: create/update validation with registry-backed ID reservation and controlled system-date preparation. Multi-user Task assignment is required by default; a solo workflow must explicitly opt out.
- `core/system_fields.py`: prepares fixed Created Date, Last Updated Date and Task Last Completed Date values for controlled record entry/update. It preserves immutable IDs and creation dates, stamps only meaningful updates, ignores calculated-field-only changes and retains completion history when Tasks are reopened. It prepares values only; persistence and trusted workspace-local date sourcing remain the responsibility of the future central service/workbook workflow.
- `core/imports.py`: whole-batch validation, retry reconciliation and imported-ID registration. Multi-user Task assignment is required by default.

## Settings service stage — prototype only

The first Settings service stage is implemented and tested. It validates configuration snapshots but does not persist them. Option labels may be renamed while stable keys remain; historical options and identities are retained through deactivation rather than deletion. Owner/Team resolution is workspace-scoped, and primary-team membership uses inclusive effective dates with overlapping periods rejected. Deal Stage outcome categories are immutable across history; Won/Lost probabilities remain 100%/0%; used stages cannot be deactivated without a controlled mapping. Reporting Currency Code is checked against a caller-supplied authoritative ISO 4217 catalog, and currency changes with existing records require explicit migration confirmation. The service does not execute migrations or provide the catalog itself.

GitHub Actions Run 118 passed Python compilation and 214/214 unit tests. See the CRM Notion progress record for the detailed stage scope and remaining integration boundaries.

## Sales Target Settings-backed record entry — prototype integration

`build_record_entry_validation_context()` can now accept a Sales Target draft, Workspace ID, Settings Owner/Team snapshots and a controlled assignment date. It resolves the selected Owner or Team display value to its stable ID within that workspace before `validate_record_entry()` runs. Unknown, ambiguous, cross-workspace or inactive new assignments are rejected. Custom Individual/Team display labels can map to the stable scope keys. A caller may explicitly permit an inactive identity for a historical target, but must preserve the existing stable identity rather than treating that as permission to make a new inactive assignment.

GitHub Actions Run 126 passed Python compilation and 220/220 unit tests, including individual and team resolution, workspace isolation, inactive assignment handling and custom scope labels. This remains an in-memory service integration using the local SQLite ID prototype for tests; it is not a central database transaction or workbook workflow.

## Reusable visual design system — CRM integration

The shared design system and its documentation/catalogue have been copied into this branch without merging the separate `portfolio-design-system` branch or changing `main`. The CRM workflow watches `template/**`, adds the repository root to `PYTHONPATH`, and compiles the shared template package. Focused CRM integration tests cover dashboard/data-entry/report/form scaffolds and verify that shared theme application preserves formulas, data validation, charts, tables and freeze panes.

- CRM design-system integration Run 131 passed: 225/225 tests.
- Settings worksheet scaffold Run 139 passed after correcting safe copying of the navigation cell fill style.
- Professional dashboard component Run 144 passed: 237/237 tests, including new tests for filter dropdown controls, chart panel scaffolds, insight/action panels and invalid filter lists.
- The new `dashboard_filter_band` helper creates real Excel dropdowns, but it does not itself filter data; project formulas or pivot connections must consume its returned cells.
- The new `dashboard_chart_panel` helper creates a chart area and anchor; project code must insert a real chart backed by correct source data.
- The new `dashboard_insight_panel` helper creates a structured area for evidence-backed insights and actions.
- The detailed professional visualization standard is documented in `template/DESIGN_SYSTEM.md`.

These results prove the tested Python scaffolds only. A standalone Settings-only review workbook has now been generated and its PDF print rendering inspected with LibreOffice. No complete CRM workbook has yet been generated, and no CRM Dashboard has been built.

## Approved production architecture

- The Office Add-in is the Excel user interface.
- The central database is the authoritative source of CRM records.
- The central API owns authentication, workspace authorization, validation, permanent ID allocation, record writes and conflict handling.
- Record identity is `(Workspace ID, Entity ID)`.
- The master template remains untouched; each client company has its own workspace.
- Add-in panel edits save to the central database after confirmation.
- Direct worksheet edits synchronize while the add-in is active and connected. If the add-in is closed or inactive, changes are detected on reopen/reconnect and reconciled as pending work.
- Conflicting edits are never silently overwritten. Preserve both versions and require explicit resolution.
- The first release must not claim unconditional background synchronization while the add-in is closed.
- Keep the workbook macro-free; no VBA or local Python runtime is required for the intended client workflow.
- Android is limited to viewing and basic workbook editing in V1; WPS is a secondary compatibility target without a central-service integration promise until separately tested.

## SQLite ID registry — prototype only

The SQLite sidecar demonstrates transactional reservation, permanent non-reuse, batch identity and local concurrency against one shared database file. It is **not the approved production ID service** for the multi-user architecture. Do not deploy independent SQLite copies across employees or devices, and do not treat this prototype as the central database. Production ID issuance must be implemented by the central service with workspace-scoped identity and authorization.

The workbook-native reservation queue was rejected because separate workbook copies can issue the same preallocated ID and editable state can be reset. Preserve that failure evidence; do not use the queue as a production allocator.

## Import retry behavior demonstrated in the prototype

An identical retry with the same Batch ID and content is idempotent. Reusing a Batch ID with changed content is blocked. If matching rows already exist in the workbook, they are recognized during retry; if a saved row differs from the registered batch, reconciliation stops for manual review. This adapter registers IDs only; it does not yet commit workbook records or implement the production central-database import transaction.

## Specification source of truth

The approved CRM product specifications and client-facing project documentation live in `../customer-relationship-management/`. This directory is the implementation package: shared Python services, workbook generation and automated tests. Follow the approved specifications as the behavior source of truth. See [the modular architecture and foundation plan](../customer-relationship-management/specs/00-modular-architecture.md).

## Testing boundary

A green Python test run proves only the tested Python behavior. It does not prove Office Add-in lifecycle behavior, central database synchronization, multi-employee conflict handling, Excel Desktop/Web compatibility, deployment, workbook usability or WPS compatibility. Those require separate proof-of-concept and end-to-end tests.


## Settings worksheet visual review — first generated workbook

A dedicated generator and GitHub Actions workflow now produce a review-only Settings workbook and PDF artifact:

- Generator: `scripts/generate_settings_review.py`.
- Workflow: `.github/workflows/generate-crm-settings-review.yml`.
- Latest generated artifact: [Settings visual review run](https://github.com/mubashir091/fiver-fiverr-spreadsheet-portfolio-/actions/runs/48972374554).
- Latest CRM test run: [238/238 tests passed](https://github.com/mubashir091/fiver-fiverr-spreadsheet-portfolio-/actions/runs/48972383652).
- Generated workbook has exactly one worksheet (Settings), 10 approved sections, 27 Excel tables and 21 data validations.
- Verified workbook structure: freeze panes A11, worksheet protection enabled, landscape orientation, A3 paper size, one-page width scaling and defined print area.
- The first generated PDF exposed an overlapping navigation row and split table pagination. These were corrected by increasing the final navigation row height, wrapping cell text, sizing rows for readability, adjusting column proportions and using tested logical page breaks.
- Latest PDF output was inspected page by page: six logical A3 landscape pages, with each Settings section/table group kept intact. Repeated workbook title and guidance rows remain visible.
- Demo values are clearly identified as sample configuration (Northstar Demo CRM, USD); this is a visual review artifact, not a client workbook.

### Verification boundary

The workbook was generated with OpenPyXL and its PDF rendering inspected with LibreOffice Calc. The automated suite verifies the Settings builder and workbook structure, not every interactive behavior in Excel. Excel Desktop and Excel for the web visual/behavior checks remain outstanding; WPS remains a separate secondary compatibility check. The Settings service is still an in-memory prototype: this sheet does not persist to the central database, issue permanent IDs, execute currency migrations or create an automatic audit log. Do not present it as a finished production CRM.

### Next work

The CRM-shaped dashboard visual prototype is now generated and inspected. Next refine the reusable dashboard template based on that review, then continue the remaining approved CRM worksheet builders and build the real data-connected CRM Dashboard.


## CRM dashboard visual prototype — first data-connected proof

A standalone two-sheet prototype demonstrates the professional CRM dashboard direction without changing the approved 11-sheet production scope:

- Builder: `workbook/dashboard_prototype.py`.
- Generator: `scripts/generate_dashboard_prototype.py`.
- Live filter verification: `scripts/verify_dashboard_filters.py`.
- Workflow: `.github/workflows/generate-crm-dashboard-prototype.yml`.
- Generated artifact and PDF: [Dashboard prototype workflow](https://github.com/mubashir091/fiver-fiverr-spreadsheet-portfolio-/actions/runs/48974171572).
- CRM unit tests: [245/245 passed](https://github.com/mubashir091/fiver-fiverr-spreadsheet-portfolio-/actions/runs/48974171570).

### Prototype contents
- Exactly two visible sheets: `Dashboard` and `Sample Data`; no hidden support sheet.
- 24 clearly fictional CRM records for 2026.
- Five formula-driven KPI cards: Total Leads, Qualified Leads, Open Pipeline Value, Won Deals and Overdue Tasks.
- Four actual Excel dropdown filters: Reporting Period, Owner, Lead Source and Deal Stage.
- Three actual Excel charts: Deal Value by Stage, Leads by Source and Monthly Lead Trend. Chart panels use a restrained canvas with a clean outer border rather than dense cell-by-cell grid lines.
- Formula-driven insight/action statements.
- Visible chart-source summary tables on the Sample Data sheet; chart ranges are connected to these formulas.
- Dashboard and sample data print to a two-page A3 landscape PDF (one dashboard page, one sample-data page).

### Live filter integration evidence
The workflow recalculates a workbook copy in LibreOffice with Reporting Period = All, Owner = Alex and Lead Source = Website, then checks the cached KPI results against the underlying synthetic records:

- Total Leads: 3
- Qualified Leads: 2
- Open Pipeline Value: USD 49,000
- Won Deals: 1
- Overdue Tasks: 2

The workflow recalculates two filter combinations in LibreOffice and compares the KPI results with expected sample-data truth. The Owner + Source scenario and the Owner + Source + Deal Stage scenario both passed. This is stronger than merely checking that dropdowns and formulas exist, but it does not yet test every possible filter combination or Excel Desktop/Web behavior.

### Visual review and remaining boundaries
The generated PDF was inspected page by page. It shows a balanced KPI row, clear filter band, stage/source comparisons, a varying monthly trend and evidence-based insight statements. The sample data is explicitly labeled as synthetic. LibreOffice rendering is verified; Excel-native rendering, Excel recalculation, filter behavior in Excel Desktop/Web and WPS compatibility remain to be checked separately.

This is a visual and formula-integration proof-of-concept only. It is not the production CRM Dashboard, does not use real CRM records, and does not establish the production Office Add-in or central database integration.

### Next stage
Refine the shared dashboard template based on the prototype review (including chart proportions, spacing and source-to-dashboard wiring patterns), then build the remaining approved CRM worksheet builders in small tested stages. When the production Dashboard is built, replace synthetic ranges with the actual CRM records and approved calculations. Keep the Fiverr visualization benchmark in view, but do not copy its exact designs.

## Sales Targets worksheet — staged template integration

The first actual CRM worksheet using the verified reusable Data Entry family is now implemented:

- Builder: `workbook/sales_targets_sheet.py`.
- Test: `tests/unit/test_sales_targets_worksheet.py`.
- Review generator: `scripts/generate_sales_targets_review.py`.
- The worksheet preserves the approved 16-column order and creates `tblSalesTargets`.
- Cream input cells, blue calculated fields and grey system-managed fields are distinguished; IDs, calculated fields and Last Updated Date are protected.
- Seven validations cover non-empty text, scope, period type, valid dates, start/end ordering, positive Sales Target and optional positive whole-number Won Deals Target.
- Print setup: A3 landscape, one page wide, repeated title/header rows; freeze pane A6.
- GitHub Actions Run 210: [260/260 unit tests passed; workbook generation, LibreOffice PDF rendering and artifact upload succeeded](https://github.com/mubashir091/fiver-fiverr-spreadsheet-portfolio-/actions/runs/49013278101). The generated XLSX and PDF were retrieved and inspected.

### Deliberate integration boundary

This is the worksheet layout and input-validation stage, not a complete live Sales Targets workflow. Actual Won Sales, Actual Won Deals, achievement, remaining targets and status remain blank until the Deals worksheet and closure-time owner/team attribution source are integrated. Owner/team selection will then resolve through the stable Settings identities. Do not replace these calculations with manual inputs or simplistic formulas that ignore closure history. The existing pure Sales Target service remains the calculation source of truth.

Native Excel Desktop/Web behavior and WPS compatibility have not yet been verified. The review PDF was rendered with LibreOffice 26.2.7.3. Keep this work on `crm-foundation`; `main` remains untouched.


## Leads worksheet layout milestone — 12 December 2026

- Added `workbook/leads_sheet.py` with the approved 21-column Leads register and structured Excel Table `tblLeads`.
- Added a separate quick-intake panel above the register. It is a presentation scaffold only; it does not submit records or issue IDs.
- Integrated the reusable Data Entry template with a configurable start row so the intake panel remains separate from the filterable register.
- Applied editable-input, calculated-field and system-managed-field styling; protected system/calculated columns; date, dropdown, non-negative value, minimum identity, Lost Reason and Converted-state validations; and semantic status/overdue formatting.
- Added a review generator and included Leads workbook/PDF generation in the CRM foundation workflow.
- The A3 landscape PDF uses a compact 21-column layout. The actual PDF was visually inspected after LibreOffice rendering; the intake panel, register, field legend and implementation note fit on one page without obvious clipping.

### Verification — GitHub Actions Run 227

- [CRM Foundation Run 227](https://github.com/mubashir091/fiver-fiverr-spreadsheet-portfolio-/actions/runs/49016231008) completed successfully on `crm-foundation`.
- Python compilation passed; **270/270 unit tests passed**.
- Reusable template-family, Sales Targets and Leads review workbooks generated successfully; LibreOffice PDF rendering and artifact upload passed.
- Inspected the actual Leads XLSX: one Leads sheet, 21 columns, table `tblLeads` at `A13:U38`, freeze pane `A14`, 14 data validations, protected system/calculated columns and editable input cells.
- Inspected the actual one-page A3 landscape PDF. This verifies the LibreOffice-rendered review copy, not Excel Desktop/Web or WPS behavior.

### Deliberate implementation boundary

This milestone is the Leads worksheet layout and validation scaffold, not a complete operational Leads workflow. Permanent central ID allocation, saving from the intake panel, duplicate-match review, controlled Lead-to-Customer conversion, Settings-backed live dropdowns, Last Contact Date and Next Follow-up Date remain unimplemented. Those depend on the central CRM service and the Customers, Activities and Tasks workflows. Do not advertise these functions as live until their end-to-end behavior is implemented and tested.

### Next staged work

Build the Customers worksheet using the approved specification and reusable Data Entry template. Verify it independently before moving to Deals & Pipeline and closure-time Owner/Team attribution.


## Customers worksheet layout milestone — 12 December 2026

- Added `workbook/customers_sheet.py` with the approved 18-column Customers register and structured Excel Table `tblCustomers`.
- Added a separate quick-intake panel with Customer Type, identity, contact, status and owner fields. It is a presentation scaffold only; it does not submit records or perform Lead conversion.
- Integrated the reusable Data Entry template with editable-input, calculated-field and system-managed-field styling; protected Customer ID, Origin Lead ID, Last Updated Date and Activity/Task-derived date fields.
- Added date, Customer Type, Customer Status and conditional identity validations. The rules require a Company for Business customers and at least one name field for Individual customers.
- Added status and overdue-follow-up conditional formatting, a review generator, and Customers workbook/PDF generation in the CRM foundation workflow.
- The A3 landscape PDF was visually inspected after LibreOffice rendering; the quick-intake panel, register, field legend and implementation note fit on one page without obvious clipping.

### Verification — GitHub Actions Run 232

- [CRM Foundation Run 232](https://github.com/mubashir091/fiver-fiverr-spreadsheet-portfolio-/actions/runs/49016665813) completed successfully on `crm-foundation`.
- Python compilation passed; **278/278 unit tests passed**.
- Reusable template-family, Sales Targets, Leads and Customers review workbooks generated successfully; LibreOffice PDF rendering and artifact upload passed.
- Inspected the actual Customers XLSX: one Customers sheet, 18 columns, table `tblCustomers` at `A13:R38`, freeze pane `A14`, nine data validations, editable input cells and protected calculated/system-managed fields.
- Inspected the actual one-page A3 landscape PDF. This verifies the LibreOffice-rendered review copy, not Excel Desktop/Web or WPS behavior.

### Deliberate implementation boundary

This milestone is the Customers worksheet layout and validation scaffold, not a complete operational Customers workflow. Central permanent ID allocation, saving from the intake panel, duplicate-match review, controlled Lead conversion, live Settings-backed dropdowns, Last Contact Date and Next Follow-up Date remain unimplemented. Customer Owner resolution through the shared Settings Owners table is also pending. Do not advertise these functions as live until end-to-end behavior is implemented and tested.

### Next staged work

Build Deals & Pipeline using its approved specification and the reusable Data Entry template, including closure-time Owner/Team attribution needed by Sales Targets. Verify that worksheet independently before connecting Sales Targets actuals and later building the production Dashboard and Reports.


## Deals & Pipeline worksheet layout milestone — 12 December 2026

- Added `workbook/deals_sheet.py` with the approved 16-column opportunity register and structured Excel Table `tblDeals`.
- Added a separate quick-intake panel with Deal Name, Lead ID, Customer ID, Deal Stage, Deal Value, Expected Close Date, Deal Owner and Next Step. It is a layout scaffold only; it does not save records or allocate IDs.
- Integrated the reusable Data Entry template with editable-input, calculated-field and system-managed-field styling; protected Deal ID, Last Updated Date, Stage Probability and Weighted Forecast Value.
- Added validations for required Deal Name, Date Created, Deal Stage and non-negative Deal Value; at least one Lead/Customer link; and the Open / Closed Won / Closed Lost date and Lost Reason rules.
- Added default stage and Lost Reason dropdowns, semantic Won/Lost formatting, overdue expected-close formatting, and a warning when Expected Close Date precedes Date Created.
- Added a review generator and included Deals & Pipeline workbook/PDF generation in the CRM foundation workflow.
- The A3 landscape PDF was visually inspected after LibreOffice rendering; the intake panel, register, field legend and implementation note fit on one page without obvious clipping.

### Verification — GitHub Actions Run 238

- [CRM Foundation Run 238](https://github.com/mubashir091/fiver-fiverr-spreadsheet-portfolio-/actions/runs/49017263475) completed successfully on `crm-foundation`.
- Python compilation passed; **286/286 unit tests passed**.
- Reusable template-family, Sales Targets, Leads, Customers and Deals & Pipeline review workbooks generated successfully; LibreOffice PDF rendering and artifact upload passed.
- Inspected the actual Deals XLSX: one Deals & Pipeline sheet, 16 columns, table `tblDeals` at `A13:P38`, freeze pane `A14`, 14 validations, editable input cells and protected calculated/system-managed fields.
- Inspected the actual one-page A3 landscape PDF. This verifies LibreOffice rendering, not Excel Desktop/Web or WPS behavior.

### Deliberate implementation boundary

This milestone is the Deals layout and validation scaffold, not a complete operational Deal workflow. Stage Probability and Weighted Forecast Value are not yet connected to Settings; Deal Owner and stage dropdowns are not yet live Settings-backed selections; Lead/Customer IDs are not yet checked against source registers; duplicate review and controlled stage transitions are not connected. The closure-attribution service prototype exists, but durable Owner/Team snapshots, correction history and Sales Target actuals must be persisted and reconciled by the future central CRM service. Do not treat weighted pipeline or Sales Target actuals as live.

### Next staged work

Connect Deals to Settings and the shared Lead/Customer validation services, then implement the controlled closure workflow that persists immutable Owner/Team attribution snapshots and correction events. Only after those source workflows pass their own tests should Sales Targets actuals and the production Dashboard/Reports be connected.


## Controlled Deal closure attribution milestone — 12 December 2026

- Added `core/deal_closure.py` as a pure workflow adapter over the existing identity and attribution services.
- A first transition from an Open stage to Closed Won or Closed Lost prepares an immutable closure snapshot using Workspace ID, Deal ID, Actual Close Date, stable Owner ID and the primary Team ID effective on that date.
- An unchanged closed Deal reuses exactly one matching snapshot; it does not recalculate history from current team membership.
- A historical Owner correction requires a reason and authenticated actor, and returns both a replacement snapshot and an audit event. Owner matching uses stable Owner IDs, not display-name equality.
- Reopening a closed Deal, changing its closed outcome or changing its Actual Close Date is blocked until a dedicated audited correction workflow exists.
- Missing Owner or Team history remains visible as warnings; unresolved attribution is not guessed. Team targets must exclude Deals without a valid Team snapshot.

### Verification — GitHub Actions Run 242

- [CRM Foundation Run 242](https://github.com/mubashir091/fiver-fiverr-spreadsheet-portfolio-/actions/runs/49017833482) completed successfully on `crm-foundation`, code/test commit `7ae546db3b1ef2c82d8f858973bacfa8521e6cd7`.
- Python compilation passed; **303/303 unit tests passed**.
- The workflow also regenerated the reusable template, Sales Targets, Leads, Customers and Deals review workbooks and completed LibreOffice PDF rendering and artifact upload.

### Persistence boundary

This adapter prepares results only; it does not persist the Deal, closure snapshot or correction event. The future central CRM service must save the Deal update and its snapshot/correction event atomically, preserve all prior snapshots, and provide reconciliation and audit history. Until that persistence workflow is implemented and tested, Sales Target actuals must not be treated as automatically updated or production-ready.


## Settings-backed Deal validation milestone — 13 December 2026

- Added `core/deal_settings.py` as a side-effect-free Deal preparation adapter using the existing Settings and shared `validate_record()` services.
- Resolves a Deal Stage by stable Stage Key or current Stage Name from `tblDealStages`; only active configured stages are accepted. Custom display labels remain supported without changing the canonical Won/Lost workflow meaning.
- Reads Stage Probability from Settings and prepares Weighted Forecast Value as Deal Value × configured probability. Invalid stages or monetary values do not produce a calculated forecast.
- Resolves Deal Owner to a stable Owner ID inside the requested Workspace ID, using the Owner's effective dates and active status. Blank Owner remains permitted and is not invented.
- Validates Lost Reason against active `tblDealLostReasons` options; missing, inactive, duplicate or malformed Settings options fail closed.
- Requires an explicitly workspace-scoped context containing Lead, Customer and Deal snapshots. Supplied Lead ID and Customer ID values are checked against the actual source records by the shared relationship validator. Both links may be supplied, but each must be valid; at least one is required by the shared Deal schema.
- Create and update operations are distinguished. An update must identify an existing Deal in the same workspace; a create cannot reuse an existing Deal ID.
- This remains a preparation/validation adapter. It does not persist Deals, allocate IDs, update the workbook dropdown UI, or write closure snapshots. The central API/database must supply the workspace-scoped Settings and record snapshots and persist the approved change.

### Verification — GitHub Actions Run 249

- [CRM Foundation Run 249](https://github.com/mubashir091/fiver-fiverr-spreadsheet-portfolio-/actions/runs/49065422185) completed successfully on `crm-foundation`, commit `b9d8ad4ea511fb95f75f431c5639bf778deb9b16`.
- Python compilation passed; **326/326 unit tests passed**.
- Reusable template-family, Sales Targets, Leads, Customers and Deals review workbooks generated; LibreOffice PDF rendering and artifact upload passed.
- The test suite includes 23 new Deal Settings integration cases covering stage settings, custom labels, probability/weighted forecast, lost-reason options, owner resolution, workspace isolation, Lead/Customer relationships, and create/update identity rules.
- LibreOffice rendering confirms existing review workbooks still generate. It does not verify live Settings dropdowns or Excel Desktop/Web/WPS behavior.

### Next staged work

Connect the Deals worksheet UI to the Settings tables in a combined workbook build: Settings-backed Stage, Owner and Lost Reason dropdowns, and formulas for Stage Probability and Weighted Forecast Value. Then inspect the actual combined XLSX/PDF and test that changing Settings values updates the Deal calculations as expected. Keep the central persistence boundary explicit.


## Combined Deals + Settings workbook integration milestone — 13 December 2026

- Added `workbook/deals_settings_integration.py` to connect the Deals worksheet to the Settings sheet in one workbook.
- Replaced provisional static lists with Settings-backed dynamic named lists for active Deal Stages, active Owners and active Lost Reasons. Applied them to the register and quick-intake Stage/Owner fields.
- Stage Probability now looks up the configured Probability from `tblDealStages`; Weighted Forecast Value calculates Deal Value × Stage Probability. Both remain protected calculated fields.
- The first LibreOffice PDF render exposed `Err:507` in formulas that used structured table references. Corrected the formulas to use direct Settings worksheet cell ranges and ordinary Deal cell references.
- Re-rendered and inspected the combined A3 landscape PDF. The Deals page now displays without formula errors; the intake panel, register and implementation boundary remain visible. The combined review is seven A3 pages because it includes the complete Settings sheet plus Deals.
- The combined workbook retains the full Settings table set and the 16-column `tblDeals` register, with 16 validations and dynamic named-list references.

### Verification — GitHub Actions Run 256

- [CRM Foundation Run 256](https://github.com/mubashir091/fiver-fiverr-spreadsheet-portfolio-/actions/runs/49065770611) completed successfully on `crm-foundation`, commit `1aa491da793e2727f84223ee9183e0beea36246e`.
- Python compilation passed; **333/333 unit tests passed**.
- All individual review workbooks and the combined Settings + Deals workbook generated; LibreOffice PDF rendering and artifact upload passed.
- The actual combined XLSX was inspected: Settings tables and defined names survived save/reload; formulas reference Settings cell ranges; Stage/Owner/Lost Reason dropdown validations point to the named lists; calculated cells remain locked.
- The actual combined PDF was visually inspected after correcting the formula issue. This verifies LibreOffice rendering only. Excel Desktop/Web dropdown interaction and formula recalculation still need real Excel testing; WPS remains secondary and unverified.

### Remaining integration boundary

The Settings dropdowns are workbook-level convenience controls, not authorization or persistence. The central service must revalidate active options, Owner/workspace identity, Lead/Customer relationships, IDs and closure history. The workbook does not save Deals or immutable closure snapshots to the central database. The Settings table UI and dynamic dropdown formulas should be tested in Excel Desktop and Excel for the web before treating them as supported.

## Transactional closure-attribution persistence design — 13 December 2026

- Added `database/closure_attribution.sql` as a provider-neutral logical schema for Deals, append-only closure snapshot history, append-only correction audit events and idempotent persistence commands.
- Added `core/closure_persistence.py` with a repository Protocol and a SQLite conformance adapter. SQLite is explicitly local/test-only; it is not the selected production provider and must not be deployed as a shared CRM database.
- Closing a Deal writes the Deal state and first closure snapshot in one transaction. Owner/Team IDs are captured as immutable values for the Actual Close Date.
- Historical attribution corrections append a new snapshot version and an audit event with previous/corrected IDs, effective close date, correction timestamp, actor ID and reason. Earlier history is never overwritten or deleted.
- Commands require idempotency keys. Replaying the same key and payload returns the original result; reusing a key with a different payload is rejected. Expected Deal/snapshot versions prevent stale writes.
- Added unit tests for atomic rollback, immutable history, correction audit trail, idempotent retries, conflicting idempotency keys, stale-version rejection and two-connection concurrency.
- Provider hosting, authenticated identity integration, authorization policies, production migrations and backups remain explicitly unimplemented pending a separate provider/deployment decision. The SQLite adapter proves the transaction contract only; it is not production persistence.

## Historical closure persistence and final Reports integration — 13 December 2026

### Persistence design and test adapter

- Added `database/closure_attribution.sql` with logical tables for workspace-scoped Deals, append-only closure attribution history, append-only correction audit events and idempotent persistence commands.
- Added `core/closure_persistence.py` with the `ClosureAttributionRepository` contract and a SQLite conformance adapter for local tests.
- Deal closure writes the Deal outcome/date and first immutable Owner ID/Team ID snapshot in one transaction. The first snapshot is version 1.
- Historical attribution correction appends a new snapshot version and an audit event containing the prior/corrected Owner and Team IDs, effective Actual Close Date, correction date, actor ID and reason. Previous snapshots and audit rows cannot be updated or deleted through the adapter.
- Optimistic Deal/snapshot version checks prevent stale writes. Idempotency keys return the original result for an identical retry and reject reuse with a different payload. The repository exposes the latest snapshot per Deal separately from the full append-only history.
- Tests cover atomic Deal+snapshot rollback, atomic correction+audit rollback, immutable history, corrected Deal owner display, latest-snapshot selection, idempotent retry, conflicting keys, stale versions and independent-connection concurrency.

### Final two report integrations

- Added `workbook/historical_sales_reports_integration.py` to connect Sales Performance and Sales Targets to a trusted feed containing the latest persisted closure snapshot per Deal.
- Sales Performance aggregates Closed Won bookings by the historical Owner ID/Team ID pair, filtered by Actual Close Date and selected historical identities. It excludes unresolved attribution, missing/mismatched snapshots, invalid Deal values and every row sharing a duplicate Deal ID.
- Sales Targets resolves the target owner/scope to a stable Owner ID or Team ID from Settings using the target period start date. Actuals use eligible Closed Won bookings and the latest snapshot; target-period validation and the existing pure target calculation remain authoritative.
- Report filters do not change the calculated values written to the Sales Targets worksheet. Filters narrow the report output only.
- Duplicate/blank Target IDs are excluded. Data-quality warnings and detail overflow counts are surfaced; report rows are not silently truncated.
- Added `scripts/generate_historical_sales_reports_review.py` and included the final two reports in the CI PDF review artifact.

### Full Reports audit and verification

- All nine report sections have generated review outputs: Lead Pipeline & Conversion; Lead Source Performance; Customer Directory; Deals & Pipeline; Won/Lost Analysis; Sales Performance; Activities & Engagement; Tasks & Follow-ups; Sales Targets.
- Reviewed the nine-section Reports scaffold PDF and the nine individual report pages across the staged integration review workbooks. Filters, KPI cards, detail tables, source notes, navigation and A3 landscape print layouts were visually inspected.
- LibreOffice recalculation/filter checks passed for the four formula-driven report groups (Lead reports, Customer Directory, Deals/Won-Lost, Activities/Tasks). Sales Performance and Sales Targets passed their integration/unit tests and generated PDF review; their values are generated from the trusted snapshot feed rather than live Excel formulas.
- GitHub Actions [Run 49097671388](https://github.com/mubashir091/fiver-fiverr-spreadsheet-portfolio-/actions/runs/49097671388) completed successfully on `crm-foundation`.
- Tested commit: `9a8a64c2997cb72cdeed1432cef704b9474dcc60`.
- Python compilation passed; **442/442 unit tests passed**. All review workbook generation, LibreOffice report checks, PDF rendering and artifact upload steps passed.
- `main` remains untouched.

### Production and client-verification boundary

- SQLite is only a local conformance/test adapter. It is not the approved multi-user production database and must not be deployed as the shared source of truth.
- Production provider/hosting, authenticated actor context, workspace authorization, production migrations, backups/recovery and central API deployment remain pending a separately approved provider decision.
- Sales Performance and Sales Targets are generated report snapshots. They are not a live database connection inside Excel; a trusted service must regenerate them after CRM changes.
- The full nine-section audit was performed across the nine-section scaffold and staged report integration review workbooks, not as a single fully connected all-in-one operational workbook.
- Excel Desktop and Excel for the web end-to-end testing remains outstanding. LibreOffice verification does not certify Excel behavior.


# CRM Architecture Stage — Modular Architecture & Foundation Specification

Status: Approved architecture baseline, updated 12 Dec 2026. The original SQLite registry remains a tested single-file prototype only; subsequent user approval selects an Office Add-in with a central database as the production architecture. Implementation and compatibility remain incomplete until their tests pass.

## 1. Purpose and authority

The architecture must turn the approved 11 worksheet specifications into one consistent, reusable, testable Excel-first CRM foundation.

The approved worksheet specifications in `projects/customer-relationship-management/specs/` are the product behavior source of truth. Shared code, workbook layouts, tests and client instructions must conform to them. If a code default or older foundation document conflicts with an approved worksheet specification, do not silently preserve the legacy behavior. Record the conflict and resolve it through this architecture plan.

The first release remains:
- Exactly 11 worksheets: Dashboard, Leads, Customers, Deals & Pipeline, Activities, Follow-ups & Tasks, Sales Targets, Reports, Import & Validation, Settings and Instructions.
- No separate Companies worksheet.
- Microsoft Excel as the primary target; WPS as a secondary target requiring separate checks.
- Macro-free.
- Designed for small-business use and client customization without becoming an enterprise ERP.
- Built in small, independently tested stages, followed by one full workbook audit.

Approval of this architecture document will authorize the planned foundation changes only. It will not mean the workbook is complete or compatible until the corresponding tests and manual checks pass.

## 2. Repository folder roles

Two CRM-related directories already exist and must not be silently moved, renamed or overwritten:

- `projects/customer-relationship-management/`: authoritative product specifications, approved decisions and client-facing project documentation.
- `projects/professional-excel-crm/`: Python implementation package, shared foundation modules, workbook-generation code and automated tests.

Keep these paths distinct for now. Add clear cross-links in their READMEs so developers know which specification governs the implementation. Do not create a third competing CRM source folder. Any future consolidation requires a separate explicit review and must preserve history.

## 3. Shared module architecture

Keep business rules in reusable modules rather than hard-coding them separately in worksheet builders.

Proposed package responsibilities:

| Module / area | Responsibility |
|---|---|
| `config.py` | Approved defaults, provisional capacities, canonical ID prefixes, workbook targets and version metadata. |
| `schema.py` | Canonical entity definitions, field metadata, required/optional rules, types, calculated/system-managed fields and sheet mappings. |
| `core/ids.py` | ID formatting, reservation/issuance interface, monotonic counters, issued-ID registry validation and migration checks. |
| `core/validation.py` | Reusable field validation, conditional requirements, dropdown checks and structured validation issues. |
| `core/relationships.py` | Cross-record link validation, Lead conversion consistency, Deal/Activity/Task links and dependency checks. |
| `core/dates.py` | Fixed-date handling, date parsing, explicit locale/source-format validation and period boundaries. |
| `core/attribution.py` | Stable Owner/Team identity, effective-dated primary-team membership and historical attribution. |
| `core/imports.py` | Batch identity, staging, mapping, duplicate checks, validation summary, preview, commit/retry reconciliation and import history. |
| `core/custom_fields.py` | Supported custom-field metadata, data types, validation and import mapping without altering standard calculations. |
| `workbook/styles.py` | Shared design tokens: fonts, fills, borders, spacing, number formats, editable/calculated/system field styles and status treatments. |
| `workbook/components.py` | Reusable worksheet sections, entry areas, KPI cards, tables, navigation, legends and print components. |
| `workbook/charts.py` | Reusable chart presets and consistent chart formatting where a chart materially helps. |
| `workbook/printing.py` | Per-sheet print areas, orientation, scaling, repeated headings and overflow checks. |
| `sheets/` | One focused builder per approved worksheet, using shared schema, services, styles and components. |
| `tests/` | Unit, schema-contract, relationship, import, workbook-structure, formula and regression tests. |

The exact file layout may be refined during implementation, but responsibilities must remain separated. A sheet builder must not become the sole owner of business rules that other sheets also need.

## 4. Canonical data model and specification alignment

Rebuild shared schema metadata from Stages 1–10. Do not keep the current legacy field names merely because they already exist in `schema.py`.

Required alignment examples:

- Leads: use First Name, Last Name and Company as separately defined fields. The identity rule is at least one of those three, not a mandatory single Contact Name field. Use the approved Status field and permanent Lead ID.
- Customers: support Individual and Business identity rules; Business requires Company, while an Individual requires a known name. Do not require unapproved fields such as Customer Source unless the approved spec is amended.
- Deals: use the approved Deal Stage, Stage Probability, Deal Value, Expected Close Date, Actual Close Date and closure rules. At least one valid Lead or Customer relationship is required.
- Activities: Activity Date, Activity Type, Subject and Activity Status are required; at least one valid Lead, Customer or Deal link is required. Task ID alone does not satisfy this link requirement.
- Tasks: Due Date is optional. An open undated Task remains visible and is flagged for review. Internal Action may be unlinked; other Task Types require at least one valid CRM-record link.
- Sales Targets: use Period Start Date and Period End Date and the approved Target Scope, Period Type and calculated status rules.
- Reports, Dashboard, Import & Validation, Settings and Instructions must consume the approved source definitions rather than inventing competing fields or meanings.

Schema metadata must distinguish:
- Always-required fields.
- Conditionally required fields based on type or status.
- Optional fields.
- Calculated fields.
- System-managed fixed-value fields.
- Stable relationship keys.
- Display labels versus stable internal keys.

Do not represent conditional rules as a flat always-required list. Add explicit conditional validators and tests.

## 5. Permanent IDs and record integrity

### Canonical prefixes

Use the approved formats consistently:

| Record Type | Canonical Prefix |
|---|---|
| Leads | LEAD |
| Customers | CUST |
| Deals | DEAL |
| Activities | ACT |
| Tasks | TASK |
| Sales Targets | TGT |

The existing `LED` and `CUS` constants are legacy conflicts. Update code, tests and documentation to LEAD/CUST only after checking whether any issued IDs or real workbook data exist. If issued IDs exist, preserve them and create a documented migration/reference strategy; never silently rewrite IDs or break links.

### Required ID behavior

- IDs are permanent text values, unique across the lifetime of the workbook for their record type, and independent of row number, sort order, visible row count or filtered views.
- Use a monotonic next-sequence counter and durable issued-ID registry.
- Deleting, archiving or removing a source row must not make its ID available again.
- Imported valid IDs must be registered; duplicate IDs must be blocked against both current records and the registry.
- Imported sequence values must advance the next counter safely.
- Sequence width may expand beyond four digits without changing already-issued IDs.
- Owner IDs, Team IDs, option keys and Import Batch IDs also require stable identity and must not be reused.

### Macro-free implementation constraint

A normal Excel formula cannot reliably append to a permanent issued-ID registry or guarantee one-time ID issuance after a user edits or deletes rows. Do not claim that a formula-only ID generator solves this.

Prototype and test these two approaches before selecting the V1 workflow:

1. A controlled external issuance/import helper that reserves an ID, updates the persistent registry and writes the ID as a fixed value.
2. A workbook-native, protected reservation queue with an explicit issue/confirm process, where the registry retains issued IDs even after record deletion.

The preferred approach must be safe for ordinary client use, preserve exactly 11 worksheets, work without macros and provide a documented fallback. Protected backend ranges may live on the Settings worksheet if testing confirms they can be protected and maintained without creating another worksheet. Do not finalize the mechanism based on theory alone.

If neither approach can guarantee safe operation for the client's normal workflow, stop and present the limitation before promising automatic ID allocation.

## 6. Owners, Teams and historical attribution

- Store Owner ID and Team ID as stable keys; names are display labels only.
- The visible worksheet interface may show friendly names, but the underlying relationship must resolve unambiguously to stable IDs.
- Preserve inactive owners and teams for historical records; prevent their selection for new assignments.
- Preserve effective-dated primary-team membership history.
- Enforce at most one primary team per owner at a time in V1; prevent or flag overlapping date ranges.
- Attribute team target results using the owner's primary team on the Deal's Actual Close Date, as defined in Stage 6.
- A name change must not change identity or historical attribution.
- Corrections to historical ownership or membership must preserve old value, corrected value, effective date and reason in a controlled audit record.
- Do not use owner display names as calculation keys.

## 7. Dates, calculations and workflow services

### Fixed dates

Created Date, Last Updated Date, Last Completed Date, Conversion Date and other permanent timestamps must be stored as fixed values. Do not use volatile TODAY()/NOW() formulas as permanent timestamps.

Direct manual Excel edits cannot reliably trigger a timestamp update in a macro-free workbook. The architecture must define a controlled helper or a clearly documented manual fallback. Do not promise automatic edit tracking without an implemented and tested mechanism.

### Calculation ownership

- Activities are the source of truth for Last Contact Date.
- Qualifying open Tasks are the source of truth for Next Follow-up Date.
- Deals and configured stage probabilities are the source of open pipeline and weighted forecast.
- Closed Won Deals and Stage 6 attribution rules are the source of Actual Won Sales.
- Sales Targets use the Stage 6 rules; Settings may configure values but must not redefine formulas.
- Reports must use the same eligibility and calculation services as Dashboard where they report the same metric.
- Invalid source records must be excluded from affected calculations with visible warnings; never silently turn invalid data into zero or a misleading total.

Avoid duplicate formula logic across sheets. Centralize definitions and test boundary cases, including empty data, zero denominators, closed records, invalid relationships and date boundaries.

## 8. Import architecture

Implement Stage 8 as a controlled batch workflow, not as an unreviewed paste operation.

The shared import service must support:
- A unique Batch ID and retained import history.
- Source-to-CRM field mapping and visible unmapped columns.
- Staging separate from committed CRM records.
- Whole-batch validation against existing records and other valid staged records.
- Blocking errors, reviewable warnings and informational messages.
- Duplicate ID blocking and possible-duplicate warnings without silent merge/overwrite.
- Relationship validation and dependency handling.
- Explicit preview and user confirmation before commit.
- Accurate accepted, rejected, warning and failed counts.
- Partial-commit reporting and retry reconciliation using Batch ID.
- No unsupported rollback promise.

The workbook interface and the Python-side helper must have clearly defined responsibilities. If an action cannot be safely performed inside the macro-free workbook, document it as a controlled helper/service step rather than presenting a nonfunctional button or automatic process.

## 9. Customization and reusable visual templates

### Customization

- Treat Settings as the client configuration source for approved dropdowns, stage probabilities, owners, teams, contact/follow-up flags and display preferences.
- Stable option keys must remain separate from editable display labels.
- Deactivation is preferred to deletion when historical records use an option.
- Support up to five custom fields per supported record type only as a provisional design target. The actual supported number must be established by tests covering layout, data entry, validation, imports, sorting, formulas, reports and Excel compatibility.
- Custom fields must not silently alter standard relationships, KPIs or report formulas.

### Visual system

Create the reusable visual template system before building individual CRM worksheets. It must include:
- Shared color, typography, border, spacing and number-format tokens.
- Consistent section headers and navigation.
- Reusable entry areas and data tables.
- Clear editable/calculated/system-managed field treatments.
- KPI cards and chart styles where appropriate.
- Conditional-formatting conventions for status, overdue work and warnings.
- Per-sheet print profiles and overflow handling.
- Client branding hooks that do not change calculation or validation behavior.

Do not force charts, slicers or interactivity into areas where they add no practical value. Dashboard and report visuals should be purposeful, readable and editable in Excel where supported. Do not advertise WPS chart or slicer behavior until separately tested.

## 10. Capacity and performance

The current capacities in `config.py` are provisional, not proven product limits:

- Leads: 1,000
- Customers: 1,000
- Deals: 2,000
- Activities: 5,000
- Tasks: 2,000
- Sales Targets: 500
- Import staging: 1,000

Do not advertise these as guaranteed capacities until generation, formulas, validation, imports, filters, charts and print behavior are tested at and near the limits. Keep visible capacity warnings and never silently truncate data. If testing supports different capacities, update configuration, specifications and client instructions consistently.

## 11. Legacy configuration review

The current `config.py` includes:
- `fiscal_year_start_month`, which conflicts with Stage 6 calendar-year and calendar-quarter definitions.
- Lead scoring values and score weights that are not part of the approved Lead worksheet fields or V1 workflow.
- Monitoring thresholds for lead/customer inactivity and stale Deals that are not approved as V1 KPIs or alerts.
- Existing `LED` and `CUS` prefixes that conflict with the approved permanent ID formats.

Before removing or changing any of these values, perform a repository-wide reference check. If unused, remove them from active V1 configuration and tests. If referenced by legacy code, isolate them as deprecated/unused and ensure they do not affect the new CRM. Do not silently delete code that another portfolio project depends on.

The existing default currency and date format may remain provisional defaults, but the workbook must make them configurable through Settings and must not reinterpret existing amounts or dates when display settings change.

## 12. Testing and release gates

Use small, independent test stages.

### Gate A — Specification/schema contract
- Every approved worksheet field maps to a canonical schema definition.
- Required, optional and conditional rules match the approved specifications.
- No legacy field name silently replaces an approved field.

### Gate B — Core services
- ID allocation, registry persistence and non-reuse.
- Required/conditional validation and data types.
- Date parsing and fixed timestamps.
- Relationship consistency and conversion.
- Owner/team identity and historical attribution.
- Import staging, batch history and retry reconciliation.
- Custom-field validation and capacity.

### Gate C — Workbook structure
- Exactly 11 worksheets, correct order and names.
- No extra visible or hidden worksheets.
- Protected backend data stays within approved worksheet boundaries.
- Tables, named ranges, formulas, validation lists and print areas are structurally valid.
- Reusable visual templates are applied consistently.

### Gate D — Formula and workflow integration
- Test each calculation with known sample records.
- Test cross-sheet updates and corrections.
- Test filtering, sorting, adding rows, deleting/archiving records and imports.
- Verify invalid records do not distort results.

### Gate E — Compatibility and release audit
- Run automated Python tests and workbook-generation checks.
- Render/inspect print output and charts.
- Open, edit, filter, sort, save and reopen in the target Microsoft Excel version.
- Test WPS separately and document differences.
- Recheck all 11 worksheets against their specifications and the Instructions sheet.
- Record exactly what passed, failed, was not tested or remains unsupported.

A green Python test run alone does not prove the workbook is correct or Excel/WPS compatible.

## 13. Foundation audit findings and required work

The current foundation has these evidenced gaps:

1. `config.py` uses LED/CUS rather than LEAD/CUST.
2. `schema.py` contains legacy required fields that do not match the approved worksheet specifications.
3. `schema.py` treats Task Due Date as required although Stage 5 makes it optional.
4. `schema.py` does not model the approved conditional identity and relationship rules.
5. `core/ids.py` calculates the next ID from currently supplied IDs and cannot prevent reuse after deletion if the registry is not supplied.
6. Existing tests cover only basic configuration, ID formatting/pools and generic validation; they do not prove the approved workflows.
7. Current configuration includes unapproved V1 settings identified in Section 11.
8. Folder roles are not sufficiently explicit between the specification directory and implementation package.

The current code is a foundation only. Do not describe it as a complete CRM engine or claim that the approved workflow rules have been implemented.

## 14. Proposed implementation order after architecture approval

1. Confirm folder roles and add cross-links to the two existing READMEs.
2. Perform repository-wide reference checks for legacy configuration before changing it.
3. Define canonical schemas from Stages 1–10 and add schema-contract tests.
4. Resolve and prototype the permanent ID registry/issuance mechanism before relying on it in worksheet builders.
5. Implement relationship, date, owner/team attribution and validation services.
6. Implement import staging and batch reconciliation services.
7. Build and test the shared visual template/style system.
8. Build workbook worksheet generators in small approved groups, beginning with the foundation and highest-dependency sheets.
9. Run independent checks after each group and one final end-to-end audit.

Do not start full workbook generation until Gates A and B have passed and the ID mechanism has been demonstrated. Do not merge to `main` or alter the existing portfolio design-system branch without explicit approval.

## 15. Decisions originally requiring confirmation — subsequently resolved

The following decisions were later approved and supersede the earlier recommendations in this draft:

1. **Folder roles:** `customer-relationship-management` remains the authoritative specification and client-documentation directory; `professional-excel-crm` remains the implementation package. Their READMEs cross-link.
2. **Worksheet boundary:** retain exactly 11 worksheets; no extra hidden support worksheets.
3. **Production architecture:** use an Office Add-in inside Excel with Model B: the central database is authoritative for CRM records.
4. **Multi-user access:** support multiple employees in one company workspace with server-side identity, workspace permissions and record authorization.
5. **Record identity:** use `(Workspace ID, Entity ID)`; stable owner/team/option IDs are separate from editable display labels.
6. **Synchronization:** add-in panel edits save after confirmation; direct worksheet edits synchronize only while the add-in is active and connected; inactive/offline changes are reconciled as pending on reconnect; conflicts are never silently overwritten.
7. **Client platform scope:** Excel Desktop and Excel for the web are intended full clients, subject to proof-of-concept. Android is limited to viewing/basic workbook edits in V1. WPS receives secondary compatibility testing only; no central integration promise until proven.
8. **SQLite registry:** retain as a local prototype and test fixture only. It is not the production multi-user ID authority.
9. **Legacy settings:** perform repository-wide reference checks before removing or isolating unused fiscal-year, lead-scoring and monitoring defaults.
10. **Custom fields:** five per record type remains a test target, not a guaranteed capacity.

These approvals authorize small, independently tested foundation corrections on `crm-foundation`. They do not authorize production provider selection, hosting/deployment setup, changes to `main`, a merge or a claim that the Office Add-in is complete.
 
## 16. Permanent ID prototype evidence — 2026-12-11

The approved Section 5 prototype comparison has been implemented and tested on `crm-foundation`.

### Workbook-native reservation queue

A protected Settings-sheet queue was prototyped with preallocated fixed IDs and editable reservation states. The tests demonstrated two failure modes:
- Separate copies of the workbook can independently issue the same preallocated ID.
- An editable state cell can be reset to Available, so the worksheet alone does not provide an append-only issuance history.

Conclusion: sheet protection and a finite queue do not provide sufficient non-reuse guarantees for production. Do not select this as the permanent ID source of truth.

### Controlled helper with SQLite registry

A persistent SQLite sidecar prototype is implemented in `core/ids.py`. It provides:
- One transactionally incremented counter per approved entity.
- Durable reservation before returning an ID.
- Permanent retention of reserved, issued, imported and abandoned IDs.
- Strict canonical prefixes and sequence formatting; IDs expand beyond four digits without rewriting older IDs.
- Atomic registration of imported IDs, with full rollback if any ID is duplicated.
- Batch ID plus content-hash history; identical registration retries are idempotent, while changed content under a reused Batch ID is blocked.
- Complete six-entity bootstrap, duplicate detection, counter advancement, integrity checks and transactionally consistent backups.
- Registry snapshots for the shared validator, including active reservations for record-entry checks.

Record-entry adapters now require new IDs to be reserved by the registry and require updates to match both an existing record and the registry. The import adapter can build validation context from the registry and atomically register IDs after validation and warning acknowledgement. Neither adapter writes or commits workbook records yet.

### Evidence and deployment boundary

The registry and workflow tests cover persistence after reopening, abandoned-ID non-reuse, imported-ID registration, batch rollback and retry identity, bootstrap, schema upgrade, sequence expansion, backups, and concurrent reservations from threads and independent processes. The workbook-native queue tests preserve the demonstrated copy/reset failure modes.

This is a **single-authoritative-registry candidate**, not a universal multi-user solution:
- The workbook and SQLite sidecar must be kept together and backed up as one pair.
- Use one authoritative database file on a supported local filesystem.
- Do not use independent workbook/registry copies or an unsupported network/cloud-sync filesystem.
- Multi-device or multi-user issuance across separate workstations requires a centralized service and remains outside this prototype.
- Restoring an older registry with a newer workbook can lose issuance history; restore matching workbook/registry backups and reconcile before continuing.
- If IDs were deleted before bootstrap and no backup or registry history exists, those retired IDs cannot be reconstructed.

The SQLite registry remains a tested local prototype only. The later approved production direction is a central database accessed through the Office Add-in; workspace-scoped ID issuance, authentication, authorization, record writes and conflict handling must be implemented and tested there. Keep imports disabled for production until the central transaction, workbook synchronization and retry/reconciliation path are implemented end to end.

## 17. Approved Office Add-in synchronization rule — 12 Dec 2026

The user approved the following behavior for the first release:

- **Add-in panel edits:** after employee confirmation, send the change to the central database. Show Saved only after the service confirms success.
- **Direct worksheet edits:** detect and synchronize automatically while the add-in is active and connected, subject to proof-of-concept event-coverage tests.
- **Add-in inactive or offline:** an inactive add-in cannot update a status indicator. On reopen/reconnect, compare the workbook with its last synchronized state, identify unsynchronized changes, mark them pending and reconcile safely.
- **Conflicts:** never silently overwrite another employee's changes. Use server-controlled record versions, preserve both versions and require an explicit resolution path.
- **Retries:** use idempotency keys so repeated requests do not duplicate records or apply a change more than once.
- **User-visible states:** distinguish Syncing, Saved, Sync Pending, Conflict and Failed.

The next implementation milestone is a narrow proof of concept covering add-in loading, two-employee authentication/authorization, central create/update, direct-cell event detection, pending-change recovery, concurrent edits, conflict resolution, retry behavior, and Excel Desktop/Web restart and coauthoring. No production provider or hosting choice is implied by this approval.

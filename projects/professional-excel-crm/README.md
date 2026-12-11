# Professional Excel CRM

An Excel-first, customizable CRM for small businesses. Microsoft Excel is the primary target; WPS Office is a secondary compatibility target.

## Project status

Foundation stage. This project is being built in small, testable modules. The first release is a macro-free workbook; it is not a web app or an automated lead-sourcing service.

## Initial development setup

Use Python 3.11. Install the portfolio repository's shared dependencies when workbook generation is added.

From this project directory, run the foundation unit tests:

```bash
python -m unittest discover -s tests -v
```

## Foundation design

- `config.py`: capacities, ID prefixes, scoring defaults, stage probabilities, and monitoring thresholds.
- `schema.py`: shared entity identity and required-field metadata.
- `core/ids.py`: row-independent ID formatting plus a transactional SQLite registry for durable reservations, imported IDs, batch history and backups.
- `core/validation.py`: the single source of field, schema, duplicate and relationship validation.
- `core/record_entry.py`: shared create/update validation plus registry-backed ID reservation, confirmation after save and permanent abandonment of unused reservations.
- `core/imports.py`: whole-batch validation plus registry-backed context and atomic imported-ID registration after validation and warning review.
- `tests/unit/`: automated tests for the shared foundation, workflow adapters, persistent ID registry and workbook-native queue prototype.

## Permanent ID issuance — tested prototype

The selected technical candidate is a **SQLite sidecar registry** used by a controlled helper. It is not stored as a hidden worksheet and does not add a worksheet to the 11-sheet design.

- The database keeps a monotonic counter and an append-only ID history per entity.
- New record IDs are reserved transactionally before they are returned. A record-entry adapter must validate with that reservation, write the fixed ID value with the record, then confirm the reservation as issued.
- A reservation that is abandoned or left pending after an interrupted save remains consumed; it is never returned to the available pool.
- Imported IDs are registered in one transaction. Duplicate IDs roll back the entire registration. Batch IDs are stored with a content hash: an identical registration retry is idempotent, while reusing the Batch ID for changed content is blocked.
- Initial migration requires a complete snapshot of all six CRM entity tables. It preserves valid existing IDs and advances each counter beyond the highest imported sequence.
- The registry supports consistent SQLite backups and an integrity check.

**Deployment boundary:** this registry is suitable only when one authoritative workbook is paired with one authoritative registry database on a supported local filesystem and issuance is coordinated through that database. Do not use independent workbook/database copies or place the SQLite file on an unsupported network or cloud-sync filesystem. Concurrent processes using the same local database file are tested; multi-device or multi-user issuance across separate copies requires a centralized service and is not approved by this prototype.

The protected workbook-native queue was also prototyped. It failed the non-reuse test: separate workbook copies can issue the same preallocated ID, and an editable status can be reset. Sheet protection is not a durable issuance ledger, so this is not the selected production approach.

IDs remain fixed text values beside records; they are never calculated from worksheet row numbers. Sorting must move the complete table row, including ID fields. Keep archived/inactive records so their IDs remain visible. Back up the workbook and registry together. If historical IDs were deleted before registry bootstrap and no registry/backup exists, software cannot infer them; do not promise recovery or reuse safety without that history.

**Not yet complete:** the final workbook entry interface, atomic workbook save/registry reconciliation, production helper packaging, multi-user central issuance and end-to-end import commit/retry workflow. Import commits remain disabled until those are implemented and tested.

## Compatibility note

Automated Python and LibreOffice checks do not replace opening, sorting, filtering, editing, saving, and reopening the final workbook in desktop Microsoft Excel and WPS. Do not advertise an untested feature as compatible.

## Specification source of truth

The approved CRM product specifications and client-facing project documentation live in `../customer-relationship-management/`. This directory is the implementation package: shared Python services, workbook generation and automated tests. Follow the approved specifications as the behavior source of truth; do not create a competing product specification here. See [the modular architecture and foundation plan](../customer-relationship-management/specs/00-modular-architecture.md).

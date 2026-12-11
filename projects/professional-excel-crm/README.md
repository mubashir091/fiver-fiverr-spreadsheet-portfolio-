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
- `core/ids.py`: permanent, row-independent ID formatting and pool checks.
- `core/validation.py`: the single source of field, schema, duplicate and relationship validation.
- `core/record_entry.py`: create/update validation adapter; preserves existing record IDs and blocks incomplete validation context.
- `core/imports.py`: whole-batch validation adapter; checks staged records together, requires complete existing-record/issued-ID context, and gates confirmation on warning review.
- `tests/unit/`: automated tests for the shared foundation and workflow adapters.

## Permanent ID safety

IDs are stored as values alongside their records; they are never calculated from worksheet row numbers. Sorting must move the complete table row, including hidden ID/helper columns. Keep archived/inactive records so their IDs remain in use. If a user deletes an ID and no backup or historical record remains, software cannot infer that the ID was retired; restore from backup rather than reusing it.

## Compatibility note

Automated Python and LibreOffice checks do not replace opening, sorting, filtering, editing, saving, and reopening the final workbook in desktop Microsoft Excel and WPS. Do not advertise an untested feature as compatible.

## Specification source of truth

The approved CRM product specifications and client-facing project documentation live in `../customer-relationship-management/`. This directory is the implementation package: shared Python services, workbook generation and automated tests. Follow the approved specifications as the behavior source of truth; do not create a competing product specification here. See [the modular architecture and foundation plan](../customer-relationship-management/specs/00-modular-architecture.md).

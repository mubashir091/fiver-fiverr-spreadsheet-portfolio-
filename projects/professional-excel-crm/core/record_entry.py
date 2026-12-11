"""Record-entry workflow adapter over the shared validation service.

This module validates one create/update operation. Persistence is deliberately
owned by a later, controlled workbook/helper workflow.
"""
from dataclasses import dataclass
from typing import Any, Mapping

from core.validation import ValidationIssue, is_blank, validate_record
from schema import get_entity_definition


_ENTITY_KEYS = ("leads", "customers", "deals", "activities", "tasks", "sales_targets")


@dataclass(frozen=True)
class RecordEntryResult:
    """Validation outcome for one attempted record-entry operation."""

    entity_key: str
    operation: str
    issues: tuple[ValidationIssue, ...]

    @property
    def errors(self) -> tuple[ValidationIssue, ...]:
        return tuple(issue for issue in self.issues if issue.severity == "error")

    @property
    def warnings(self) -> tuple[ValidationIssue, ...]:
        return tuple(issue for issue in self.issues if issue.severity == "warning")

    @property
    def is_valid(self) -> bool:
        """True when no blocking validation errors were found."""
        return not self.errors

    @property
    def requires_warning_review(self) -> bool:
        return bool(self.warnings)


def validate_record_entry(
    entity_key: str,
    record: Mapping[str, Any],
    *,
    operation: str = "create",
    choices: Mapping[str, Any] | None = None,
    context: Mapping[str, Any] | None = None,
    multi_user: bool = False,
    date_format: str | None = None,
    today=None,
) -> RecordEntryResult:
    """Validate a create/update through the single shared validation service.

    Updates may retain their own existing ID. A create cannot bypass the issued
    ID registry. This function does not mutate records or persist anything.
    Warnings remain visible for review; they do not become blocking errors.
    """
    if operation not in {"create", "update"}:
        raise ValueError("operation must be 'create' or 'update'.")

    definition = get_entity_definition(entity_key)
    issues = validate_record(
        entity_key,
        record,
        choices=choices,
        context=context,
        multi_user=multi_user,
        date_format=date_format,
        today=today,
        allow_existing_id=(operation == "update"),
    )

    record_source = context.get("records", {}) if isinstance(context, Mapping) else {}
    registry_source = context.get("issued_ids", {}) if isinstance(context, Mapping) else {}
    missing_records = set(_ENTITY_KEYS) - set(record_source) if isinstance(record_source, Mapping) else set(_ENTITY_KEYS)
    missing_registry = set(_ENTITY_KEYS) - set(registry_source) if isinstance(registry_source, Mapping) else set(_ENTITY_KEYS)
    if missing_records:
        issues.append(ValidationIssue("Record Context", "incomplete_record_context",
            "Existing record snapshots for all six CRM entities are required; missing: "
            + ", ".join(sorted(missing_records)) + "."))
    if missing_registry:
        issues.append(ValidationIssue("Record Context", "incomplete_issued_registry",
            "Issued-ID registry snapshots for all six CRM entities are required; missing: "
            + ", ".join(sorted(missing_registry)) + "."))

    record_id = record.get(definition.id_header)
    if operation == "update" and not is_blank(record_id):
        existing_rows = record_source.get(entity_key, ()) if isinstance(record_source, Mapping) else ()
        if isinstance(existing_rows, Mapping):
            existing_rows = existing_rows.values()
        wanted = str(record_id).strip().casefold()
        found = any(
            isinstance(existing, Mapping)
            and str(existing.get(definition.id_header, "")).strip().casefold() == wanted
            for existing in existing_rows
        )
        if not found:
            issues.append(ValidationIssue(definition.id_header, "record_not_found",
                "An update must retain the ID of an existing record; the supplied ID was not found."))

    return RecordEntryResult(entity_key, operation, tuple(issues))

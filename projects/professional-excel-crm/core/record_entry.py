"""Record-entry workflow adapter over the shared validation service.

This module validates one create/update operation. Persistence is deliberately
owned by a later, controlled workbook/helper workflow.
"""
from dataclasses import dataclass
from typing import Any, Mapping

from core.validation import ValidationIssue, validate_record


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
    return RecordEntryResult(entity_key, operation, tuple(issues))

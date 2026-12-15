"""Record-entry workflow adapter over the shared validation service.

This module validates one create/update operation. Persistence is deliberately
owned by a later, controlled workbook/helper workflow.
"""
from dataclasses import dataclass
from typing import Any, Mapping, Sequence

from core.validation import ValidationIssue, _workflow_record_with_canonical_labels, is_blank, validate_record
from core.ids import SQLiteIDRegistry
from core.system_fields import prepare_system_managed_fields
from core.settings import resolve_target_owner_identity
from schema import get_entity_definition


_ENTITY_KEYS = ("leads", "customers", "contacts", "deals", "activities", "tasks", "sales_targets")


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



def build_record_entry_validation_context(
    existing_records: Mapping[str, list[Mapping[str, Any]]],
    registry: SQLiteIDRegistry | None = None,
    *,
    reserved_entity: str | None = None,
    reserved_record_id: str | None = None,
    resolved_target_owner_id: str | None = None,
    resolved_target_scope: str | None = None,
    target_owner_ids: Mapping[str, str] | None = None,
    target_record: Mapping[str, Any] | None = None,
    workspace_id: str | None = None,
    settings_owners: Sequence[Any] | None = None,
    settings_teams: Sequence[Any] | None = None,
    target_as_of=None,
    target_scope_choices: Mapping[str, str] | None = None,
    require_active_target_owner: bool = True,
) -> dict[str, Any]:
    """Build record-entry context from current workbook records.

    The registry is optional legacy compatibility only. Current-record
    uniqueness does not depend on a permanent issued-ID history.
    """
    missing = set(_ENTITY_KEYS) - set(existing_records)
    if missing:
        raise ValueError("Existing record snapshots are missing: " + ", ".join(sorted(missing)) + ".")
    excluded = {}
    if reserved_entity is not None or reserved_record_id is not None:
        if not reserved_entity or not reserved_record_id:
            raise ValueError("Both reserved_entity and reserved_record_id must be supplied together.")
        if registry is None:
            raise ValueError("A registry is required only when using legacy reservation context.")
        excluded[reserved_entity] = reserved_record_id
    target_resolution_issue = None
    if target_record is not None:
        resolution = resolve_target_owner_identity(
            workspace_id,
            target_record.get("Target Owner"),
            target_record.get("Target Scope"),
            settings_owners or (),
            settings_teams or (),
            as_of=target_as_of,
            scope_choices=target_scope_choices,
            require_active=require_active_target_owner,
        )
        resolved_target_owner_id = resolution.owner_id
        resolved_target_scope = resolution.scope
        target_resolution_issue = resolution.issue

    registry_context = registry.validation_context(exclude_reserved=excluded) if registry is not None else {}
    return {
        "records": {key: list(existing_records[key]) for key in _ENTITY_KEYS},
        **registry_context,
        "resolved_target_owner_id": resolved_target_owner_id,
        "resolved_target_scope": resolved_target_scope,
        "target_owner_resolution_issue": target_resolution_issue,
        "target_owner_ids": dict(target_owner_ids or {}),
    }


def reserve_record_entry_id(
    entity_key: str,
    record: Mapping[str, Any],
    registry: SQLiteIDRegistry,
    *,
    today=None,
    choices: Mapping[str, Any] | None = None,
) -> dict[str, Any]:
    """Return a copy of a new record with a durably reserved fixed-value ID.

    The caller must validate the returned record using registry.validation_context(
    exclude_reserved={entity_key: record_id}), write the fixed ID with the record,
    then call confirm_record_entry_saved(). If the draft is discarded, call
    abandon_record_entry_id(); the reservation is never recycled.
    """
    definition = get_entity_definition(entity_key)
    if not is_blank(record.get(definition.id_header)):
        raise ValueError(f"New record must not supply its own {definition.id_header}.")
    record_id = registry.reserve_id(entity_key)
    prepared = dict(record)
    prepared[definition.id_header] = record_id
    return prepare_system_managed_fields(
        entity_key, prepared, operation="create", today=today, choices=choices
    )


def prepare_record_entry_update(
    entity_key: str,
    record: Mapping[str, Any],
    existing_record: Mapping[str, Any],
    *,
    today=None,
    choices: Mapping[str, Any] | None = None,
) -> dict[str, Any]:
    """Prepare an update while preserving immutable and system-managed fields."""
    return prepare_system_managed_fields(
        entity_key, record, operation="update", existing_record=existing_record,
        today=today, choices=choices,
    )


def confirm_record_entry_saved(
    entity_key: str,
    record: Mapping[str, Any],
    registry: SQLiteIDRegistry,
) -> None:
    """Mark the reservation issued only after the fixed ID is saved with its record."""
    definition = get_entity_definition(entity_key)
    record_id = record.get(definition.id_header)
    if is_blank(record_id):
        raise ValueError(f"{definition.id_header} is required to confirm record save.")
    registry.mark_issued(entity_key, str(record_id))


def abandon_record_entry_id(
    entity_key: str,
    record: Mapping[str, Any],
    registry: SQLiteIDRegistry,
) -> None:
    """Permanently retire a reserved ID when its draft is intentionally discarded."""
    definition = get_entity_definition(entity_key)
    record_id = record.get(definition.id_header)
    if is_blank(record_id):
        raise ValueError(f"{definition.id_header} is required to abandon a reservation.")
    registry.abandon_reservation(entity_key, str(record_id))


def validate_record_entry(
    entity_key: str,
    record: Mapping[str, Any],
    *,
    operation: str = "create",
    choices: Mapping[str, Any] | None = None,
    context: Mapping[str, Any] | None = None,
    multi_user: bool = True,
    date_format: str | None = None,
    today=None,
    original_record_id: str | None = None,
) -> RecordEntryResult:
    """Validate a create/update through the single shared validation service.

    IDs may be entered or edited by the user. Uniqueness is checked against
    current records only. For an ID change during update, pass original_record_id
    so the existing row can be identified and excluded from duplicate checks.
    This function does not mutate records or persist anything.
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
        allow_existing_id=False,
        exclude_record_id=(original_record_id or record.get(definition.id_header))
            if operation == "update" else None,
    )

    record_source = context.get("records", {}) if isinstance(context, Mapping) else {}
    missing_records = set(_ENTITY_KEYS) - set(record_source) if isinstance(record_source, Mapping) else set(_ENTITY_KEYS)
    if missing_records:
        issues.append(ValidationIssue("Record Context", "incomplete_record_context",
            "Existing record snapshots for all CRM entities are required; missing: "
            + ", ".join(sorted(missing_records)) + "."))

    if entity_key == "sales_targets":
        resolved_owner_id = context.get("resolved_target_owner_id") if isinstance(context, Mapping) else None
        resolved_scope = context.get("resolved_target_scope") if isinstance(context, Mapping) else None
        canonical_scope = _workflow_record_with_canonical_labels(
            {"Target Scope": record.get("Target Scope")}, choices
        ).get("Target Scope")
        resolution_issue = context.get("target_owner_resolution_issue") if isinstance(context, Mapping) else None
        if not is_blank(resolution_issue):
            issues.append(ValidationIssue(
                "Target Owner", "target_owner_unresolved", str(resolution_issue),
            ))
        elif is_blank(resolved_owner_id):
            issues.append(ValidationIssue(
                "Target Owner", "target_owner_unresolved",
                "Target Owner must resolve through Settings to a permanent Owner ID or Team ID before saving.",
            ))
        if str(resolved_scope or "").strip().casefold() not in {"individual", "team"}:
            issues.append(ValidationIssue(
                "Target Owner", "target_owner_scope_unresolved",
                "The resolved Target Owner identity must be confirmed as an Individual or Team.",
            ))
        elif str(canonical_scope or "").strip().casefold() != str(resolved_scope).strip().casefold():
            issues.append(ValidationIssue(
                "Target Scope", "target_owner_scope_mismatch",
                "Target Scope does not match the type of the resolved Target Owner identity.",
            ))

    record_id = record.get(definition.id_header)
    if operation == "update" and not is_blank(record_id):
        existing_rows = record_source.get(entity_key, ()) if isinstance(record_source, Mapping) else ()
        if isinstance(existing_rows, Mapping):
            existing_rows = existing_rows.values()
        original_id = original_record_id or record_id
        wanted = str(original_id).strip().casefold()
        original = next((
            existing for existing in existing_rows
            if isinstance(existing, Mapping)
            and str(existing.get(definition.id_header, "")).strip().casefold() == wanted
        ), None)
        if original is None:
            issues.append(ValidationIssue(definition.id_header, "record_not_found",
                "The original record ID was not found; the update cannot identify its existing row."))
        elif str(original_id).strip().casefold() != str(record_id).strip().casefold():
            # Changing an ID is allowed, but warn when other records still point
            # to the old value so the user can update those relationships too.
            references = {
                "leads": {"customers": ("Origin Lead ID",), "deals": ("Lead ID",),
                          "activities": ("Lead ID",), "tasks": ("Lead ID",)},
                "customers": {"leads": ("Customer ID",), "contacts": ("Customer ID",),
                              "deals": ("Customer ID",), "activities": ("Customer ID",),
                              "tasks": ("Customer ID",)},
                "contacts": {"activities": ("Contact ID",)},
                "deals": {"activities": ("Deal ID",), "tasks": ("Deal ID",)},
                "activities": {"tasks": ("Completion Activity ID",)},
                "tasks": {"activities": ("Task ID",)},
                "sales_targets": {},
            }
            old_value = str(original_id).strip().casefold()
            referenced_by = []
            for source_key, fields in references.get(entity_key, {}).items():
                rows = record_source.get(source_key, ())
                if isinstance(rows, Mapping):
                    rows = rows.values()
                if any(
                    isinstance(row, Mapping)
                    and any(str(row.get(field, "")).strip().casefold() == old_value for field in fields)
                    for row in rows
                ):
                    referenced_by.append(source_key.replace("_", " "))
            if referenced_by:
                issues.append(ValidationIssue(
                    definition.id_header, "id_change_has_references",
                    "This ID is referenced by existing " + ", ".join(referenced_by)
                    + " records. Update those links after changing the ID.",
                    "warning",
                ))

    return RecordEntryResult(entity_key, operation, tuple(issues))

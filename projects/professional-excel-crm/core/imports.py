"""Batch import validation adapter over the shared record validator.

This module stages no data and commits no records. It validates staged rows
against existing records and the other rows in the same batch, producing a
preview-ready result for a separate confirmation/commit workflow.
"""
from dataclasses import dataclass
import hashlib
import json
from typing import Any, Mapping, Sequence

from core.validation import ValidationIssue, is_blank, validate_record
from core.ids import SQLiteIDRegistry
from schema import get_entity_definition


@dataclass(frozen=True)
class ImportRowResult:
    entity_key: str
    row_number: int
    record: Mapping[str, Any]
    issues: tuple[ValidationIssue, ...]
    warnings_acknowledged: bool = False

    @property
    def errors(self) -> tuple[ValidationIssue, ...]:
        return tuple(issue for issue in self.issues if issue.severity == "error")

    @property
    def warnings(self) -> tuple[ValidationIssue, ...]:
        return tuple(issue for issue in self.issues if issue.severity == "warning")

    @property
    def status(self) -> str:
        if self.errors:
            return "rejected"
        if self.warnings and not self.warnings_acknowledged:
            return "review_required"
        return "ready"


@dataclass(frozen=True)
class ImportBatchResult:
    batch_id: str
    rows: tuple[ImportRowResult, ...]
    batch_issues: tuple[ValidationIssue, ...] = ()

    @property
    def rejected_count(self) -> int:
        return sum(row.status == "rejected" for row in self.rows)

    @property
    def review_required_count(self) -> int:
        return sum(row.status == "review_required" for row in self.rows)

    @property
    def ready_count(self) -> int:
        return sum(row.status == "ready" for row in self.rows)

    @property
    def row_count(self) -> int:
        return len(self.rows)

    @property
    def is_valid(self) -> bool:
        return not self.batch_issues and self.rejected_count == 0

    @property
    def requires_warning_review(self) -> bool:
        return self.review_required_count > 0

    @property
    def ready_for_confirmation(self) -> bool:
        """True only after errors are absent and warning review is complete."""
        return self.is_valid and not self.requires_warning_review


def _canonical_batch_payload(staged_records):
    return {key: [dict(record) for record in staged_records[key]] for key in sorted(staged_records)}


def _batch_payload_hash(staged_records):
    encoded = json.dumps(_canonical_batch_payload(staged_records), sort_keys=True, separators=(",", ":"), default=str).encode("utf-8")
    return hashlib.sha256(encoded).hexdigest()


def _same_record(left, right):
    return json.dumps(dict(left), sort_keys=True, separators=(",", ":"), default=str) == json.dumps(dict(right), sort_keys=True, separators=(",", ":"), default=str)


def _existing_records(context: Mapping[str, Any] | None) -> dict[str, list[Mapping[str, Any]]]:
    if not context:
        return {}
    source = context.get("records", context)
    if not isinstance(source, Mapping):
        return {}
    result: dict[str, list[Mapping[str, Any]]] = {}
    for entity_key, rows in source.items():
        if entity_key not in {"leads", "customers", "deals", "activities", "tasks", "sales_targets"}:
            continue
        result[entity_key] = list(rows.values()) if isinstance(rows, Mapping) else list(rows or ())
    return result



def build_import_validation_context(
    existing_records: Mapping[str, Sequence[Mapping[str, Any]]],
    registry: SQLiteIDRegistry,
) -> dict[str, Any]:
    """Build the required validator context from authoritative records and registry."""
    required = {"leads", "customers", "deals", "activities", "tasks", "sales_targets"}
    missing = required - set(existing_records)
    if missing:
        raise ValueError("Existing record snapshots are missing: " + ", ".join(sorted(missing)) + ".")
    return {
        "records": {key: list(existing_records[key]) for key in required},
        "issued_ids": registry.list_issued_ids(),
        "import_batch_ids": registry.list_import_batch_ids(),
        "import_batch_hashes": registry.get_import_batch_hashes(),
        "import_batch_items": registry.list_import_batch_items(),
    }


def register_validated_import_batch(
    batch: ImportBatchResult,
    registry: SQLiteIDRegistry,
) -> int:
    """Atomically register IDs after validation and warning acknowledgement.

    This reserves imported IDs before a later workbook write. It does not write
    records or perform the import commit. The registry's Batch ID hash makes an
    identical retry idempotent and blocks reuse of a Batch ID for changed data.
    """
    if not batch.ready_for_confirmation:
        raise ValueError("Import batch must pass validation and warning review before ID registration.")
    grouped: dict[str, list[Mapping[str, Any]]] = {}
    for row in batch.rows:
        grouped.setdefault(row.entity_key, []).append(row.record)
    return registry.register_imported_ids_batch(batch.batch_id, grouped)


def validate_import_batch(
    staged_records: Mapping[str, Sequence[Mapping[str, Any]]],
    *,
    batch_id: str,
    context: Mapping[str, Any] | None = None,
    choices: Mapping[str, Mapping[str, Any]] | None = None,
    multi_user_entities: Sequence[str] = ("tasks",),
    date_format: str | None = None,
    today=None,
    acknowledged_warning_rows: Sequence[tuple[str, int]] = (),
) -> ImportBatchResult:
    """Validate a complete staged batch using validate_record for every row.

    staged_records maps canonical entity keys to row sequences. context must
    contain complete existing-record and issued-ID snapshots for all six
    entities plus import_batch_ids history. The current staged row is excluded
    from its own duplicate/relationship context. Warning rows require explicit
    acknowledgement by (entity_key, one-based row_number). No IDs are allocated
    and no records commit.
    """
    batch_issues: list[ValidationIssue] = []
    clean_batch_id = str(batch_id).strip().upper() if not is_blank(batch_id) else ""
    if not clean_batch_id:
        batch_issues.append(ValidationIssue("Batch ID", "required", "A unique Batch ID is required."))

    for entity_key, rows in staged_records.items():
        get_entity_definition(entity_key)
        if isinstance(rows, (str, bytes)) or not isinstance(rows, Sequence):
            raise TypeError(f"Staged rows for {entity_key!r} must be a sequence of record mappings.")

    existing = _existing_records(context)
    required_entities = {"leads", "customers", "deals", "activities", "tasks", "sales_targets"}
    record_source = context.get("records", {}) if isinstance(context, Mapping) else {}
    registry_source = context.get("issued_ids", {}) if isinstance(context, Mapping) else {}
    missing_records = required_entities - set(record_source) if isinstance(record_source, Mapping) else required_entities
    missing_registry = required_entities - set(registry_source) if isinstance(registry_source, Mapping) else required_entities
    if missing_records:
        batch_issues.append(ValidationIssue("Import Context", "incomplete_record_context",
            "Existing record snapshots must be supplied for all six CRM entities; missing: "
            + ", ".join(sorted(missing_records)) + "."))
    if missing_registry:
        batch_issues.append(ValidationIssue("Import Context", "incomplete_issued_registry",
            "Issued-ID registry snapshots must be supplied for all six CRM entities; missing: "
            + ", ".join(sorted(missing_registry)) + "."))
    if not isinstance(context, Mapping) or "import_batch_ids" not in context:
        batch_issues.append(ValidationIssue("Import Context", "missing_batch_history",
            "Import batch history must be supplied to prevent Batch ID reuse."))

    staged = {key: list(rows) for key, rows in staged_records.items()}
    acknowledged = {(str(entity), int(row_number))
                    for entity, row_number in acknowledged_warning_rows}

    retry_batch = False
    retry_ids: dict[str, set[str]] = {}
    if clean_batch_id and isinstance(context, Mapping):
        known_hashes = context.get("import_batch_hashes", {}) or {}
        if clean_batch_id in known_hashes:
            if known_hashes[clean_batch_id] != _batch_payload_hash(staged):
                batch_issues.append(ValidationIssue(
                    "Batch ID", "duplicate_batch_id_changed",
                    f"Batch ID {clean_batch_id} was already registered with different content."
                ))
            else:
                retry_batch = True
                retry_items = (context.get("import_batch_items", {}) or {}).get(clean_batch_id, {})
                retry_ids = {
                    entity: {str(value).strip().casefold() for value in values}
                    for entity, values in retry_items.items()
                }
        elif clean_batch_id.casefold() in {
            str(value).strip().casefold() for value in (context.get("import_batch_ids", ()) or ())
        }:
            batch_issues.append(ValidationIssue(
                "Batch ID", "duplicate_batch_id",
                f"Batch ID {clean_batch_id} has already been used; retry metadata is unavailable."
            ))

    if retry_batch:
        for entity_key, records in staged.items():
            id_field = get_entity_definition(entity_key).id_header
            existing_by_id = {
                str(row.get(id_field, "")).strip().casefold(): row
                for row in existing.get(entity_key, [])
                if not is_blank(row.get(id_field))
            }
            for record in records:
                record_id = str(record.get(id_field, "")).strip().casefold()
                if record_id in existing_by_id and not _same_record(existing_by_id[record_id], record):
                    batch_issues.append(ValidationIssue(
                        id_field, "import_retry_record_mismatch",
                        f"Existing {id_field} {record.get(id_field)} differs from the registered batch; manual reconciliation is required."
                    ))

    combined = {key: list(rows) for key, rows in existing.items()}
    for key, rows in staged.items():
        combined.setdefault(key, []).extend(rows)

    rows_out: list[ImportRowResult] = []
    for entity_key, records in staged.items():
        entity_choices = (choices or {}).get(entity_key)
        for index, record in enumerate(records, start=1):
            if not isinstance(record, Mapping):
                issue = ValidationIssue("*", "invalid_record", "Each staged row must be a field-to-value mapping.")
                rows_out.append(ImportRowResult(entity_key, index, {}, (issue,)))
                continue

            row_context = dict(context or {})
            row_context["records"] = {
                key: [
                    candidate for candidate in values
                    if not (key == entity_key and candidate is record)
                    and not (
                        retry_batch and key == entity_key
                        and str(candidate.get(get_entity_definition(key).id_header, "")).strip().casefold()
                            in retry_ids.get(key, set())
                    )
                ]
                for key, values in combined.items()
            }
            if retry_batch:
                row_context["issued_ids"] = {
                    key: [value for value in values
                          if str(value).strip().casefold() not in retry_ids.get(key, set())]
                    for key, values in (row_context.get("issued_ids", {}) or {}).items()
                }
            issues = validate_record(
                entity_key,
                record,
                choices=entity_choices,
                context=row_context,
                multi_user=entity_key in multi_user_entities,
                date_format=date_format,
                today=today,
            )
            rows_out.append(ImportRowResult(
                entity_key, index, record, tuple(issues),
                warnings_acknowledged=(entity_key, index) in acknowledged,
            ))

    return ImportBatchResult(str(batch_id).strip() if not is_blank(batch_id) else "", tuple(rows_out),
                             tuple(batch_issues))

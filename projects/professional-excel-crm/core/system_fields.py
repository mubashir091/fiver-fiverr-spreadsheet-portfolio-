"""Controlled fixed-value handling for CRM system-managed date fields.

This is a service-layer helper. It prepares values for a later save operation;
it does not write workbook rows or a central database.
"""
from __future__ import annotations

from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from typing import Any, Mapping

from core.validation import _workflow_record_with_canonical_labels, is_blank
from schema import get_entity_definition


def _as_date(value: Any) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str) and value.strip():
        try:
            return date.fromisoformat(value.strip())
        except ValueError:
            return None
    return None


def _same_value(left: Any, right: Any) -> bool:
    left_date, right_date = _as_date(left), _as_date(right)
    if left_date is not None and right_date is not None:
        return left_date == right_date
    if isinstance(left, bool) or isinstance(right, bool):
        return left is right
    try:
        left_number, right_number = Decimal(str(left)), Decimal(str(right))
        if left_number.is_finite() and right_number.is_finite():
            return left_number == right_number
    except (InvalidOperation, ValueError, TypeError):
        pass
    return left == right


def prepare_system_managed_fields(
    entity_key: str,
    record: Mapping[str, Any],
    *,
    operation: str,
    existing_record: Mapping[str, Any] | None = None,
    today: date | None = None,
    choices: Mapping[str, Any] | None = None,
) -> dict[str, Any]:
    """Return a record with protected system dates set or preserved.

    Create: Last Updated Date and applicable Created Date are fixed to today.
    Task Last Completed Date is set only when the new Task is Completed.
    Update: IDs and original Created Date are immutable; Last Updated Date
    changes only when a non-calculated, non-system-managed field changes.
    Reopening a Task preserves its previous Last Completed Date.
    """
    if operation not in {"create", "update"}:
        raise ValueError("operation must be 'create' or 'update'.")
    current_day = today or date.today()
    if not isinstance(current_day, date) or isinstance(current_day, datetime):
        raise ValueError("today must be a date value.")

    definition = get_entity_definition(entity_key)
    prepared = dict(record)
    id_field = definition.id_header

    if operation == "create":
        if existing_record is not None:
            raise ValueError("existing_record must not be supplied for a create operation.")
        if not is_blank(prepared.get(id_field)):
            # ID reservation remains a separate controlled step.
            pass
        if "Last Updated Date" in definition.columns:
            prepared["Last Updated Date"] = current_day
        if "Created Date" in definition.system_managed_fields:
            prepared["Created Date"] = current_day
        if entity_key == "tasks":
            status = _workflow_record_with_canonical_labels(
                {"Task Status": prepared.get("Task Status")}, choices or {}
            ).get("Task Status")
            prepared["Last Completed Date"] = current_day if status == "Completed" else None
        return prepared

    if existing_record is None:
        raise ValueError("existing_record is required for an update operation.")

    existing_id = existing_record.get(id_field)
    supplied_id = prepared.get(id_field)
    if is_blank(existing_id):
        raise ValueError(f"Existing record is missing its permanent {id_field}.")
    if not is_blank(supplied_id) and str(supplied_id).strip().casefold() != str(existing_id).strip().casefold():
        raise ValueError(f"{id_field} is immutable and must match the selected existing record.")
    prepared[id_field] = existing_id

    # Created Date is an immutable creation snapshot, not a field users can edit.
    if "Created Date" in definition.system_managed_fields:
        prepared["Created Date"] = existing_record.get("Created Date")

    if entity_key == "tasks":
        previous_status = _workflow_record_with_canonical_labels(
            {"Task Status": existing_record.get("Task Status")}, choices or {}
        ).get("Task Status")
        next_status = _workflow_record_with_canonical_labels(
            {"Task Status": prepared.get("Task Status")}, choices or {}
        ).get("Task Status")
        previous_completion = existing_record.get("Last Completed Date")
        if next_status == "Completed" and previous_status != "Completed":
            prepared["Last Completed Date"] = current_day
        else:
            prepared["Last Completed Date"] = previous_completion

    ignored = set(definition.system_managed_fields) | set(definition.calculated_fields)
    ignored.add(id_field)
    meaningful_change = any(
        not _same_value(existing_record.get(field), prepared.get(field))
        for field in definition.columns
        if field not in ignored
    )
    if meaningful_change:
        prepared["Last Updated Date"] = current_day
    else:
        prepared["Last Updated Date"] = existing_record.get("Last Updated Date")
    return prepared

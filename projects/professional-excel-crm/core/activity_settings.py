"""Settings-backed Activity preparation and Last Contact Date calculations.

This adapter validates Activity records against workspace-scoped Settings and
all six CRM entity snapshots. It prepares fixed system dates but does not
allocate IDs, persist records, or write Lead/Customer summary fields.
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from typing import Any, Mapping, Sequence

from core.deal_settings import _setting_rows
from core.settings import _active, _text, resolve_workspace_owner_id, validate_option_table
from core.system_fields import prepare_system_managed_fields
from core.validation import (
    ValidationIssue,
    _parse_date,
    _workflow_record_with_canonical_labels,
    is_blank,
    validate_record,
)


@dataclass(frozen=True)
class ActivityPreparationResult:
    """Validated Activity plus stable Settings metadata."""

    record: Mapping[str, Any]
    issues: tuple[ValidationIssue, ...] = ()
    warnings: tuple[ValidationIssue, ...] = ()
    activity_type_key: str | None = None
    counts_as_contact: bool = False
    owner_id: str | None = None

    @property
    def is_valid(self) -> bool:
        return not self.issues

    @property
    def requires_warning_review(self) -> bool:
        return bool(self.warnings)


def _option_key(row: Mapping[str, Any]) -> str:
    return _text(row.get(
        "Option Key",
        row.get("Activity Type Key", row.get("Stable Key", row.get("key"))),
    ))


def _option_label(row: Mapping[str, Any]) -> str:
    return _text(row.get(
        "Display Label",
        row.get("Display Name", row.get("Option Label", row.get("label"))),
    ))


def _contact_flag(row: Mapping[str, Any]) -> bool | None:
    value = row.get(
        "Counts as Contact",
        row.get("Counts as Last Contact?", row.get("counts_as_contact")),
    )
    if isinstance(value, bool):
        return value
    normalized = _text(value).casefold()
    if normalized in {"yes", "true", "active", "1"}:
        return True
    if normalized in {"no", "false", "inactive", "0"}:
        return False
    return None


def _validated_options(rows: Sequence[Any], *, label: str, require_contact_flag: bool = False):
    converted, conversion_issues = _setting_rows(rows, label=label)
    if conversion_issues:
        return [], tuple(conversion_issues)
    # Normalize the actual Settings worksheet headers to the shared option
    # contract before validation; retain the original fields for contact flags.
    normalized = []
    for raw in converted:
        row = dict(raw)
        row.setdefault("Option Key", row.get("Activity Type Key"))
        row.setdefault("Display Label", row.get("Display Name"))
        if "Counts as Contact" not in row:
            row["Counts as Contact"] = row.get("Counts as Last Contact?")
        normalized.append(row)
    converted = normalized
    issues = [
        ValidationIssue(f"{label} Settings", "invalid_option_configuration", message)
        for message in validate_option_table(converted, group_name=label)
    ]
    for index, row in enumerate(converted, start=1):
        if require_contact_flag and _contact_flag(row) is None:
            issues.append(ValidationIssue(
                f"{label} Settings", "invalid_contact_flag",
                f"{label} row {index} must specify Counts as Contact as Yes or No.",
            ))
    active_rows = [row for row in converted if _active(row.get("Active", row.get("active"))) is True]
    if not active_rows:
        issues.append(ValidationIssue(
            f"{label} Settings", "no_active_options", f"At least one active {label} option is required."
        ))
    return active_rows, tuple(issues)


def _workspace_context(context, *, workspace_id, context_workspace_id):
    workspace = _text(workspace_id)
    scoped_workspace = _text(context_workspace_id)
    if not workspace:
        return None, (ValidationIssue("Workspace ID", "required", "Workspace ID is required for Activity validation."),)
    if not scoped_workspace or scoped_workspace.casefold() != workspace.casefold():
        return None, (ValidationIssue(
            "Record Context", "workspace_mismatch",
            "Record context must be explicitly loaded for the same Workspace ID as the Activity.",
        ),)
    if not isinstance(context, Mapping):
        return None, (ValidationIssue(
            "Record Context", "missing_context",
            "Workspace-scoped Leads, Customers, Deals, Activities and Tasks snapshots are required.",
        ),)
    source = context.get("records", context)
    if not isinstance(source, Mapping):
        return None, (ValidationIssue("Record Context", "invalid_context", "Record context must contain a records mapping."),)
    required = {"leads", "customers", "deals", "activities", "tasks", "sales_targets"}
    missing = sorted(required - set(source))
    if missing:
        return None, (ValidationIssue(
            "Record Context", "incomplete_context",
            "Missing workspace-scoped record snapshots: " + ", ".join(missing) + ".",
        ),)
    normalized = dict(context)
    normalized["records"] = {key: source[key] for key in source}
    for entity in required:
        rows = normalized["records"][entity]
        iterable = rows.values() if isinstance(rows, Mapping) else rows
        for index, row in enumerate(iterable, start=1):
            if not isinstance(row, Mapping):
                return None, (ValidationIssue(
                    "Record Context", "invalid_record_snapshot",
                    f"{entity} row {index} must be a mapping.",
                ),)
            row_workspace = _text(row.get("Workspace ID"))
            if row_workspace and row_workspace.casefold() != workspace.casefold():
                return None, (ValidationIssue(
                    "Record Context", "cross_workspace_record",
                    f"{entity} row {index} belongs to a different Workspace ID.",
                ),)
    return normalized, ()


def prepare_activity_with_settings(
    record: Mapping[str, Any],
    *,
    workspace_id: Any,
    context_workspace_id: Any,
    context: Mapping[str, Any] | None,
    activity_types: Sequence[Any],
    activity_statuses: Sequence[Any],
    directions: Sequence[Any] = (),
    outcomes: Sequence[Any] = (),
    owners: Sequence[Any] = (),
    today: date | None = None,
    date_format: str | None = None,
    operation: str = "create",
) -> ActivityPreparationResult:
    """Prepare an Activity using Settings and the shared relationship validator.

    All option and record snapshots must belong to the same Workspace ID.
    A caller must persist the returned fixed-date values through the central
    service; this function has no persistence or ID-allocation side effects.
    """
    issues: list[ValidationIssue] = []
    warnings: list[ValidationIssue] = []
    prepared = dict(record)
    if operation not in {"create", "update"}:
        issues.append(ValidationIssue("Operation", "invalid_operation", "Operation must be 'create' or 'update'."))

    scoped_context, context_issues = _workspace_context(
        context, workspace_id=workspace_id, context_workspace_id=context_workspace_id,
    )
    issues.extend(context_issues)

    active_types, type_issues = _validated_options(
        activity_types, label="Activity Types", require_contact_flag=True,
    )
    issues.extend(type_issues)
    active_statuses, status_issues = _validated_options(activity_statuses, label="Activity Statuses")
    issues.extend(status_issues)

    direction_rows = []
    outcome_rows = []
    if directions:
        direction_rows, direction_issues = _validated_options(directions, label="Activity Directions")
        issues.extend(direction_issues)
    elif not is_blank(prepared.get("Direction")):
        issues.append(ValidationIssue(
            "Direction Settings", "missing_direction_settings",
            "A supplied Direction must be checked against configured Activity Directions.",
        ))
    if outcomes:
        outcome_rows, outcome_issues = _validated_options(outcomes, label="Activity Outcomes")
        issues.extend(outcome_issues)
    elif not is_blank(prepared.get("Outcome")):
        issues.append(ValidationIssue(
            "Outcome Settings", "missing_outcome_settings",
            "A supplied Outcome must be checked against configured Activity Outcomes.",
        ))

    selected_type = None
    type_key = None
    counts_as_contact = False
    if not type_issues and not is_blank(prepared.get("Activity Type")):
        wanted = _text(prepared.get("Activity Type")).casefold()
        matches = [
            row for row in active_types
            if wanted in {_option_key(row).casefold(), _option_label(row).casefold()}
        ]
        if len(matches) != 1:
            code = "unknown_activity_type" if not matches else "ambiguous_activity_type"
            issues.append(ValidationIssue(
                "Activity Type", code,
                "Activity Type must match exactly one active Settings key or display label.",
            ))
        else:
            selected_type = matches[0]
            type_key = _option_key(selected_type)
            prepared["Activity Type"] = _option_label(selected_type)
            counts_as_contact = bool(_contact_flag(selected_type))

    owner_rows, owner_issues = _setting_rows(owners, label="Owners")
    issues.extend(owner_issues)
    owner_id = None
    if not is_blank(prepared.get("Activity Owner")):
        as_of = _parse_date(prepared.get("Activity Date"), date_format) or today or date.today()
        owner_id, owner_issue = resolve_workspace_owner_id(
            workspace_id, prepared.get("Activity Owner"), owner_rows,
            as_of=as_of, require_active=True,
        )
        if owner_issue:
            issues.append(ValidationIssue("Activity Owner", "owner_not_resolved", owner_issue))

    if operation in {"create", "update"}:
        try:
            prepared = prepare_system_managed_fields(
                "activities", prepared, operation=operation,
                existing_record=(
                    next(
                        (row for row in (
                            list((scoped_context or {}).get("records", {}).get("activities", {}).values())
                            if isinstance((scoped_context or {}).get("records", {}).get("activities", {}), Mapping)
                            else (scoped_context or {}).get("records", {}).get("activities", [])
                         )
                         if isinstance(row, Mapping)
                         and str(row.get("Activity ID", "")).strip().casefold()
                         == str(prepared.get("Activity ID", "")).strip().casefold()),
                        None,
                    ) if operation == "update" else None
                ),
                today=today,
            )
        except (TypeError, ValueError) as exc:
            issues.append(ValidationIssue("System Fields", "system_field_preparation_failed", str(exc)))

    if scoped_context is not None:
        activity_rows = scoped_context["records"]["activities"]
        if isinstance(activity_rows, Mapping):
            activity_rows = list(activity_rows.values())
        current_exists = any(
            isinstance(row, Mapping)
            and str(row.get("Activity ID", "")).strip().casefold()
            == str(prepared.get("Activity ID", "")).strip().casefold()
            for row in activity_rows
        )
        if operation == "update" and not current_exists:
            issues.append(ValidationIssue(
                "Activity ID", "record_not_found",
                "The Activity to update does not exist in this Workspace.",
            ))
        choices = {
            "Activity Type": {_option_key(row): _option_label(row) for row in active_types},
            "Activity Status": {_option_key(row): _option_label(row) for row in active_statuses},
        }
        if direction_rows:
            choices["Direction"] = {_option_key(row): _option_label(row) for row in direction_rows}
        if outcome_rows:
            choices["Outcome"] = {_option_key(row): _option_label(row) for row in outcome_rows}
        shared_issues = validate_record(
            "activities", prepared, choices=choices, context=scoped_context,
            multi_user=False, date_format=date_format, today=today,
            allow_existing_id=(operation == "update" and current_exists),
        )
        for issue in shared_issues:
            (warnings if issue.severity == "warning" else issues).append(issue)

    canonical_status = _workflow_record_with_canonical_labels(
        {"Activity Status": prepared.get("Activity Status")},
        {"Activity Status": {_option_key(row): _option_label(row) for row in active_statuses}},
    ).get("Activity Status")
    counts_as_contact = counts_as_contact and str(canonical_status or "").strip().casefold() == "completed"

    return ActivityPreparationResult(
        record=prepared,
        issues=tuple(issues),
        warnings=tuple(warnings),
        activity_type_key=type_key,
        counts_as_contact=counts_as_contact,
        owner_id=owner_id,
    )


def calculate_last_contact_date(
    entity_key: str,
    record_id: Any,
    activities: Sequence[Mapping[str, Any]],
    activity_types: Sequence[Any],
    *,
    date_format: str | None = None,
) -> date | None:
    """Return latest qualifying completed contact date for one Lead or Customer.

    This uses only the explicit Lead ID or Customer ID on each Activity. It
    never infers a Customer from a Lead or a Lead/Customer from a Deal ID.
    Callers should supply validated Activity snapshots from the same workspace.
    """
    related_field = {"leads": "Lead ID", "customers": "Customer ID"}.get(entity_key)
    if related_field is None:
        raise ValueError("entity_key must be 'leads' or 'customers'.")
    if is_blank(record_id):
        return None

    rows, issues = _setting_rows(activity_types, label="Activity Types")
    if issues:
        return None
    contact_by_value: dict[str, bool] = {}
    for row in rows:
        key, label = _option_key(row), _option_label(row)
        flag = _contact_flag(row)
        if flag is None:
            return None
        contact_by_value[key.casefold()] = flag
        contact_by_value[label.casefold()] = flag

    wanted_id = _text(record_id).casefold()
    latest = None
    for activity in activities:
        if _text(activity.get(related_field)).casefold() != wanted_id:
            continue
        normalized = _workflow_record_with_canonical_labels(activity, {})
        if _text(normalized.get("Activity Status")).casefold() != "completed":
            continue
        activity_type = _text(activity.get("Activity Type")).casefold()
        if contact_by_value.get(activity_type) is not True:
            continue
        activity_date = _parse_date(activity.get("Activity Date"), date_format)
        if activity_date is not None and (latest is None or activity_date > latest):
            latest = activity_date
    return latest

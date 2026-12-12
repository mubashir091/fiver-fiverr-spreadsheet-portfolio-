"""In-memory Settings data model and validation services for the CRM foundation.

This stage validates configuration snapshots; it does not persist them. The
approved central API/database must own production writes and immutable history.
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from typing import Any, Mapping, Sequence

from core.attribution import validate_identity_configuration


@dataclass(frozen=True)
class SettingsOption:
    """A configurable list item whose key is stable while its label may change."""

    key: str
    label: str
    active: bool = True
    display_order: int = 1
    attributes: tuple[tuple[str, Any], ...] = ()


@dataclass(frozen=True)
class OwnerIdentity:
    workspace_id: str
    owner_id: str
    owner_name: str
    active_status: str
    start_date: date | str | None = None
    end_date: date | str | None = None


@dataclass(frozen=True)
class TeamIdentity:
    workspace_id: str
    team_id: str
    team_name: str
    active_status: str
    start_date: date | str | None = None
    end_date: date | str | None = None


@dataclass(frozen=True)
class TeamMembership:
    workspace_id: str
    owner_id: str
    team_id: str
    effective_from: date | str
    effective_to: date | str | None = None


def _as_mapping(row: Any) -> dict[str, Any]:
    if isinstance(row, Mapping):
        return dict(row)
    if isinstance(row, SettingsOption):
        return {
            "key": row.key, "label": row.label, "active": row.active,
            "display_order": row.display_order, **dict(row.attributes),
        }
    if isinstance(row, OwnerIdentity):
        return {
            "Workspace ID": row.workspace_id, "Owner ID": row.owner_id,
            "Owner Name": row.owner_name, "Active Status": row.active_status,
            "Start Date": row.start_date, "End Date": row.end_date,
        }
    if isinstance(row, TeamIdentity):
        return {
            "Workspace ID": row.workspace_id, "Team ID": row.team_id,
            "Team Name": row.team_name, "Active Status": row.active_status,
            "Start Date": row.start_date, "End Date": row.end_date,
        }
    if isinstance(row, TeamMembership):
        return {
            "Workspace ID": row.workspace_id, "Owner ID": row.owner_id,
            "Team ID": row.team_id, "Effective From": row.effective_from,
            "Effective To": row.effective_to,
        }
    raise TypeError(f"Unsupported Settings row type: {type(row).__name__}.")


def _value(row: Mapping[str, Any], *names: str, default=None):
    for name in names:
        if name in row:
            return row[name]
    return default


def _text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def _active(value: Any) -> bool | None:
    if isinstance(value, bool):
        return value
    normalized = _text(value).casefold()
    if normalized in {"active", "true", "yes", "1"}:
        return True
    if normalized in {"inactive", "false", "no", "0"}:
        return False
    return None


def validate_option_table(
    options: Sequence[SettingsOption | Mapping[str, Any]],
    *,
    group_name: str,
    required_active_keys: Sequence[str] = (),
) -> tuple[str, ...]:
    """Validate one configurable option table without changing its stable keys.

    Supported aliases let service callers consume either dataclass objects or
    worksheet/API-shaped mappings. Additional option attributes are preserved
    for flags such as 'Counts as Last Contact' and 'Include in Next Follow-up'.
    """
    issues: list[str] = []
    rows = []
    for position, item in enumerate(options, start=1):
        try:
            row = _as_mapping(item)
        except TypeError as exc:
            issues.append(f"{group_name} row {position}: {exc}")
            continue
        key = _text(_value(row, "key", "Option Key", "Stable Key"))
        label = _text(_value(row, "label", "Display Label", "Option Label"))
        active = _active(_value(row, "active", "Active", "Active Status"))
        order = _value(row, "display_order", "Display Order")
        if not key:
            issues.append(f"{group_name} row {position} requires a stable option key.")
        if not label:
            issues.append(f"{group_name} row {position} requires a display label.")
        if active is None:
            issues.append(f"{group_name} row {position} must specify Active or Inactive.")
        if isinstance(order, bool) or not isinstance(order, int) or order < 1:
            issues.append(f"{group_name} row {position} Display Order must be a positive whole number.")
        rows.append((key.casefold(), label.casefold(), active, order, position))

    seen_keys: set[str] = set()
    seen_labels: set[str] = set()
    seen_orders: set[int] = set()
    for key, label, active, order, position in rows:
        if key and key in seen_keys:
            issues.append(f"{group_name} contains duplicate stable key {key!r}.")
        elif key:
            seen_keys.add(key)
        if label and label in seen_labels:
            issues.append(f"{group_name} contains duplicate display label {label!r}.")
        elif label:
            seen_labels.add(label)
        if isinstance(order, int) and not isinstance(order, bool) and order > 0:
            if order in seen_orders:
                issues.append(f"{group_name} contains duplicate Display Order {order}.")
            seen_orders.add(order)

    for required_key in required_active_keys:
        matching = [row for row in rows if row[0] == str(required_key).strip().casefold()]
        if not matching:
            issues.append(f"{group_name} must retain required option key {required_key!r}.")
        elif matching[0][2] is not True:
            issues.append(f"{group_name} required option {required_key!r} must remain active.")
    return tuple(issues)


def validate_option_table_change(
    existing_options: Sequence[SettingsOption | Mapping[str, Any]],
    proposed_options: Sequence[SettingsOption | Mapping[str, Any]],
    *,
    group_name: str,
) -> tuple[str, ...]:
    """Prevent removal of historical option keys; renaming/deactivation is allowed."""
    existing_keys = {
        _text(_value(_as_mapping(row), "key", "Option Key", "Stable Key")).casefold()
        for row in existing_options
    }
    proposed_keys = {
        _text(_value(_as_mapping(row), "key", "Option Key", "Stable Key")).casefold()
        for row in proposed_options
    }
    missing = sorted(key for key in existing_keys if key and key not in proposed_keys)
    return tuple(
        f"{group_name} cannot delete historical option key {key!r}; deactivate it instead."
        for key in missing
    )


def validate_workspace_identity_configuration(
    workspace_id: Any,
    owners: Sequence[OwnerIdentity | Mapping[str, Any]],
    teams: Sequence[TeamIdentity | Mapping[str, Any]],
    memberships: Sequence[TeamMembership | Mapping[str, Any]],
) -> tuple[str, ...]:
    """Validate workspace isolation and delegate ID/date rules to attribution."""
    workspace = _text(workspace_id)
    if not workspace:
        return ("Workspace ID is required for Settings identity configuration.",)

    owner_rows = [_as_mapping(row) for row in owners]
    team_rows = [_as_mapping(row) for row in teams]
    membership_rows = [_as_mapping(row) for row in memberships]
    issues: list[str] = []
    for label, rows in (
        ("Owner", owner_rows), ("Team", team_rows),
        ("Team membership", membership_rows),
    ):
        for position, row in enumerate(rows, start=1):
            row_workspace = _text(row.get("Workspace ID"))
            if not row_workspace:
                issues.append(f"{label} row {position} requires Workspace ID.")
            elif row_workspace.casefold() != workspace.casefold():
                issues.append(
                    f"{label} row {position} belongs to a different Workspace ID; "
                    "cross-workspace references are not allowed."
                )

    # Existing attribution validation remains the single source for stable ID,
    # effective-date and non-overlapping primary-team membership rules.
    issues.extend(validate_identity_configuration(owner_rows, team_rows, membership_rows))
    return tuple(issues)


def validate_identity_configuration_change(
    entity_name: str,
    existing_rows: Sequence[Mapping[str, Any]],
    proposed_rows: Sequence[Mapping[str, Any]],
    *,
    id_field: str,
    workspace_id: str,
) -> tuple[str, ...]:
    """Keep historical identity rows and IDs; permit rename and deactivation.

    Deletion is represented by retaining the row with Active Status='Inactive'.
    This helper validates a proposed snapshot and does not persist it.
    """
    workspace = _text(workspace_id)
    if not workspace:
        return ("Workspace ID is required.",)
    existing_by_id = {
        _text(row.get(id_field)).casefold(): row
        for row in existing_rows if _text(row.get(id_field))
    }
    proposed_by_id = {
        _text(row.get(id_field)).casefold(): row
        for row in proposed_rows if _text(row.get(id_field))
    }
    issues: list[str] = []
    for stable_id, old_row in existing_by_id.items():
        if stable_id not in proposed_by_id:
            issues.append(
                f"{entity_name} ID {old_row.get(id_field)!r} cannot be deleted or reused; "
                "mark the identity Inactive instead."
            )
            continue
        new_row = proposed_by_id[stable_id]
        old_workspace = _text(old_row.get("Workspace ID"))
        new_workspace = _text(new_row.get("Workspace ID"))
        if old_workspace.casefold() != workspace.casefold() or new_workspace.casefold() != workspace.casefold():
            issues.append(f"{entity_name} ID {old_row.get(id_field)!r} cannot move between workspaces.")
    return tuple(issues)

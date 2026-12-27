"""In-memory Settings data model and validation services for the CRM foundation.

This stage validates configuration snapshots; it does not persist them. The
approved central API/database must own production writes and immutable history.
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from decimal import Decimal, InvalidOperation
from typing import Any, Mapping, Sequence

from core.attribution import (
    primary_team_on_date as _primary_team_on_date,
    resolve_owner_id as _resolve_owner_id,
    resolve_team_id as _resolve_team_id,
    validate_identity_configuration,
)


@dataclass(frozen=True)
class SettingsOption:
    """A configurable list item whose key is stable while its label may change."""

    key: str
    label: str
    active: bool = True
    display_order: int = 1
    attributes: tuple[tuple[str, Any], ...] = ()


@dataclass(frozen=True)
class DealStage:
    key: str
    stage_name: str
    probability: Any
    category: str
    active: bool = True
    display_order: int = 1
    description: str = ""


@dataclass(frozen=True)
class ReportingCurrency:
    code: str
    symbol: str
    decimal_places: int = 2


@dataclass(frozen=True)
class SettingsValidationResult:
    issues: tuple[str, ...] = ()
    warnings: tuple[str, ...] = ()

    @property
    def is_valid(self) -> bool:
        return not self.issues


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
    if isinstance(row, DealStage):
        return {
            "Stage Key": row.key, "Stage Name": row.stage_name,
            "Probability": row.probability, "Stage Category": row.category,
            "Active": row.active, "Display Order": row.display_order,
            "Description": row.description,
        }
    if isinstance(row, ReportingCurrency):
        return {"Reporting Currency Code": row.code, "Currency Symbol": row.symbol,
               "Currency Decimal Places": row.decimal_places}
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
        key = _text(_value(row, "key", "Option Key", "Stable Key", "Stage Key"))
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
        _text(_value(_as_mapping(row), "key", "Option Key", "Stable Key", "Stage Key")).casefold()
        for row in existing_options
    }
    proposed_keys = {
        _text(_value(_as_mapping(row), "key", "Option Key", "Stable Key", "Stage Key")).casefold()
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
    proposed_by_id: dict[str, Mapping[str, Any]] = {}
    issues: list[str] = []
    for position, row in enumerate(proposed_rows, start=1):
        stable_id = _text(row.get(id_field)).casefold()
        if not stable_id:
            issues.append(f"{entity_name} row {position} requires {id_field}.")
            continue
        if stable_id in proposed_by_id:
            issues.append(f"{entity_name} contains duplicate stable ID {row.get(id_field)!r}.")
            continue
        proposed_by_id[stable_id] = row
        row_workspace = _text(row.get("Workspace ID"))
        if row_workspace.casefold() != workspace.casefold():
            issues.append(f"{entity_name} row {position} must remain in Workspace ID {workspace!r}.")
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



def validate_deal_stage_table(
    stages: Sequence[DealStage | Mapping[str, Any]],
    *,
    required_stage_keys: Sequence[str] = ("closed_won", "closed_lost"),
) -> tuple[str, ...]:
    """Validate configurable pipeline stages while preserving outcome semantics."""
    issues: list[str] = []
    normalized_rows: list[tuple[str, str, str, Decimal | None, bool | None, Any]] = []
    for position, item in enumerate(stages, start=1):
        try:
            row = _as_mapping(item)
        except TypeError as exc:
            issues.append(f"Deal Stages row {position}: {exc}")
            continue
        key = _text(_value(row, "Stage Key", "key", "Option Key"))
        label = _text(_value(row, "Stage Name", "Display Name", "label"))
        category = _text(_value(row, "Stage Category", "category")).casefold()
        active = _active(_value(row, "Active", "active", "Active Status"))
        probability_value = _value(row, "Probability", "probability")
        order = _value(row, "Display Order", "display_order")
        probability = None
        try:
            if isinstance(probability_value, bool):
                raise InvalidOperation
            probability = Decimal(str(probability_value).strip())
            if not probability.is_finite() or probability < 0 or probability > 1:
                raise InvalidOperation
        except (InvalidOperation, ValueError, AttributeError):
            issues.append(
                f"Deal Stages row {position} Probability must be a finite percentage from 0% to 100%."
            )
        if not key:
            issues.append(f"Deal Stages row {position} requires a stable Stage Key.")
        if not label:
            issues.append(f"Deal Stages row {position} requires a Stage Name.")
        if category not in {"open", "won", "lost"}:
            issues.append(f"Deal Stages row {position} Stage Category must be Open, Won or Lost.")
        if active is None:
            issues.append(f"Deal Stages row {position} must specify Active or Inactive.")
        if isinstance(order, bool) or not isinstance(order, int) or order < 1:
            issues.append(f"Deal Stages row {position} Display Order must be a positive whole number.")
        if probability is not None and category == "won" and probability != Decimal("1"):
            issues.append(f"Won stage {key!r} must have 100% probability.")
        if probability is not None and category == "lost" and probability != Decimal("0"):
            issues.append(f"Lost stage {key!r} must have 0% probability.")
        normalized_rows.append((key.casefold(), label.casefold(), category, probability, active, order))

    for field_name, field_index in (
        ("Stage Key", 0), ("Stage Name", 1), ("Display Order", 5)
    ):
        seen: set[Any] = set()
        for row in normalized_rows:
            value = row[field_index]
            if value in (None, ""):
                continue
            if value in seen:
                issues.append(f"Deal Stages contains duplicate {field_name} value {value!r}.")
            seen.add(value)

    for required_key in required_stage_keys:
        matching = [row for row in normalized_rows if row[0] == str(required_key).strip().casefold()]
        if not matching:
            issues.append(f"Deal Stages must retain required terminal Stage Key {required_key!r}.")
            continue
        expected_category = "won" if str(required_key).casefold() == "closed_won" else "lost"
        if matching[0][2] != expected_category:
            issues.append(f"Required stage {required_key!r} cannot change its {expected_category.title()} meaning.")
        if matching[0][4] is not True:
            issues.append(f"Required terminal stage {required_key!r} must remain active.")
    if not any(row[2] == "won" and row[4] is True for row in normalized_rows):
        issues.append("At least one active Won stage must remain available.")
    if not any(row[2] == "lost" and row[4] is True for row in normalized_rows):
        issues.append("At least one active Lost stage must remain available.")
    return tuple(issues)


def validate_deal_stage_table_change(
    existing_stages: Sequence[DealStage | Mapping[str, Any]],
    proposed_stages: Sequence[DealStage | Mapping[str, Any]],
    *,
    referenced_stage_keys: Sequence[str] = (),
) -> tuple[str, ...]:
    """Prevent deletion/reclassification and unsafe deactivation of used stages."""
    issues = list(validate_deal_stage_table(proposed_stages))
    issues.extend(validate_option_table_change(
        existing_stages, proposed_stages, group_name="Deal Stages"
    ))
    proposed_by_key = {}
    for item in proposed_stages:
        row = _as_mapping(item)
        key = _text(_value(row, "Stage Key", "key", "Option Key")).casefold()
        if key and key not in proposed_by_key:
            proposed_by_key[key] = row
    for item in existing_stages:
        old = _as_mapping(item)
        key = _text(_value(old, "Stage Key", "key", "Option Key")).casefold()
        if not key or key not in proposed_by_key:
            continue
        old_category = _text(_value(old, "Stage Category", "category")).casefold()
        new_category = _text(_value(proposed_by_key[key], "Stage Category", "category")).casefold()
        if old_category != new_category:
            issues.append(
                f"Deal Stage {key!r} cannot change its historical {old_category.title()} category."
            )
        if key in {str(value).strip().casefold() for value in referenced_stage_keys}:
            if _active(_value(proposed_by_key[key], "Active", "active", "Active Status")) is not True:
                issues.append(
                    f"Deal Stage {key!r} is referenced by existing Deals and cannot be deactivated "
                    "until a controlled migration or replacement mapping is completed."
                )
    return tuple(issues)


def validate_reporting_currency(
    currency: ReportingCurrency | Mapping[str, Any],
    *,
    currency_catalog: Mapping[str, Any],
    existing_currency_code: str | None = None,
    existing_records_present: bool = False,
    migration_confirmed: bool = False,
) -> SettingsValidationResult:
    """Validate one reporting currency against an authoritative ISO currency catalog.

    The catalog maps ISO 4217 codes to their standard minor-unit decimal places,
    or to mappings containing 'decimal_places'. A production caller must supply
    a current catalog; this module does not guess whether an arbitrary 3-letter
    code is an officially assigned currency.
    """
    row = _as_mapping(currency)
    code = _text(_value(row, "Reporting Currency Code", "Currency Code", "code")).upper()
    symbol = _text(_value(row, "Currency Symbol", "symbol"))
    places = _value(row, "Currency Decimal Places", "decimal_places")
    issues: list[str] = []
    warnings: list[str] = []

    if len(code) != 3 or not code.isalpha() or not code.isascii():
        issues.append("Reporting Currency Code must be a three-letter ISO 4217 code.")
    catalog_key = next((key for key in currency_catalog if str(key).upper() == code), None)
    if not catalog_key:
        issues.append(
            f"Reporting Currency Code {code!r} is not present in the supplied ISO currency catalog."
        )
        standard_places = None
    else:
        catalog_value = currency_catalog[catalog_key]
        if isinstance(catalog_value, Mapping):
            standard_places = catalog_value.get("decimal_places")
        else:
            standard_places = catalog_value
        if isinstance(standard_places, bool) or not isinstance(standard_places, int) or not 0 <= standard_places <= 4:
            issues.append(f"Currency catalog entry for {code!r} has invalid decimal-place metadata.")
            standard_places = None

    if not symbol:
        issues.append("Currency Symbol is required as a display aid.")
    if isinstance(places, bool) or not isinstance(places, int) or not 0 <= places <= 4:
        issues.append("Currency Decimal Places must be a supported whole number from 0 to 4.")
    elif standard_places is not None and places != standard_places:
        warnings.append(
            f"Currency Decimal Places ({places}) deliberately differs from the ISO standard "
            f"({standard_places}) for {code}; confirm this display override."
        )

    old_code = _text(existing_currency_code).upper()
    if existing_records_present and old_code and code and old_code != code:
        if not migration_confirmed:
            issues.append(
                f"Changing reporting currency from {old_code} to {code} requires a controlled "
                "migration or explicit confirmation; existing amounts must not be reinterpreted."
            )
        else:
            warnings.append(
                f"Reporting currency changed from {old_code} to {code}; preserve the historical "
                "currency meaning and record the approved migration."
            )
    return SettingsValidationResult(tuple(issues), tuple(warnings))



def _workspace_rows(
    workspace_id: Any,
    rows: Sequence[Any],
    *,
    entity_name: str,
) -> tuple[list[dict[str, Any]], str | None]:
    workspace = _text(workspace_id)
    if not workspace:
        return [], "Workspace ID is required for " + entity_name + " resolution."
    scoped = []
    for item in rows:
        row = _as_mapping(item)
        if _text(row.get("Workspace ID")).casefold() == workspace.casefold():
            scoped.append(row)
    return scoped, None


def resolve_workspace_owner_id(
    workspace_id: Any,
    owner_value: Any,
    owners: Sequence[OwnerIdentity | Mapping[str, Any]],
    *,
    as_of: date,
    require_active: bool = True,
) -> tuple[str | None, str | None]:
    """Resolve an Owner only inside the requested workspace using its stable ID."""
    if not isinstance(as_of, date):
        return None, "A valid effective date is required for Owner resolution."
    scoped, issue = _workspace_rows(workspace_id, owners, entity_name="Owner")
    if issue:
        return None, issue
    return _resolve_owner_id(owner_value, scoped, as_of=as_of, require_active=require_active)


def resolve_workspace_team_id(
    workspace_id: Any,
    team_value: Any,
    teams: Sequence[TeamIdentity | Mapping[str, Any]],
    *,
    require_active: bool = True,
) -> tuple[str | None, str | None]:
    """Resolve a Team only inside the requested workspace using its stable ID."""
    scoped, issue = _workspace_rows(workspace_id, teams, entity_name="Team")
    if issue:
        return None, issue
    return _resolve_team_id(team_value, scoped, require_active=require_active)


def resolve_workspace_primary_team(
    workspace_id: Any,
    owner_id: Any,
    effective_date: date,
    memberships: Sequence[TeamMembership | Mapping[str, Any]],
) -> tuple[str | None, str | None]:
    """Resolve the one primary Team effective for an Owner within a workspace."""
    if not isinstance(effective_date, date):
        return None, "A valid effective date is required for team membership resolution."
    if not _text(owner_id):
        return None, "Stable Owner ID is required for team membership resolution."
    scoped, issue = _workspace_rows(workspace_id, memberships, entity_name="Team membership")
    if issue:
        return None, issue
    return _primary_team_on_date(str(owner_id), effective_date, scoped)



@dataclass(frozen=True)
class TargetOwnerResolution:
    """Stable Owner/Team identity resolved for a new Sales Target."""

    owner_id: str | None
    scope: str | None
    issue: str | None = None


def resolve_target_owner_identity(
    workspace_id: Any,
    owner_value: Any,
    target_scope: Any,
    owners: Sequence[OwnerIdentity | Mapping[str, Any]],
    teams: Sequence[TeamIdentity | Mapping[str, Any]],
    *,
    as_of: date,
    scope_choices: Mapping[str, str] | None = None,
    require_active: bool = True,
) -> TargetOwnerResolution:
    """Resolve a Sales Target's display selection to a stable workspace ID."""
    if not _text(workspace_id):
        return TargetOwnerResolution(None, None, "Workspace ID is required for Target Owner resolution.")
    if not isinstance(as_of, date):
        return TargetOwnerResolution(None, None, "A valid assignment date is required for Target Owner resolution.")

    choices = scope_choices or {"individual": "Individual", "team": "Team"}
    wanted_scope = _text(target_scope).casefold()
    scope = None
    for key, label in choices.items():
        if wanted_scope in {str(key).strip().casefold(), str(label).strip().casefold()}:
            scope = str(key).strip().casefold()
            break
    if scope not in {"individual", "team"}:
        return TargetOwnerResolution(None, None, "Target Scope must resolve to Individual or Team.")

    if scope == "individual":
        owner_id, issue = resolve_workspace_owner_id(
            workspace_id, owner_value, owners, as_of=as_of, require_active=require_active
        )
    else:
        owner_id, issue = resolve_workspace_team_id(
            workspace_id, owner_value, teams, require_active=require_active
        )
    if issue:
        return TargetOwnerResolution(None, scope, issue)
    return TargetOwnerResolution(owner_id, scope)

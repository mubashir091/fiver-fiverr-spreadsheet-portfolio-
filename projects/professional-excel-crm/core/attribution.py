"""Stable owner/team identity and historical deal attribution services.

This module is a pure service-layer prototype. It does not persist history.
Production snapshots and correction events must be stored transactionally by
the approved central database, not in workbook rows or local SQLite copies.
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from typing import Any, Mapping, Sequence

from core.validation import _parse_date, is_blank


@dataclass(frozen=True)
class ClosureAttribution:
    workspace_id: str
    deal_id: str
    actual_close_date: date
    owner_id_at_close: str | None
    team_id_at_close: str | None


@dataclass(frozen=True)
class AttributionCorrection:
    workspace_id: str
    deal_id: str
    corrected_at: date
    effective_date: date
    previous_owner_id: str | None
    corrected_owner_id: str | None
    previous_team_id: str | None
    corrected_team_id: str | None
    actor_id: str
    reason: str


@dataclass(frozen=True)
class MembershipCorrection:
    workspace_id: str
    owner_id: str
    previous_team_id: str
    corrected_team_id: str
    previous_effective_from: date
    previous_effective_to: date | None
    corrected_effective_from: date
    corrected_effective_to: date | None
    corrected_at: date
    actor_id: str
    reason: str


@dataclass(frozen=True)
class AttributionResult:
    snapshot: ClosureAttribution | None
    issues: tuple[str, ...] = ()
    warnings: tuple[str, ...] = ()


@dataclass(frozen=True)
class CorrectionResult:
    snapshot: ClosureAttribution | None
    audit_event: AttributionCorrection | None
    issues: tuple[str, ...] = ()
    warnings: tuple[str, ...] = ()


def _normal(value: Any) -> str:
    return "" if is_blank(value) else str(value).strip().casefold()


def _date(value: Any, field: str) -> tuple[date | None, str | None]:
    parsed = _parse_date(value)
    if parsed is None and not is_blank(value):
        return None, f"{field} is not a valid date."
    return parsed, None


def _rows(value: Sequence[Mapping[str, Any]] | None) -> list[Mapping[str, Any]]:
    return [row for row in (value or ()) if isinstance(row, Mapping)]


def _unique_index(rows: list[Mapping[str, Any]], id_field: str, name: str) -> tuple[dict[str, Mapping[str, Any]], list[str]]:
    index: dict[str, Mapping[str, Any]] = {}
    issues: list[str] = []
    for position, row in enumerate(rows, start=1):
        identifier = str(row.get(id_field, "")).strip()
        if not identifier:
            issues.append(f"{name} row {position} is missing {id_field}.")
            continue
        key = identifier.casefold()
        if key in index:
            issues.append(f"{name} ID {identifier!r} is duplicated.")
            continue
        index[key] = row
    return index, issues


def validate_identity_configuration(
    owners: Sequence[Mapping[str, Any]],
    teams: Sequence[Mapping[str, Any]],
    memberships: Sequence[Mapping[str, Any]],
) -> tuple[str, ...]:
    """Validate permanent identities and non-overlapping primary-team history."""
    owner_rows, team_rows, membership_rows = _rows(owners), _rows(teams), _rows(memberships)
    owner_index, issues = _unique_index(owner_rows, "Owner ID", "Owner")
    team_index, team_issues = _unique_index(team_rows, "Team ID", "Team")
    issues.extend(team_issues)

    for label, rows in (("Owner", owner_rows), ("Team", team_rows)):
        for position, row in enumerate(rows, start=1):
            if is_blank(row.get(f"{label} Name")):
                issues.append(f"{label} row {position} is missing {label} Name.")
            status = _normal(row.get("Active Status"))
            if status not in {"active", "inactive"}:
                issues.append(f"{label} row {position} must have Active Status Active or Inactive.")
            start, start_issue = _date(row.get("Start Date"), f"{label} Start Date")
            end, end_issue = _date(row.get("End Date"), f"{label} End Date")
            if start_issue:
                issues.append(start_issue)
            if end_issue:
                issues.append(end_issue)
            if start and end and end < start:
                issues.append(f"{label} row {position} End Date cannot precede Start Date.")

    ranges: dict[str, list[tuple[date, date | None, int]]] = {}
    for position, row in enumerate(membership_rows, start=1):
        owner_id = str(row.get("Owner ID", "")).strip()
        team_id = str(row.get("Team ID", "")).strip()
        owner_key, team_key = owner_id.casefold(), team_id.casefold()
        if not owner_id or owner_key not in owner_index:
            issues.append(f"Team membership row {position} references an unknown Owner ID.")
        if not team_id or team_key not in team_index:
            issues.append(f"Team membership row {position} references an unknown Team ID.")
        start, start_issue = _date(row.get("Effective From"), "Membership Effective From")
        end, end_issue = _date(row.get("Effective To"), "Membership Effective To")
        if start_issue:
            issues.append(f"Team membership row {position}: {start_issue}")
        if end_issue:
            issues.append(f"Team membership row {position}: {end_issue}")
        if start is None:
            issues.append(f"Team membership row {position} requires Effective From.")
            continue
        if end and end < start:
            issues.append(f"Team membership row {position} Effective To cannot precede Effective From.")
            continue
        if owner_key in owner_index and team_key in team_index:
            ranges.setdefault(owner_key, []).append((start, end, position))

    for owner_key, owner_ranges in ranges.items():
        ordered = sorted(owner_ranges, key=lambda item: item[0])
        for previous, current in zip(ordered, ordered[1:]):
            previous_start, previous_end, previous_position = previous
            current_start, current_end, current_position = current
            if previous_end is None or current_start <= previous_end:
                owner_id = str(owner_index[owner_key].get("Owner ID", owner_key))
                issues.append(
                    f"Owner {owner_id!r} has overlapping primary-team membership periods "
                    f"in rows {previous_position} and {current_position}."
                )
    return tuple(issues)


def resolve_owner_id(
    owner_value: Any,
    owners: Sequence[Mapping[str, Any]],
    *,
    as_of: date,
    require_active: bool = True,
) -> tuple[str | None, str | None]:
    """Resolve an Owner ID or unique display name, validating its effective dates."""
    wanted = _normal(owner_value)
    if not wanted:
        return None, "Deal Owner is blank; the Deal cannot be attributed to an individual or team target."
    rows = _rows(owners)
    id_matches = [row for row in rows if _normal(row.get("Owner ID")) == wanted]
    matches = id_matches or [row for row in rows if _normal(row.get("Owner Name")) == wanted]
    if not matches:
        return None, f"Deal Owner {str(owner_value)!r} does not match a configured Owner ID or Owner Name."
    if len(matches) != 1:
        return None, f"Deal Owner {str(owner_value)!r} is ambiguous; resolve it using a unique stable Owner ID."
    row = matches[0]
    owner_id = str(row.get("Owner ID", "")).strip()
    if not owner_id:
        return None, "The matched Owner has no stable Owner ID."
    if require_active and _normal(row.get("Active Status")) != "active":
        return None, f"Owner {owner_id!r} is inactive and cannot be assigned to a new Deal."
    start, start_issue = _date(row.get("Start Date"), "Owner Start Date")
    end, end_issue = _date(row.get("End Date"), "Owner End Date")
    if start_issue or end_issue:
        return None, start_issue or end_issue
    if start and as_of < start:
        return None, f"Owner {owner_id!r} was not effective on {as_of.isoformat()}."
    if end and as_of > end:
        return None, f"Owner {owner_id!r} was no longer effective on {as_of.isoformat()}."
    return owner_id, None


def resolve_team_id(
    team_value: Any,
    teams: Sequence[Mapping[str, Any]],
    *,
    require_active: bool = True,
) -> tuple[str | None, str | None]:
    """Resolve a Team ID or unique display name without using names as keys."""
    wanted = _normal(team_value)
    if not wanted:
        return None, "Team is blank."
    rows = _rows(teams)
    id_matches = [row for row in rows if _normal(row.get("Team ID")) == wanted]
    matches = id_matches or [row for row in rows if _normal(row.get("Team Name")) == wanted]
    if not matches:
        return None, f"Team {str(team_value)!r} does not match a configured Team ID or Team Name."
    if len(matches) != 1:
        return None, f"Team {str(team_value)!r} is ambiguous; resolve it using a unique stable Team ID."
    row = matches[0]
    team_id = str(row.get("Team ID", "")).strip()
    if not team_id:
        return None, "The matched Team has no stable Team ID."
    if require_active and _normal(row.get("Active Status")) != "active":
        return None, f"Team {team_id!r} is inactive and cannot receive a new team target."
    return team_id, None


def primary_team_on_date(
    owner_id: str,
    effective_date: date,
    memberships: Sequence[Mapping[str, Any]],
) -> tuple[str | None, str | None]:
    """Return the one primary Team ID effective for an owner on a given date."""
    matches = []
    for row in _rows(memberships):
        if _normal(row.get("Owner ID")) != _normal(owner_id):
            continue
        start, start_issue = _date(row.get("Effective From"), "Membership Effective From")
        end, end_issue = _date(row.get("Effective To"), "Membership Effective To")
        if start_issue or end_issue or start is None:
            return None, "Team membership history contains an invalid or missing effective date."
        if start <= effective_date and (end is None or effective_date <= end):
            matches.append(row)
    if len(matches) > 1:
        return None, f"Owner {owner_id!r} has overlapping primary-team memberships on {effective_date.isoformat()}."
    if not matches:
        return None, None
    team_id = str(matches[0].get("Team ID", "")).strip()
    return (team_id, None) if team_id else (None, "The effective team membership has no Team ID.")


def build_closure_attribution_snapshot(
    *,
    workspace_id: Any,
    deal_id: Any,
    deal_owner: Any,
    actual_close_date: Any,
    owners: Sequence[Mapping[str, Any]],
    teams: Sequence[Mapping[str, Any]],
    memberships: Sequence[Mapping[str, Any]],
) -> AttributionResult:
    """Capture immutable owner/team IDs for a Deal's closure date.

    Identity configuration must be valid before this service is used. A
    missing team membership is a warning: individual attribution can still
    work, while team targets must exclude the Deal until the history is fixed.
    """
    workspace = str(workspace_id or "").strip()
    deal = str(deal_id or "").strip()
    if not workspace or not deal:
        return AttributionResult(None, ("Workspace ID and Deal ID are required for attribution.",))
    close_date, date_issue = _date(actual_close_date, "Actual Close Date")
    if date_issue or close_date is None:
        return AttributionResult(None, (date_issue or "Actual Close Date is required.",))
    owner_id, owner_issue = resolve_owner_id(
        deal_owner, owners, as_of=close_date, require_active=False,
    )
    if owner_issue:
        if is_blank(deal_owner):
            return AttributionResult(
                ClosureAttribution(workspace, deal, close_date, None, None),
                warnings=(owner_issue,),
            )
        return AttributionResult(None, (owner_issue,))
    team_id, team_issue = primary_team_on_date(owner_id, close_date, memberships)
    if team_id:
        team_id, team_issue = resolve_team_id(team_id, teams, require_active=False)
    if team_issue:
        return AttributionResult(
            ClosureAttribution(workspace, deal, close_date, owner_id, None),
            warnings=(team_issue,),
        )
    if team_id is None:
        return AttributionResult(
            ClosureAttribution(workspace, deal, close_date, owner_id, None),
            warnings=(f"Owner {owner_id!r} had no primary team on the Actual Close Date; team targets must exclude this Deal.",),
        )
    return AttributionResult(ClosureAttribution(workspace, deal, close_date, owner_id, team_id))


def matches_target_attribution(
    snapshot: ClosureAttribution,
    *,
    target_workspace_id: str,
    target_scope: str,
    target_owner_id: str,
) -> bool:
    """Match a target using workspace-scoped stable IDs, never display names."""
    if not target_workspace_id or snapshot.workspace_id.casefold() != target_workspace_id.strip().casefold():
        return False
    scope = _normal(target_scope)
    target_id = str(target_owner_id or "").strip()
    if not target_id:
        return False
    if scope == "individual":
        return bool(snapshot.owner_id_at_close) and snapshot.owner_id_at_close.casefold() == target_id.casefold()
    if scope == "team":
        return bool(snapshot.team_id_at_close) and snapshot.team_id_at_close.casefold() == target_id.casefold()
    return False


def correct_closure_attribution(
    snapshot: ClosureAttribution,
    *,
    corrected_owner: Any,
    reason: Any,
    corrected_at: date,
    actor_id: Any,
    owners: Sequence[Mapping[str, Any]],
    teams: Sequence[Mapping[str, Any]],
    memberships: Sequence[Mapping[str, Any]],
) -> CorrectionResult:
    """Create a replacement snapshot plus an auditable correction event.

    The caller must persist both atomically and retain the prior snapshot/event.
    This function never edits the supplied immutable snapshot.
    """
    correction_reason = str(reason or "").strip()
    correction_actor = str(actor_id or "").strip()
    if not correction_reason:
        return CorrectionResult(None, None, ("A reason is required for a historical owner correction.",))
    if not correction_actor:
        return CorrectionResult(None, None, ("The authenticated actor ID is required for a historical owner correction.",))
    owner_id, owner_issue = resolve_owner_id(
        corrected_owner, owners, as_of=snapshot.actual_close_date, require_active=False,
    )
    if owner_issue:
        return CorrectionResult(None, None, (owner_issue,))
    team_id, team_issue = primary_team_on_date(owner_id, snapshot.actual_close_date, memberships)
    if team_id:
        team_id, team_issue = resolve_team_id(team_id, teams, require_active=False)
    if team_issue:
        return CorrectionResult(None, None, (team_issue,))
    corrected_snapshot = ClosureAttribution(
        workspace_id=snapshot.workspace_id,
        deal_id=snapshot.deal_id,
        actual_close_date=snapshot.actual_close_date,
        owner_id_at_close=owner_id,
        team_id_at_close=team_id,
    )
    event = AttributionCorrection(
        workspace_id=snapshot.workspace_id,
        deal_id=snapshot.deal_id,
        corrected_at=corrected_at,
        effective_date=snapshot.actual_close_date,
        previous_owner_id=snapshot.owner_id_at_close,
        corrected_owner_id=owner_id,
        previous_team_id=snapshot.team_id_at_close,
        corrected_team_id=team_id,
        actor_id=correction_actor,
        reason=correction_reason,
    )
    warnings = (team_issue,) if team_id is None and team_issue else ()
    if team_id is None and not warnings:
        warnings = (f"Corrected Owner {owner_id!r} has no primary team on the Deal's Actual Close Date; team targets must exclude this Deal.",)
    return CorrectionResult(corrected_snapshot, event, warnings=warnings)



def build_membership_correction_event(
    *,
    workspace_id: Any,
    previous_membership: Mapping[str, Any],
    corrected_membership: Mapping[str, Any],
    corrected_at: date,
    actor_id: Any,
    reason: Any,
) -> tuple[MembershipCorrection | None, tuple[str, ...]]:
    """Build an auditable membership-history correction without mutating history.

    The central service must persist the corrected membership version and this
    event atomically. Existing closure snapshots are not silently recalculated.
    """
    workspace = str(workspace_id or "").strip()
    actor = str(actor_id or "").strip()
    correction_reason = str(reason or "").strip()
    if not workspace:
        return None, ("Workspace ID is required for a membership correction.",)
    if not actor:
        return None, ("The authenticated actor ID is required for a membership correction.",)
    if not correction_reason:
        return None, ("A reason is required for a membership correction.",)

    previous_owner = str(previous_membership.get("Owner ID", "")).strip()
    corrected_owner = str(corrected_membership.get("Owner ID", "")).strip()
    if not previous_owner or previous_owner.casefold() != corrected_owner.casefold():
        return None, ("A membership correction must preserve the same stable Owner ID.",)

    previous_team = str(previous_membership.get("Team ID", "")).strip()
    corrected_team = str(corrected_membership.get("Team ID", "")).strip()
    if not previous_team or not corrected_team:
        return None, ("Previous and corrected Team IDs are required.",)

    previous_start, issue = _date(previous_membership.get("Effective From"), "Previous Effective From")
    if issue or previous_start is None:
        return None, (issue or "Previous Effective From is required.",)
    previous_end, issue = _date(previous_membership.get("Effective To"), "Previous Effective To")
    if issue:
        return None, (issue,)
    corrected_start, issue = _date(corrected_membership.get("Effective From"), "Corrected Effective From")
    if issue or corrected_start is None:
        return None, (issue or "Corrected Effective From is required.",)
    corrected_end, issue = _date(corrected_membership.get("Effective To"), "Corrected Effective To")
    if issue:
        return None, (issue,)
    if previous_end and previous_end < previous_start:
        return None, ("Previous membership Effective To cannot precede Effective From.",)
    if corrected_end and corrected_end < corrected_start:
        return None, ("Corrected membership Effective To cannot precede Effective From.",)

    previous_values = (previous_team.casefold(), previous_start, previous_end)
    corrected_values = (corrected_team.casefold(), corrected_start, corrected_end)
    if previous_values == corrected_values:
        return None, ("The corrected membership must change the Team ID or effective date range.",)

    return MembershipCorrection(
        workspace_id=workspace,
        owner_id=previous_owner,
        previous_team_id=previous_team,
        corrected_team_id=corrected_team,
        previous_effective_from=previous_start,
        previous_effective_to=previous_end,
        corrected_effective_from=corrected_start,
        corrected_effective_to=corrected_end,
        corrected_at=corrected_at,
        actor_id=actor,
        reason=correction_reason,
    ), ()

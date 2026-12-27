"""Prepare Deal closure attribution snapshots and audited owner corrections.

This is a pure workflow adapter. The central CRM service must persist a new
snapshot or correction event atomically with the Deal update. This module does
not write records or history.
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from typing import Any, Mapping, Sequence

from core.attribution import (
    AttributionCorrection,
    ClosureAttribution,
    build_closure_attribution_snapshot,
    correct_closure_attribution,
    resolve_owner_id,
)
from core.validation import _parse_date, is_blank


@dataclass(frozen=True)
class DealClosureResult:
    """Prepared closure snapshot action plus blocking issues and warnings."""

    action: str
    snapshot: ClosureAttribution | None = None
    audit_event: AttributionCorrection | None = None
    issues: tuple[str, ...] = ()
    warnings: tuple[str, ...] = ()

    @property
    def is_valid(self) -> bool:
        return not self.issues

    @property
    def requires_persistence(self) -> bool:
        return self.is_valid and self.action in {"create_snapshot", "correct_snapshot"}


def _normal(value: Any) -> str:
    return "" if is_blank(value) else str(value).strip().casefold()


def _stage_category(stage_value: Any, stage_settings: Any) -> tuple[str | None, str | None]:
    """Resolve a configured stage label/key to Open, Won or Lost."""
    wanted = _normal(stage_value)
    if not wanted:
        return None, "Deal Stage is required."
    if stage_settings is None:
        return None, "Deal Stage cannot be resolved without the Settings stage table."
    if isinstance(stage_settings, Mapping):
        rows = []
        for key, item in stage_settings.items():
            if isinstance(item, Mapping):
                row = dict(item)
                row.setdefault("Stage Key", key)
                rows.append(row)
    else:
        rows = [row for row in stage_settings if isinstance(row, Mapping)]
    matches = []
    for row in rows:
        key = _normal(row.get("Stage Key", row.get("key")))
        label = _normal(row.get("Stage Name", row.get("Display Name", row.get("label"))))
        if wanted in {key, label}:
            matches.append(row)
    if len(matches) != 1:
        if not matches:
            return None, f"Deal Stage {stage_value!r} is missing from Settings."
        return None, f"Deal Stage {stage_value!r} matches multiple Settings rows."
    category = _normal(matches[0].get("Stage Category"))
    if category not in {"open", "won", "lost"}:
        return None, "Configured Deal Stage must have an Open, Won or Lost category."
    return category, None


def _matching_snapshots(
    snapshots: Sequence[ClosureAttribution],
    workspace_id: str,
    deal_id: str,
    close_date: date,
) -> list[ClosureAttribution]:
    return [
        item for item in snapshots
        if isinstance(item, ClosureAttribution)
        and item.workspace_id.casefold() == workspace_id.casefold()
        and item.deal_id.casefold() == deal_id.casefold()
        and item.actual_close_date == close_date
    ]


def prepare_deal_closure(
    proposed_deal: Mapping[str, Any],
    *,
    workspace_id: Any,
    stage_settings: Any,
    owners: Sequence[Mapping[str, Any]],
    teams: Sequence[Mapping[str, Any]],
    memberships: Sequence[Mapping[str, Any]],
    existing_deal: Mapping[str, Any] | None = None,
    closure_snapshots: Sequence[ClosureAttribution] = (),
    correction_reason: Any = None,
    actor_id: Any = None,
    corrected_at: date | None = None,
) -> DealClosureResult:
    """Prepare the immutable attribution action for a Deal create/update.

    - First transition from an Open stage to Won/Lost creates a closure snapshot.
    - Unchanged closed Deals reuse exactly one existing snapshot.
    - Changing the Owner of an already closed Deal requires a reason and an
      authenticated actor; it creates a new snapshot and an audit event.
    - Reopening, changing the closed outcome, or changing the close date is
      blocked until a dedicated audited correction workflow exists.
    """
    workspace = str(workspace_id or "").strip()
    deal_id = str(proposed_deal.get("Deal ID", "")).strip()
    if not workspace or not deal_id:
        return DealClosureResult(
            "blocked", issues=("Workspace ID and Deal ID are required for Deal closure.",)
        )

    if existing_deal is not None:
        existing_id = str(existing_deal.get("Deal ID", "")).strip()
        if existing_id.casefold() != deal_id.casefold():
            return DealClosureResult(
                "blocked", issues=("A Deal update must preserve its immutable Deal ID.",)
            )

    category, stage_issue = _stage_category(proposed_deal.get("Deal Stage"), stage_settings)
    if stage_issue:
        return DealClosureResult("blocked", issues=(stage_issue,))

    actual_close_value = proposed_deal.get("Actual Close Date")
    actual_close_date = _parse_date(actual_close_value)
    lost_reason = str(proposed_deal.get("Lost Reason", "") or "").strip()
    expected_close_date = _parse_date(proposed_deal.get("Expected Close Date"))

    if category == "open":
        if expected_close_date is None:
            return DealClosureResult(
                "blocked", issues=("An Open Deal requires a valid Expected Close Date.",)
            )
        if not is_blank(actual_close_value):
            return DealClosureResult(
                "blocked", issues=("An Open Deal must not have an Actual Close Date.",)
            )
        if lost_reason:
            return DealClosureResult(
                "blocked", issues=("An Open Deal must not have a Lost Reason.",)
            )
    elif category == "won":
        if actual_close_date is None:
            return DealClosureResult(
                "blocked", issues=("A Closed Won Deal requires a valid Actual Close Date.",)
            )
        if lost_reason:
            return DealClosureResult(
                "blocked", issues=("A Closed Won Deal must not have a Lost Reason.",)
            )
    elif category == "lost":
        if actual_close_date is None:
            return DealClosureResult(
                "blocked", issues=("A Closed Lost Deal requires a valid Actual Close Date.",)
            )
        if not lost_reason:
            return DealClosureResult(
                "blocked", issues=("A Closed Lost Deal requires a Lost Reason.",)
            )

    if existing_deal is not None:
        old_category, old_stage_issue = _stage_category(
            existing_deal.get("Deal Stage"), stage_settings
        )
        if old_stage_issue:
            return DealClosureResult("blocked", issues=(old_stage_issue,))
        if old_category in {"won", "lost"}:
            if category == "open":
                return DealClosureResult(
                    "blocked",
                    issues=("A closed Deal cannot be reopened without a dedicated audited correction workflow.",),
                )
            if category != old_category:
                return DealClosureResult(
                    "blocked",
                    issues=("Changing a Deal from Closed Won to Closed Lost or vice versa requires an audited outcome-correction workflow.",),
                )
            old_close_date = _parse_date(existing_deal.get("Actual Close Date"))
            if old_close_date != actual_close_date:
                return DealClosureResult(
                    "blocked",
                    issues=("Changing Actual Close Date after closure requires an audited date-correction workflow; the existing snapshot is unchanged.",),
                )
            matches = _matching_snapshots(
                closure_snapshots, workspace, deal_id, actual_close_date
            )
            if len(matches) != 1:
                return DealClosureResult(
                    "blocked",
                    issues=(
                        f"An already closed Deal requires exactly one existing attribution snapshot for {actual_close_date.isoformat()}; reconcile history before editing.",
                    ),
                )
            new_owner_value = proposed_deal.get("Deal Owner")
            if is_blank(new_owner_value):
                if matches[0].owner_id_at_close is None:
                    return DealClosureResult("reuse_snapshot", snapshot=matches[0])
                new_owner_id, owner_issue = None, "A closed Deal cannot clear its historical Owner; provide a valid Owner correction."
            else:
                new_owner_id, owner_issue = resolve_owner_id(
                    new_owner_value, owners, as_of=actual_close_date, require_active=False,
                )
            if owner_issue:
                return DealClosureResult("blocked", issues=(owner_issue,))
            if (
                new_owner_id is None and matches[0].owner_id_at_close is None
            ) or (
                new_owner_id is not None
                and matches[0].owner_id_at_close is not None
                and new_owner_id.casefold() == matches[0].owner_id_at_close.casefold()
            ):
                return DealClosureResult("reuse_snapshot", snapshot=matches[0])
            if not isinstance(corrected_at, date):
                return DealClosureResult(
                    "blocked", issues=("A valid correction date is required for a historical Owner correction.",)
                )
            correction = correct_closure_attribution(
                matches[0],
                corrected_owner=proposed_deal.get("Deal Owner"),
                reason=correction_reason,
                corrected_at=corrected_at,
                actor_id=actor_id,
                owners=owners,
                teams=teams,
                memberships=memberships,
            )
            if correction.issues or correction.snapshot is None or correction.audit_event is None:
                return DealClosureResult(
                    "blocked", issues=correction.issues or ("Owner correction did not produce both a snapshot and audit event.",)
                )
            return DealClosureResult(
                "correct_snapshot",
                snapshot=correction.snapshot,
                audit_event=correction.audit_event,
                warnings=correction.warnings,
            )

        if old_category == "open" and category == "open":
            return DealClosureResult("no_snapshot_required")

    if category == "open":
        return DealClosureResult("no_snapshot_required")

    attribution = build_closure_attribution_snapshot(
        workspace_id=workspace,
        deal_id=deal_id,
        deal_owner=proposed_deal.get("Deal Owner"),
        actual_close_date=actual_close_date,
        owners=owners,
        teams=teams,
        memberships=memberships,
    )
    if attribution.issues or attribution.snapshot is None:
        return DealClosureResult(
            "blocked", issues=attribution.issues or ("Closure attribution snapshot could not be prepared.",)
        )
    return DealClosureResult(
        "create_snapshot",
        snapshot=attribution.snapshot,
        warnings=attribution.warnings,
    )

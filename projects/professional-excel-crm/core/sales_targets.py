"""Pure Sales Target calculations using workspace-scoped closure attribution.

This service calculates Closed Won Deal Value (bookings), not cash collected
or accounting revenue. It does not persist targets or closure history and does
not perform currency conversion; callers must supply validated records and
the configured single reporting currency.
"""
from __future__ import annotations

import calendar
import re
from dataclasses import dataclass
from datetime import date
from decimal import Decimal, InvalidOperation
from typing import Any, Mapping, Sequence

from core.attribution import ClosureAttribution, matches_target_attribution
from core.calculations import _first, _normal
from core.validation import _parse_date, is_blank, _workflow_record_with_canonical_labels


@dataclass(frozen=True)
class SalesTargetCalculation:
    """Calculated Sales Target fields plus traceability and data-quality notes."""

    actual_won_sales: Decimal | None
    actual_won_deals: int | None
    sales_achievement: Decimal | None
    remaining_sales_target: Decimal | None
    remaining_deals_target: int | None
    target_status: str | None
    contributing_deal_ids: tuple[str, ...] = ()
    issues: tuple[str, ...] = ()
    warnings: tuple[str, ...] = ()


def _stage_category(deal: Mapping[str, Any], stage_settings: Any) -> tuple[str | None, str | None]:
    """Resolve only the configured outcome category; probabilities do not affect actuals."""
    wanted = _normal(deal.get("Deal Stage"))
    if not wanted or stage_settings is None:
        return None, "Deal Stage has no matching Settings stage."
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
        key = _first(row, ("Stage Key", "key"))
        label = _first(row, ("Stage Name", "Display Name", "label"))
        if wanted in {_normal(key), _normal(label)}:
            matches.append(row)
    if len(matches) != 1:
        if not matches:
            return None, f"Deal Stage {deal.get('Deal Stage')!r} is missing from Settings."
        return None, f"Deal Stage {deal.get('Deal Stage')!r} matches multiple Settings rows."
    category = _normal(matches[0].get("Stage Category"))
    if category not in {"open", "won", "lost"}:
        return None, "Configured Deal Stage must have an Open, Won or Lost category."
    return category, None


def _target_period(target: Mapping[str, Any], date_format: str | None):
    start = _parse_date(target.get("Period Start Date"), date_format)
    end = _parse_date(target.get("Period End Date"), date_format)
    if start is None or end is None:
        return None, None, "Period Start Date and Period End Date must be valid dates."
    if start > end:
        return None, None, "Period Start Date cannot be after Period End Date."
    # The caller canonicalizes stable keys/custom display labels before this helper.
    period_type = _normal(target.get("Period Type"))
    if period_type == "monthly":
        expected_start = date(start.year, start.month, 1)
        expected_end = date(start.year, start.month, calendar.monthrange(start.year, start.month)[1])
    elif period_type == "quarterly":
        quarter_start_month = ((start.month - 1) // 3) * 3 + 1
        expected_start = date(start.year, quarter_start_month, 1)
        end_month = quarter_start_month + 2
        expected_end = date(start.year, end_month, calendar.monthrange(start.year, end_month)[1])
    elif period_type == "annual":
        expected_start = date(start.year, 1, 1)
        expected_end = date(start.year, 12, 31)
    elif period_type == "custom":
        return start, end, None
    else:
        return None, None, "Period Type must be Monthly, Quarterly, Annual or Custom."
    if start != expected_start or end != expected_end:
        return None, None, f"{period_type.title()} target dates must match the full calendar period."
    return start, end, None


def _positive_decimal(value: Any, field: str) -> tuple[Decimal | None, str | None]:
    if isinstance(value, bool) or is_blank(value):
        return None, f"{field} must be greater than zero."
    try:
        number = Decimal(str(value).strip())
    except (InvalidOperation, ValueError, AttributeError):
        return None, f"{field} must be a valid number greater than zero."
    if not number.is_finite() or number <= 0:
        return None, f"{field} must be a finite number greater than zero."
    return number, None


def calculate_sales_target(
    target: Mapping[str, Any],
    deals: Sequence[Mapping[str, Any]],
    closure_snapshots: Sequence[ClosureAttribution],
    *,
    workspace_id: str,
    target_owner_id: str,
    stage_settings: Any,
    reporting_currency: str,
    today: date | None = None,
    date_format: str | None = None,
    target_scope_choices: Mapping[str, Any] | None = None,
    period_type_choices: Mapping[str, Any] | None = None,
) -> SalesTargetCalculation:
    """Calculate one individual/team target from eligible, uniquely identified Deals.

    target_owner_id must already be resolved from Settings to a permanent Owner
    ID or Team ID. Display names are never used as attribution keys. Snapshot
    history may contain prior closure events; the current Deal's Actual Close
    Date selects the matching closure event. Ambiguous matches fail closed.
    """
    issues: list[str] = []
    warnings: list[str] = []
    workspace = str(workspace_id or "").strip()
    owner_id = str(target_owner_id or "").strip()
    if not workspace:
        issues.append("Workspace ID is required.")
    if not owner_id:
        issues.append("Target Owner must resolve to a stable Owner ID or Team ID.")
    if not str(reporting_currency or "").strip():
        issues.append("The workbook reporting currency must be configured.")
    if is_blank(target.get("Target Name")):
        issues.append("Target Name is required.")

    normalized = _workflow_record_with_canonical_labels(
        {"Target Scope": target.get("Target Scope"), "Period Type": target.get("Period Type")},
        {"Target Scope": target_scope_choices, "Period Type": period_type_choices}
        if target_scope_choices is not None or period_type_choices is not None else None,
    )
    scope = _normal(normalized.get("Target Scope"))
    if scope not in {"individual", "team"}:
        issues.append("Target Scope must be Individual or Team.")

    start, end, period_issue = _target_period(
        {**target, "Period Type": normalized.get("Period Type")}, date_format
    )
    if period_issue:
        issues.append(period_issue)

    sales_target, sales_issue = _positive_decimal(target.get("Sales Target"), "Sales Target")
    if sales_issue:
        issues.append(sales_issue)

    raw_deal_target = target.get("Won Deals Target")
    won_deals_target: int | None = None
    if not is_blank(raw_deal_target):
        deal_target, deal_target_issue = _positive_decimal(raw_deal_target, "Won Deals Target")
        if deal_target_issue:
            issues.append(deal_target_issue)
        elif deal_target != deal_target.to_integral_value():
            issues.append("Won Deals Target must be a positive whole number.")
        else:
            won_deals_target = int(deal_target)

    if issues:
        return SalesTargetCalculation(None, None, None, None, None, None,
                                       issues=tuple(issues))

    current_day = today or date.today()
    deal_rows = [row for row in deals if isinstance(row, Mapping)]
    id_counts: dict[str, int] = {}
    for deal in deal_rows:
        row_workspace = str(deal.get("Workspace ID", "")).strip()
        if row_workspace and row_workspace.casefold() != workspace.casefold():
            continue
        deal_id = str(deal.get("Deal ID", "")).strip().upper()
        if deal_id:
            id_counts[deal_id] = id_counts.get(deal_id, 0) + 1

    snapshot_rows = [
        item for item in closure_snapshots
        if isinstance(item, ClosureAttribution)
        and item.workspace_id.casefold() == workspace.casefold()
    ]

    total = Decimal("0")
    contributing: list[str] = []
    seen_ids: set[str] = set()

    for deal in deal_rows:
        row_workspace = str(deal.get("Workspace ID", "")).strip()
        if row_workspace and row_workspace.casefold() != workspace.casefold():
            continue
        deal_id = str(deal.get("Deal ID", "")).strip().upper()
        if not deal_id:
            warnings.append("A Deal with a blank Deal ID was excluded from target actuals.")
            continue
        if not re.fullmatch(r"DEAL-\d{4,}", deal_id):
            warnings.append(f"{deal_id}: invalid Deal ID format; excluded from target actuals.")
            continue
        if id_counts.get(deal_id, 0) != 1:
            warnings.append(f"{deal_id}: duplicate Deal ID; all matching rows were excluded.")
            continue
        if deal_id in seen_ids:
            continue
        seen_ids.add(deal_id)

        category, stage_issue = _stage_category(deal, stage_settings)
        if stage_issue:
            warnings.append(f"{deal_id}: {stage_issue} Excluded from target actuals.")
            continue
        if category != "won":
            continue

        close_date = _parse_date(deal.get("Actual Close Date"), date_format)
        if close_date is None:
            warnings.append(f"{deal_id}: Closed Won Deal has a missing or invalid Actual Close Date; excluded.")
            continue
        if not start <= close_date <= end:
            continue

        raw_value = deal.get("Deal Value")
        if isinstance(raw_value, bool) or is_blank(raw_value):
            warnings.append(f"{deal_id}: Deal Value is missing or invalid; excluded.")
            continue
        try:
            value = Decimal(str(raw_value).strip())
        except (InvalidOperation, ValueError, AttributeError):
            warnings.append(f"{deal_id}: Deal Value is missing or invalid; excluded.")
            continue
        if not value.is_finite() or value < 0:
            warnings.append(f"{deal_id}: Deal Value must be finite and non-negative; excluded.")
            continue

        snapshots = [
            item for item in snapshot_rows
            if item.deal_id.casefold() == deal_id.casefold()
            and item.actual_close_date == close_date
        ]
        if len(snapshots) != 1:
            warnings.append(
                f"{deal_id}: expected exactly one closure-attribution snapshot for its current "
                "Actual Close Date; excluded until history is reconciled."
            )
            continue
        snapshot = snapshots[0]
        if not matches_target_attribution(
            snapshot, target_workspace_id=workspace,
            target_scope=scope, target_owner_id=owner_id,
        ):
            if not snapshot.owner_id_at_close:
                warnings.append(f"{deal_id}: Owner ID at closure is unresolved; excluded from individual and team actuals.")
            elif scope == "team" and not snapshot.team_id_at_close:
                warnings.append(f"{deal_id}: Team ID at closure is unresolved; excluded from team actuals.")
            continue

        total += value
        contributing.append(deal_id)

    actual_count = len(contributing)
    achievement = total / sales_target
    remaining_sales = max(Decimal("0"), sales_target - total)
    remaining_deals = (
        max(0, won_deals_target - actual_count) if won_deals_target is not None else None
    )
    goals_met = total >= sales_target and (
        won_deals_target is None or actual_count >= won_deals_target
    )

    if current_day < start:
        status = "Upcoming"
    elif goals_met:
        status = "Achieved"
    elif current_day <= end:
        status = "In Progress"
    else:
        status = "Missed"

    return SalesTargetCalculation(
        actual_won_sales=total,
        actual_won_deals=actual_count,
        sales_achievement=achievement,
        remaining_sales_target=remaining_sales,
        remaining_deals_target=remaining_deals,
        target_status=status,
        contributing_deal_ids=tuple(contributing),
        issues=(),
        warnings=tuple(warnings),
    )

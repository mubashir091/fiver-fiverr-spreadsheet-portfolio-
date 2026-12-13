"""Pure CRM calculations shared by future workbook and service adapters."""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from decimal import Decimal, InvalidOperation
from typing import Any, Mapping

from core.validation import _parse_date, _workflow_record_with_canonical_labels, is_blank


@dataclass(frozen=True)
class CalculationResult:
    """A calculated value, or None with actionable issues when it is unsafe."""
    value: Decimal | None
    issues: tuple[str, ...] = ()


def _normal(value: Any) -> str:
    return "" if is_blank(value) else str(value).strip().casefold()


def _first(row: Mapping[str, Any], names: tuple[str, ...]):
    for name in names:
        if name in row and not is_blank(row[name]):
            return row[name]
    return None


def _as_bool(value: Any) -> bool:
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, Decimal)):
        return value != 0
    return _normal(value) in {"yes", "true", "1", "on", "y"}


def _setting_flag(value: Any, settings: Any, *, key_names: tuple[str, ...],
                  label_names: tuple[str, ...], flag_names: tuple[str, ...]) -> bool:
    """Resolve a type inclusion flag by stable key or display label; fail closed."""
    wanted = _normal(value)
    if not wanted or settings is None:
        return False
    rows: list[Mapping[str, Any]] = []
    if isinstance(settings, Mapping):
        for key, item in settings.items():
            if isinstance(item, Mapping):
                row = dict(item)
                row.setdefault(key_names[0], key)
            else:
                row = {key_names[0]: key, label_names[0]: item}
            rows.append(row)
    else:
        rows = [row for row in settings if isinstance(row, Mapping)]
    matches = []
    for row in rows:
        key = _first(row, key_names)
        label = _first(row, label_names)
        if wanted in {_normal(key), _normal(label)}:
            matches.append(row)
    if len(matches) != 1:
        return False
    return _as_bool(_first(matches[0], flag_names))


def _canonical_status(value: Any, field: str, choices: Mapping[str, Any] | None) -> str:
    options = {field: choices} if choices is not None else None
    normalized = _workflow_record_with_canonical_labels({field: value}, options)
    return str(normalized.get(field, "")).strip()


def _linked(record: Mapping[str, Any], entity_id: Any, field: str) -> bool:
    target = _normal(entity_id)
    return bool(target) and _normal(record.get(field)) == target


def calculate_last_contact_date(
    entity_id: Any,
    activities: list[Mapping[str, Any]] | tuple[Mapping[str, Any], ...],
    *,
    activity_type_settings: Any,
    activity_status_choices: Mapping[str, Any] | None = None,
    date_format: str | None = None,
    today: date | None = None,
    entity_field: str = "Lead ID",
) -> date | None:
    """Latest completed, configured contact Activity date for one Lead/Customer."""
    if is_blank(entity_id):
        return None
    current_day = today or date.today()
    latest = None
    for activity in activities:
        if not _linked(activity, entity_id, entity_field):
            continue
        if _canonical_status(activity.get("Activity Status"), "Activity Status",
                             activity_status_choices) != "Completed":
            continue
        if not _setting_flag(
            activity.get("Activity Type"), activity_type_settings,
            key_names=("Activity Type Key", "key"),
            label_names=("Display Name", "Activity Type Name", "label"),
            flag_names=("Counts as Last Contact?", "counts_as_last_contact", "Counts as Last Contact"),
        ):
            continue
        activity_date = _parse_date(activity.get("Activity Date"), date_format)
        if activity_date is None or activity_date > current_day:
            continue
        if latest is None or activity_date > latest:
            latest = activity_date
    return latest


def calculate_next_follow_up_date(
    entity_id: Any,
    tasks: list[Mapping[str, Any]] | tuple[Mapping[str, Any], ...],
    *,
    task_type_settings: Any,
    task_status_choices: Mapping[str, Any] | None = None,
    date_format: str | None = None,
    entity_field: str = "Lead ID",
) -> date | None:
    """Earliest due date for a configured open Task; overdue tasks remain eligible."""
    if is_blank(entity_id):
        return None
    earliest = None
    for task in tasks:
        if not _linked(task, entity_id, entity_field):
            continue
        status = _canonical_status(task.get("Task Status"), "Task Status", task_status_choices)
        if status not in {"To Do", "In Progress", "Waiting"}:
            continue
        if not _setting_flag(
            task.get("Task Type"), task_type_settings,
            key_names=("Task Type Key", "key"),
            label_names=("Display Name", "Task Type Name", "label"),
            flag_names=("Include in Next Follow-up Date?", "include_in_next_follow_up_date",
                        "Include in Next Follow-up Date"),
        ):
            continue
        due_date = _parse_date(task.get("Due Date"), date_format)
        if due_date is not None and (earliest is None or due_date < earliest):
            earliest = due_date
    return earliest


def _resolve_stage(deal: Mapping[str, Any], stage_settings: Any):
    wanted = _normal(deal.get("Deal Stage"))
    if not wanted or stage_settings is None:
        return None, "Deal Stage has no matching Settings stage."
    rows: list[Mapping[str, Any]] = []
    if isinstance(stage_settings, Mapping):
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
        name = _first(row, ("Stage Name", "Display Name", "label"))
        if wanted in {_normal(key), _normal(name)}:
            matches.append(row)
    if len(matches) != 1:
        return None, ("Deal Stage is missing from Settings." if not matches
                      else "Deal Stage matches more than one Settings row.")
    row = matches[0]
    if "Active" in row and not _as_bool(row["Active"]) and _normal(row.get("Stage Category")) == "open":
        return None, "Deal Stage is inactive and cannot be used for an open forecast."
    category = _normal(row.get("Stage Category"))
    if category not in {"open", "won", "lost"}:
        return None, "Configured Deal Stage must have an Open, Won or Lost category."
    try:
        raw_probability = row.get("Probability")
        if isinstance(raw_probability, str) and raw_probability.strip().endswith("%"):
            probability = Decimal(raw_probability.strip()[:-1]) / Decimal("100")
        else:
            probability = Decimal(str(raw_probability).strip())
    except (InvalidOperation, ValueError, AttributeError):
        return None, "Configured stage probability is missing or invalid."
    if not probability.is_finite() or probability < 0 or probability > 1:
        return None, "Configured stage probability must be between 0% and 100%."
    expected = Decimal("1") if category == "won" else Decimal("0") if category == "lost" else None
    if expected is not None and probability != expected:
        return None, f"A {category.title()} stage must have a probability of {expected * 100}%."
    return (probability, category), None


def calculate_stage_probability(deal: Mapping[str, Any], stage_settings: Any) -> CalculationResult:
    """Look up the Deal's configured stage probability; never infer a default."""
    resolved, issue = _resolve_stage(deal, stage_settings)
    return CalculationResult(None, (issue,)) if issue else CalculationResult(resolved[0])


def calculate_weighted_forecast_value(
    deal: Mapping[str, Any], stage_settings: Any
) -> CalculationResult:
    """Deal Value × stage probability for Open deals only; closed deals return None."""
    resolved, issue = _resolve_stage(deal, stage_settings)
    if issue:
        return CalculationResult(None, (issue,))
    probability, category = resolved
    if category != "open":
        return CalculationResult(None)
    try:
        value = Decimal(str(deal.get("Deal Value")).strip())
    except (InvalidOperation, ValueError, AttributeError):
        return CalculationResult(None, ("Deal Value is missing or invalid; forecast excluded.",))
    if not value.is_finite() or value < 0:
        return CalculationResult(None, ("Deal Value must be a valid non-negative amount; forecast excluded.",))
    return CalculationResult(value * probability)


def calculate_lead_conversion_metrics(
    leads: list[Mapping[str, Any]] | tuple[Mapping[str, Any], ...],
    *,
    date_from: date | None = None,
    date_to: date | None = None,
    lead_owner: Any = None,
    lead_source: Any = None,
) -> dict[str, Any]:
    """Calculate overall and source-level lead conversion using ALL lead statuses.

    The cohort is selected by Date Added, Lead Owner and optionally Lead Source.
    Status is deliberately not a cohort filter: Converted / Total Leads must
    retain every status in the denominator. Qualified Lead Rate is reported
    separately. Missing/invalid Date Added values remain eligible only when no
    date boundary is requested.
    """
    if date_from is not None and date_to is not None and date_from > date_to:
        raise ValueError("date_from must be on or before date_to")

    owner_filter = _normal(lead_owner)
    source_filter = _normal(lead_source)
    cohort: list[Mapping[str, Any]] = []
    for lead in leads:
        if owner_filter and _normal(lead.get("Lead Owner")) != owner_filter:
            continue
        if source_filter and _normal(lead.get("Lead Source")) != source_filter:
            continue
        added = _parse_date(lead.get("Date Added"))
        if date_from is not None or date_to is not None:
            if added is None:
                continue
            if date_from is not None and added < date_from:
                continue
            if date_to is not None and added > date_to:
                continue
        cohort.append(lead)

    def summarize(rows: list[Mapping[str, Any]]) -> dict[str, Any]:
        total = len(rows)
        qualified = sum(_normal(row.get("Status")) == "qualified" for row in rows)
        converted = sum(_normal(row.get("Status")) == "converted" for row in rows)
        open_count = sum(_normal(row.get("Status")) not in {"converted", "lost"} for row in rows)
        denominator = Decimal(total)
        return {
            "total_leads": total,
            "open_leads": open_count,
            "qualified_leads": qualified,
            "converted_leads": converted,
            "conversion_rate": (Decimal(converted) / denominator if total else Decimal("0")),
            "qualified_lead_rate": (Decimal(qualified) / denominator if total else Decimal("0")),
        }

    overall = summarize(cohort)
    grouped: dict[str, list[Mapping[str, Any]]] = {}
    for lead in cohort:
        label = str(lead.get("Lead Source") or "Unspecified").strip() or "Unspecified"
        grouped.setdefault(label, []).append(lead)
    by_source = {label: summarize(grouped[label]) for label in sorted(grouped, key=str.casefold)}
    return {**overall, "by_source": by_source}

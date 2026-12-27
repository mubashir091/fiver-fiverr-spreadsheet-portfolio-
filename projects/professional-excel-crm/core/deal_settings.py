"""Settings-backed Deal preparation using shared CRM validation services.

This adapter is deliberately side-effect-free. It validates against a complete,
workspace-scoped context and calculates configured stage probability. It does
not allocate IDs, persist Deals, or write closure snapshots.
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from decimal import Decimal, InvalidOperation
from typing import Any, Mapping, Sequence

from core.settings import (
    _as_mapping,
    _active,
    _text,
    resolve_workspace_owner_id,
    validate_deal_stage_table,
    validate_option_table,
)
from core.validation import (
    ValidationIssue,
    _parse_date,
    is_blank,
    validate_choice,
    validate_record,
)


@dataclass(frozen=True)
class DealPreparationResult:
    """Validated Deal plus stable Settings resolutions and calculated values."""

    record: Mapping[str, Any]
    issues: tuple[ValidationIssue, ...] = ()
    warnings: tuple[ValidationIssue, ...] = ()
    stage_key: str | None = None
    stage_category: str | None = None
    stage_probability: Decimal | None = None
    weighted_forecast_value: Decimal | None = None
    owner_id: str | None = None

    @property
    def is_valid(self) -> bool:
        return not self.issues

    @property
    def requires_warning_review(self) -> bool:
        return bool(self.warnings)


def _setting_rows(rows: Sequence[Any], *, label: str) -> tuple[list[dict[str, Any]], tuple[ValidationIssue, ...]]:
    result: list[dict[str, Any]] = []
    issues: list[ValidationIssue] = []
    for index, item in enumerate(rows, start=1):
        if not isinstance(item, Mapping) and not hasattr(item, "__dataclass_fields__"):
            issues.append(ValidationIssue(label, "invalid_settings_row", f"{label} row {index} must be a Settings mapping or supported Settings object."))
            continue
        try:
            result.append(_as_mapping(item))
        except (TypeError, ValueError) as exc:
            issues.append(ValidationIssue(label, "invalid_settings_row", f"{label} row {index}: {exc}"))
    return result, tuple(issues)


def _option_key(row: Mapping[str, Any]) -> str:
    return _text(row.get("Stage Key", row.get("Option Key", row.get("key"))))


def _option_label(row: Mapping[str, Any]) -> str:
    return _text(row.get("Stage Name", row.get("Display Label", row.get("label"))))


def _active_stage_rows(stages: Sequence[Any]) -> tuple[list[dict[str, Any]], tuple[ValidationIssue, ...]]:
    rows, conversion_issues = _setting_rows(stages, label="Deal Stages")
    if conversion_issues:
        return [], conversion_issues
    config_issues = validate_deal_stage_table(rows)
    if config_issues:
        return [], tuple(ValidationIssue("Deal Stage Settings", "invalid_stage_configuration", issue) for issue in config_issues)
    active_rows = [row for row in rows if _active(row.get("Active", row.get("active"))) is True]
    return active_rows, ()


def _find_stage(value: Any, stages: Sequence[Mapping[str, Any]]) -> tuple[Mapping[str, Any] | None, str | None]:
    wanted = _text(value).casefold()
    matches = [
        row for row in stages
        if wanted and wanted in {_option_key(row).casefold(), _option_label(row).casefold()}
    ]
    if len(matches) != 1:
        if not matches:
            return None, "Deal Stage must match one active Stage Key or Stage Name in Settings."
        return None, "Deal Stage matches multiple active Settings rows; stage labels and keys must be unique."
    return matches[0], None


def _workspace_context(
    context: Mapping[str, Any] | None,
    *,
    workspace_id: Any,
    context_workspace_id: Any,
) -> tuple[dict[str, Any] | None, tuple[ValidationIssue, ...]]:
    workspace = _text(workspace_id)
    scoped_workspace = _text(context_workspace_id)
    if not workspace:
        return None, (ValidationIssue("Workspace ID", "required", "Workspace ID is required for Deal validation."),)
    if not scoped_workspace or scoped_workspace.casefold() != workspace.casefold():
        return None, (ValidationIssue("Record Context", "workspace_mismatch", "Record context must be explicitly loaded for the same Workspace ID as the Deal."),)
    if not isinstance(context, Mapping):
        return None, (ValidationIssue("Record Context", "missing_context", "Workspace-scoped Lead, Customer and Deal snapshots are required."),)
    source = context.get("records", context)
    if not isinstance(source, Mapping):
        return None, (ValidationIssue("Record Context", "invalid_context", "Record context must contain a records mapping."),)
    required = {"leads", "customers", "deals"}
    missing = sorted(required - set(source))
    if missing:
        return None, (ValidationIssue("Record Context", "incomplete_context", "Missing workspace-scoped record snapshots: " + ", ".join(missing) + "."),)
    normalized = dict(context)
    normalized["records"] = {key: source[key] for key in source}
    # Optional row-level workspace metadata is checked when supplied. The
    # context_workspace_id is the service's attestation for rows without it.
    for entity in required:
        rows = normalized["records"][entity]
        iterable = rows.values() if isinstance(rows, Mapping) else rows
        for index, row in enumerate(iterable, start=1):
            if not isinstance(row, Mapping):
                return None, (ValidationIssue("Record Context", "invalid_record_snapshot", f"{entity} row {index} must be a mapping."),)
            row_workspace = _text(row.get("Workspace ID"))
            if row_workspace and row_workspace.casefold() != workspace.casefold():
                return None, (ValidationIssue("Record Context", "cross_workspace_record", f"{entity} row {index} belongs to a different Workspace ID."),)
    return normalized, ()


def prepare_deal_with_settings(
    record: Mapping[str, Any],
    *,
    workspace_id: Any,
    context_workspace_id: Any,
    context: Mapping[str, Any] | None,
    stages: Sequence[Any],
    owners: Sequence[Any] = (),
    lost_reasons: Sequence[Any] = (),
    today: date | None = None,
    date_format: str | None = None,
    operation: str = "create",
) -> DealPreparationResult:
    """Validate a Deal against live Settings snapshots and shared record rules.

    Stage settings are supplied as rows from tblDealStages; Owners as rows from
    the workspace-scoped tblOwners source; Lost Reasons as rows from
    tblDealLostReasons. The caller must obtain all rows from the same workspace.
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

    active_stages, stage_config_issues = _active_stage_rows(stages)
    issues.extend(stage_config_issues)
    selected_stage = None
    stage_key = stage_category = None
    probability = None
    if not stage_config_issues and not is_blank(prepared.get("Deal Stage")):
        selected_stage, stage_issue = _find_stage(prepared.get("Deal Stage"), active_stages)
        if stage_issue:
            issues.append(ValidationIssue("Deal Stage", "inactive_or_unknown_stage", stage_issue))
        else:
            stage_key = _option_key(selected_stage)
            stage_category = _text(selected_stage.get("Stage Category")).casefold()
            try:
                probability = Decimal(str(selected_stage.get("Probability")).strip())
            except (InvalidOperation, ValueError, AttributeError):
                issues.append(ValidationIssue("Stage Probability", "invalid_stage_probability", "The selected Deal Stage has no valid configured Probability."))
            if probability is not None and not probability.is_finite():
                issues.append(ValidationIssue("Stage Probability", "invalid_stage_probability", "The selected Deal Stage has no finite configured Probability."))
            if selected_stage is not None:
                # Store the configured display label for validation and UI use.
                prepared["Deal Stage"] = _option_label(selected_stage)

    owner_rows, owner_issues = _setting_rows(owners, label="Owners")
    issues.extend(owner_issues)
    owner_id = None
    if not is_blank(prepared.get("Deal Owner")):
        effective_date = _parse_date(prepared.get("Date Created"), date_format) or today or date.today()
        owner_id, owner_issue = resolve_workspace_owner_id(
            workspace_id, prepared.get("Deal Owner"), owner_rows,
            as_of=effective_date, require_active=True,
        )
        if owner_issue:
            issues.append(ValidationIssue("Deal Owner", "owner_not_resolved", owner_issue))

    lost_rows, lost_issues = _setting_rows(lost_reasons, label="Deal Lost Reasons")
    issues.extend(lost_issues)
    if not lost_issues:
        issues.extend(
            ValidationIssue("Lost Reason Settings", "invalid_lost_reason_configuration", issue)
            for issue in validate_option_table(lost_rows, group_name="Deal Lost Reasons")
        )
    active_lost_reasons = {
        _text(row.get("Option Key", row.get("key"))): _text(row.get("Display Label", row.get("label")))
        for row in lost_rows
        if _active(row.get("Active", row.get("active"))) is True
        and _text(row.get("Option Key", row.get("key")))
        and _text(row.get("Display Label", row.get("label")))
    }
    if _text(prepared.get("Deal Stage")) and selected_stage is not None and _text(selected_stage.get("Stage Category")).casefold() == "lost" and not active_lost_reasons:
        issues.append(ValidationIssue("Lost Reason Settings", "missing_lost_reason_settings", "Closed Lost Deals require at least one active Lost Reason in Settings."))
    elif not is_blank(prepared.get("Lost Reason")):
        if not active_lost_reasons:
            issues.append(ValidationIssue("Lost Reason Settings", "missing_lost_reason_settings", "Lost Reason must be checked against active Settings options; no active options were supplied."))
        else:
            issues.extend(validate_choice(prepared.get("Lost Reason"), "Lost Reason", active_lost_reasons))

    if scoped_context is not None and not stage_config_issues:
        stage_choices = {
            _option_key(row): _option_label(row)
            for row in active_stages
        }
        existing_deal_rows = scoped_context["records"]["deals"]
        if isinstance(existing_deal_rows, Mapping):
            existing_deal_rows = list(existing_deal_rows.values())
        current_deal_exists = any(
            isinstance(row, Mapping)
            and str(row.get("Deal ID", "")).strip().casefold() == str(prepared.get("Deal ID", "")).strip().casefold()
            for row in existing_deal_rows
        )
        if operation == "update" and not current_deal_exists:
            issues.append(ValidationIssue("Deal ID", "record_not_found", "The Deal to update does not exist in this Workspace."))
        shared_issues = validate_record(
            "deals",
            prepared,
            choices={"Deal Stage": stage_choices},
            context=scoped_context,
            multi_user=True,
            date_format=date_format,
            today=today,
            allow_existing_id=(operation == "update" and current_deal_exists),
        )
        for issue in shared_issues:
            (warnings if issue.severity == "warning" else issues).append(issue)

    weighted = None
    if probability is not None and probability.is_finite() and not is_blank(prepared.get("Deal Value")):
        try:
            value = Decimal(str(prepared.get("Deal Value")).strip())
            if value.is_finite() and value >= 0 and Decimal("0") <= probability <= Decimal("1"):
                weighted = value * probability
        except (InvalidOperation, ValueError, AttributeError):
            pass

    return DealPreparationResult(
        record=prepared,
        issues=tuple(issues),
        warnings=tuple(warnings),
        stage_key=stage_key,
        stage_category=stage_category,
        stage_probability=probability,
        weighted_forecast_value=weighted,
        owner_id=owner_id,
    )

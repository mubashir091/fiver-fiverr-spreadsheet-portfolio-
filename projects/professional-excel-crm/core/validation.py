"""Reusable, side-effect-free validation helpers for CRM records."""

import re
from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from typing import Any, Callable


@dataclass(frozen=True)
class ValidationIssue:
    field: str
    code: str
    message: str
    severity: str = "error"


def is_blank(value: Any) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


def validate_required_fields(record: Mapping[str, Any], required_fields: Iterable[str]) -> list[ValidationIssue]:
    issues = []
    for field in required_fields:
        if is_blank(record.get(field)):
            issues.append(ValidationIssue(field, "required", f"{field} is required."))
    return issues


def validate_non_negative_number(
    value: Any, field: str, *, allow_blank: bool = True, must_be_integer: bool = False
) -> list[ValidationIssue]:
    if is_blank(value):
        return [] if allow_blank else [ValidationIssue(field, "required", f"{field} is required.")]
    if isinstance(value, bool):
        return [ValidationIssue(field, "invalid_number", f"{field} must be a number.")]
    try:
        number = Decimal(str(value).strip())
    except (InvalidOperation, ValueError, AttributeError):
        return [ValidationIssue(field, "invalid_number", f"{field} must be a number.")]
    if not number.is_finite():
        return [ValidationIssue(field, "invalid_number", f"{field} must be a finite number.")]
    if number < 0:
        return [ValidationIssue(field, "negative_number", f"{field} cannot be negative.")]
    if must_be_integer and number != number.to_integral_value():
        return [ValidationIssue(field, "not_integer", f"{field} must be a whole number.")]
    return []


def validate_choice(
    value: Any, field: str, choices: Iterable[str] | Mapping[str, str], *, allow_blank: bool = False
) -> list[ValidationIssue]:
    if is_blank(value):
        return [] if allow_blank else [ValidationIssue(field, "required", f"{field} is required.")]
    if isinstance(choices, Mapping):
        labels = tuple(str(label) for label in choices.values())
        accepted = {str(key).strip().casefold() for key in choices}
        accepted.update(label.strip().casefold() for label in labels)
        display = labels
    elif isinstance(choices, (list, tuple)) and choices and all(isinstance(item, Mapping) for item in choices):
        pairs = {
            str(item.get("key", "")).strip().casefold(): str(item.get("label", ""))
            for item in choices if item.get("key") and item.get("label")
        }
        display = tuple(pairs.values())
        accepted = set(pairs)
        accepted.update(label.strip().casefold() for label in display)
    else:
        display = tuple(str(item) for item in choices)
        accepted = {item.strip().casefold() for item in display}
    if str(value).strip().casefold() not in accepted:
        return [ValidationIssue(field, "invalid_choice", f"{field} must be one of: {', '.join(display)}.")]
    return []


def normalize_email(value: Any) -> str:
    """Normalize email for duplicate checks; blank values remain blank."""

    return value.strip().casefold() if isinstance(value, str) else ""


def validate_email_format(value: Any, field: str = "Email") -> list[ValidationIssue]:
    if is_blank(value):
        return []
    if not isinstance(value, str) or not re.fullmatch(r"[^\s@]+@[^\s@]+\.[^\s@]+", value.strip()):
        return [ValidationIssue(field, "invalid_email", f"{field} does not look like a valid email address.", "warning")]
    return []


def normalize_phone(value: Any) -> str:
    """Remove display separators while retaining an optional leading plus sign."""

    if not isinstance(value, str):
        return ""
    raw = value.strip()
    if not raw:
        return ""
    digits = "".join(character for character in raw if character.isdigit())
    return ("+" if raw.startswith("+") else "") + digits


def find_duplicate_values(
    values: Iterable[Any], normalizer: Callable[[Any], str] = lambda value: str(value).strip().casefold()
) -> set[str]:
    """Return normalized duplicate values, ignoring blanks."""

    seen: set[str] = set()
    duplicates: set[str] = set()
    for value in values:
        normalized = normalizer(value)
        if not normalized:
            continue
        if normalized in seen:
            duplicates.add(normalized)
        else:
            seen.add(normalized)
    return duplicates

# Stable option keys are the identity; display labels may be customized in Settings.
# Pass configurable options as {"stable_key": "Client-facing label"}. Legacy string
# lists remain accepted for simple dropdowns, but must not be used to rename workflow states.
WORKFLOW_OPTION_LABELS = {
    "Status": {"new": "New", "contacted": "Contacted", "qualified": "Qualified",
               "unqualified": "Unqualified", "converted": "Converted", "lost": "Lost"},
    "Customer Type": {"individual": "Individual", "business": "Business"},
    "Customer Status": {"active": "Active", "inactive": "Inactive", "on_hold": "On Hold"},
    "Deal Stage": {"discovery": "Discovery", "qualified": "Qualified", "proposal": "Proposal",
                    "negotiation": "Negotiation", "closed_won": "Closed Won", "closed_lost": "Closed Lost"},
    "Activity Status": {"completed": "Completed", "planned": "Planned", "cancelled": "Cancelled"},
    "Task Status": {"to_do": "To Do", "in_progress": "In Progress", "waiting": "Waiting",
                     "completed": "Completed", "cancelled": "Cancelled"},
    "Target Scope": {"individual": "Individual", "team": "Team"},
    "Period Type": {"monthly": "Monthly", "quarterly": "Quarterly", "annual": "Annual", "custom": "Custom"},
}


def _workflow_record_with_canonical_labels(record: Mapping[str, Any], choices):
    """Translate stable keys or configured labels to canonical workflow labels."""
    normalized = dict(record)
    configured = choices or {}
    for field, defaults in WORKFLOW_OPTION_LABELS.items():
        raw = record.get(field)
        if is_blank(raw):
            continue
        option_map = configured.get(field, defaults) if isinstance(configured, Mapping) else defaults
        if isinstance(option_map, Mapping):
            pairs = {str(key).strip().casefold(): str(label) for key, label in option_map.items()}
        elif isinstance(option_map, (list, tuple)) and option_map and all(isinstance(item, Mapping) for item in option_map):
            pairs = {
                str(item.get("key", "")).strip().casefold(): str(item.get("label", ""))
                for item in option_map if item.get("key") and item.get("label")
            }
        else:
            # Legacy label lists can still validate, but workflow labels retain
            # their canonical meaning only when they match a known default.
            pairs = {key: label for key, label in defaults.items()}
        raw_key = str(raw).strip().casefold()
        matched_key = next((key for key, label in pairs.items()
                            if raw_key == key or raw_key == label.strip().casefold()), None)
        if matched_key is not None and matched_key in defaults:
            normalized[field] = defaults[matched_key]
    return normalized


# Stable workflow choices. Client-configurable lists are supplied by Settings.
DEFAULT_WORKFLOW_CHOICES = {
    "Status": ("New", "Contacted", "Qualified", "Unqualified", "Converted", "Lost"),
    "Customer Type": ("Individual", "Business"),
    "Customer Status": ("Active", "Inactive", "On Hold"),
    "Deal Stage": ("Discovery", "Qualified", "Proposal", "Negotiation", "Closed Won", "Closed Lost"),
    "Activity Status": ("Completed", "Planned", "Cancelled"),
    "Task Status": ("To Do", "In Progress", "Waiting", "Completed", "Cancelled"),
    "Target Scope": ("Individual", "Team"),
    "Period Type": ("Monthly", "Quarterly", "Annual", "Custom"),
}

_DATE_FIELDS = {
    "leads": ("Date Added", "Conversion Date", "Last Contact Date", "Next Follow-up Date", "Last Updated Date"),
    "customers": ("Date Added", "Customer Since", "Last Contact Date", "Next Follow-up Date", "Last Updated Date"),
    "deals": ("Date Created", "Expected Close Date", "Actual Close Date", "Last Updated Date"),
    "activities": ("Activity Date", "Created Date", "Last Updated Date"),
    "tasks": ("Created Date", "Due Date", "Last Completed Date", "Reminder Date", "Last Updated Date"),
    "sales_targets": ("Period Start Date", "Period End Date", "Last Updated Date"),
}


def _parse_date(value: Any, date_format: str | None = None):
    from datetime import date, datetime
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if not isinstance(value, str) or not value.strip():
        return None
    try:
        return date.fromisoformat(value.strip())
    except ValueError:
        if date_format:
            try:
                return datetime.strptime(value.strip(), date_format).date()
            except ValueError:
                return None
        return None


def _parse_time(value: Any) -> bool:
    from datetime import datetime, time
    if isinstance(value, (datetime, time)):
        return True
    if not isinstance(value, str) or not value.strip():
        return False
    return any(_valid_time_pattern(value.strip(), fmt) for fmt in ("%H:%M", "%H:%M:%S"))


def _valid_time_pattern(value: str, pattern: str) -> bool:
    from datetime import datetime
    try:
        datetime.strptime(value, pattern)
        return True
    except ValueError:
        return False


def _records(context: Mapping[str, Any] | None, entity_key: str):
    if not context:
        return None
    source = context.get("records", context)
    if not isinstance(source, Mapping) or entity_key not in source:
        return None
    rows = source[entity_key]
    return list(rows.values()) if isinstance(rows, Mapping) else list(rows or ())


def _find_record(context: Mapping[str, Any] | None, entity_key: str, record_id: Any):
    if is_blank(record_id):
        return None
    from schema import get_entity_definition
    rows = _records(context, entity_key)
    if rows is None:
        return None
    header = get_entity_definition(entity_key).id_header
    wanted = str(record_id).strip().casefold()
    return next((row for row in rows if str(row.get(header, "")).strip().casefold() == wanted), None)


def _add_issue(issues: list[ValidationIssue], issue: ValidationIssue):
    if not any(x.field == issue.field and x.code == issue.code for x in issues):
        issues.append(issue)


def _rule_active(rule, record: Mapping[str, Any]) -> bool:
    value = record.get(rule.when_field)
    if is_blank(value):
        return False
    normalized = str(value).strip().casefold()
    if rule.when_values and normalized not in {x.casefold() for x in rule.when_values}:
        return False
    if rule.when_not_values and normalized in {x.casefold() for x in rule.when_not_values}:
        return False
    return not rule.when_present or not is_blank(value)


def _validate_relationships(entity_key: str, record: Mapping[str, Any],
                            context: Mapping[str, Any],
                            choices: Mapping[str, Any] | None = None) -> list[ValidationIssue]:
    issues = []
    related_fields = ("Lead ID", "Customer ID", "Deal ID")

    def normalized_id(value):
        return "" if is_blank(value) else str(value).strip().casefold()

    def compare_shared_links(left, right, *, field_prefix, require_shared=False):
        """Flag every conflicting shared CRM link; optionally require one exact shared link."""
        left_links = {field: normalized_id(left.get(field)) for field in related_fields
                      if not is_blank(left.get(field))}
        right_links = {field: normalized_id(right.get(field)) for field in related_fields
                       if not is_blank(right.get(field))}
        for field in set(left_links) & set(right_links):
            if left_links[field] != right_links[field]:
                _add_issue(issues, ValidationIssue(field, "inconsistent_relationship",
                    f"{field} conflicts with the linked {field_prefix}."))
        if require_shared and right_links and not any(
                field in left_links and left_links[field] == value
                for field, value in right_links.items()):
            _add_issue(issues, ValidationIssue("Task ID" if field_prefix == "Task" else field_prefix, "inconsistent_relationship",
                f"The record must share at least one matching Lead, Customer or Deal link with its linked {field_prefix}."))

    links = {
        "leads": (("Customer ID", "customers"),),
        "customers": (("Origin Lead ID", "leads"),),
        "deals": (("Lead ID", "leads"), ("Customer ID", "customers")),
        "activities": (("Lead ID", "leads"), ("Customer ID", "customers"),
                       ("Deal ID", "deals"), ("Task ID", "tasks")),
        "tasks": (("Lead ID", "leads"), ("Customer ID", "customers"),
                  ("Deal ID", "deals"), ("Completion Activity ID", "activities")),
    }
    for field, target in links.get(entity_key, ()):
        value = record.get(field)
        if not is_blank(value) and _records(context, target) is not None and _find_record(context, target, value) is None:
            _add_issue(issues, ValidationIssue(field, "invalid_relationship",
                f"{field} does not match an existing {target.replace('_', ' ')} record."))

    if entity_key == "activities" and not is_blank(record.get("Task ID")):
        task = _find_record(context, "tasks", record.get("Task ID"))
        if task:
            compare_shared_links(record, task, field_prefix="Task", require_shared=True)

    if entity_key == "tasks":
        task_id = normalized_id(record.get("Task ID"))
        for activity in (_records(context, "activities") or []):
            if normalized_id(activity.get("Task ID")) == task_id and task_id:
                compare_shared_links(activity, record, field_prefix="Task", require_shared=True)

        if not is_blank(record.get("Completion Activity ID")):
            activity = _find_record(context, "activities", record.get("Completion Activity ID"))
            if activity:
                normalized_activity = _workflow_record_with_canonical_labels(activity, choices or {})
                if str(normalized_activity.get("Activity Status", "")).strip() != "Completed":
                    _add_issue(issues, ValidationIssue("Completion Activity ID", "activity_not_completed",
                        "Completion Activity ID must point to a Completed Activity."))
                if normalized_id(activity.get("Task ID")) != task_id:
                    _add_issue(issues, ValidationIssue("Completion Activity ID", "activity_task_mismatch",
                        "The completion Activity must link back to this Task through its Task ID."))
                compare_shared_links(activity, record, field_prefix="Task", require_shared=True)

    if entity_key == "customers" and not is_blank(record.get("Origin Lead ID")):
        lead = _find_record(context, "leads", record.get("Origin Lead ID"))
        if lead and str(lead.get("Customer ID", "")).strip().casefold() != str(record.get("Customer ID", "")).strip().casefold():
            _add_issue(issues, ValidationIssue("Origin Lead ID", "inconsistent_relationship",
                "The Origin Lead must link back to this Customer through its Customer ID."))

    if entity_key in ("activities", "tasks"):
        deal = _find_record(context, "deals", record.get("Deal ID"))
        if deal:
            for field in ("Lead ID", "Customer ID"):
                if not is_blank(record.get(field)) and not is_blank(deal.get(field)):
                    if str(record.get(field)).strip().casefold() != str(deal.get(field)).strip().casefold():
                        _add_issue(issues, ValidationIssue(field, "inconsistent_relationship",
                            f"The {entity_key[:-1].title()} {field} conflicts with its linked Deal."))
    if entity_key in ("activities", "tasks") and not is_blank(record.get("Lead ID")) and not is_blank(record.get("Customer ID")):
        lead = _find_record(context, "leads", record.get("Lead ID"))
        if lead and not is_blank(lead.get("Customer ID")):
            if normalized_id(lead.get("Customer ID")) != normalized_id(record.get("Customer ID")):
                _add_issue(issues, ValidationIssue("Customer ID", "inconsistent_relationship",
                    "The linked record Customer ID conflicts with the Customer linked to its Lead."))

    if entity_key == "deals" and not is_blank(record.get("Lead ID")) and not is_blank(record.get("Customer ID")):
        lead = _find_record(context, "leads", record.get("Lead ID"))
        if lead and not is_blank(lead.get("Customer ID")):
            if str(lead.get("Customer ID")).strip().casefold() != str(record.get("Customer ID")).strip().casefold():
                _add_issue(issues, ValidationIssue("Customer ID", "inconsistent_relationship",
                    "The Deal Customer ID conflicts with the Customer linked to its Lead."))
    return issues


def _validate_duplicates(entity_key: str, record: Mapping[str, Any],
                          context: Mapping[str, Any] | None) -> list[ValidationIssue]:
    rows = _records(context, entity_key)
    if rows is None:
        return []
    from schema import get_entity_definition
    id_field = get_entity_definition(entity_key).id_header
    current_id = str(record.get(id_field, "")).strip().casefold()
    issues = []
    for field, normalizer in (("Email", normalize_email), ("Phone", normalize_phone)):
        value = normalizer(record.get(field))
        if value:
            for other in rows:
                if str(other.get(id_field, "")).strip().casefold() == current_id:
                    continue
                if normalizer(other.get(field)) == value:
                    _add_issue(issues, ValidationIssue(field, "possible_duplicate",
                        f"{field} matches existing record {other.get(id_field, '(ID unavailable)')}.", "warning"))
                    break
    if entity_key == "sales_targets":
        # Target Owner is a display label in the worksheet. Duplicate detection
        # must use resolved permanent identity supplied by the controlled layer.
        resolved_owner_id = context.get("resolved_target_owner_id") if isinstance(context, Mapping) else None
        owner_ids = context.get("target_owner_ids", {}) if isinstance(context, Mapping) else {}
        if isinstance(resolved_owner_id, str) and resolved_owner_id.strip() and isinstance(owner_ids, Mapping):
            from datetime import date
            current_scope = str(record.get("Target Scope", "")).strip().casefold()
            current_start = _parse_date(record.get("Period Start Date"))
            current_end = _parse_date(record.get("Period End Date"))
            if current_scope and current_start and current_end:
                for other in rows:
                    other_id = str(other.get(id_field, "")).strip()
                    if not other_id or other_id.casefold() == current_id:
                        continue
                    other_owner_id = owner_ids.get(other_id) or owner_ids.get(other_id.upper())
                    if not isinstance(other_owner_id, str) or other_owner_id.strip().casefold() != resolved_owner_id.strip().casefold():
                        continue
                    if str(other.get("Target Scope", "")).strip().casefold() != current_scope:
                        continue
                    other_start = _parse_date(other.get("Period Start Date"))
                    other_end = _parse_date(other.get("Period End Date"))
                    if other_start == current_start and other_end == current_end:
                        _add_issue(issues, ValidationIssue(
                            "Target Owner", "possible_duplicate_target",
                            f"This target may duplicate {other_id} for the same stable owner/team, scope and period. Review before saving.",
                            "warning",
                        ))
                        break
    if entity_key == "activities":
        activity_date = str(record.get("Activity Date", "")).strip()
        activity_type = str(record.get("Activity Type", "")).strip().casefold()
        subject = " ".join(str(record.get("Subject", "")).split()).casefold()
        related_fields = ("Lead ID", "Customer ID", "Deal ID")
        if activity_date and activity_type and subject and any(not is_blank(record.get(field)) for field in related_fields):
            for other in rows:
                if str(other.get(id_field, "")).strip().casefold() == current_id:
                    continue
                same_related_record = any(
                    not is_blank(record.get(field))
                    and str(record.get(field)).strip().casefold() == str(other.get(field, "")).strip().casefold()
                    for field in related_fields
                )
                other_subject = " ".join(str(other.get("Subject", "")).split()).casefold()
                if (same_related_record
                        and activity_date == str(other.get("Activity Date", "")).strip()
                        and activity_type == str(other.get("Activity Type", "")).strip().casefold()
                        and subject == other_subject):
                    _add_issue(issues, ValidationIssue("Subject", "possible_duplicate_activity",
                        f"Activity may match existing record {other.get(id_field, '(ID unavailable)')}; review before saving.", "warning"))
                    break
    if entity_key in ("leads", "customers"):
        name = " ".join(str(record.get(f, "")).strip().casefold()
                        for f in ("First Name", "Last Name") if not is_blank(record.get(f)))
        company = str(record.get("Company", "")).strip().casefold()
        if company:
            for other in rows:
                if str(other.get(id_field, "")).strip().casefold() == current_id:
                    continue
                if str(other.get("Company", "")).strip().casefold() != company:
                    continue
                other_name = " ".join(str(other.get(f, "")).strip().casefold()
                                      for f in ("First Name", "Last Name") if not is_blank(other.get(f)))
                if (name and name == other_name) or (not name and not other_name):
                    _add_issue(issues, ValidationIssue("Company", "possible_duplicate",
                        f"Name/company may match existing record {other.get(id_field, '(ID unavailable)')}.", "warning"))
                    break
    return issues


def validate_record(
    entity_key: str,
    record: Mapping[str, Any],
    *,
    choices: Mapping[str, Iterable[str]] | None = None,
    context: Mapping[str, Any] | None = None,
    multi_user: bool = False,
    date_format: str | None = None,
    today=None,
    allow_existing_id: bool = False,
) -> list[ValidationIssue]:
    """Run shared schema, field, duplicate and optional relationship validation.

    Context uses a records mapping keyed by entity name. Dropdown values come
    from Settings through choices; omitted configurable lists are not guessed.
    """
    from datetime import date
    from schema import get_entity_definition

    definition = get_entity_definition(entity_key)
    issues = validate_required_fields(record, definition.required_fields)
    workflow_record = _workflow_record_with_canonical_labels(record, choices)
    record_id = record.get(definition.id_header)
    if not is_blank(record_id):
        import re
        if not re.fullmatch(re.escape(definition.id_prefix) + r"-\d{4,}", str(record_id).strip(), re.IGNORECASE):
            _add_issue(issues, ValidationIssue(definition.id_header, "invalid_id",
                f"{definition.id_header} must use the {definition.id_prefix}-0001 format."))
        if context:
            current = str(record_id).strip().casefold()
            existing = _records(context, entity_key) or []
            same_id_rows = [row for row in existing
                            if str(row.get(definition.id_header, "")).strip().casefold() == current]
            if same_id_rows and not allow_existing_id:
                _add_issue(issues, ValidationIssue(definition.id_header, "duplicate_id",
                    f"{definition.id_header} {record_id} already exists."))
            registry = context.get("issued_ids", {})
            issued = registry.get(entity_key, ()) if isinstance(registry, Mapping) else ()
            issued_values = {str(value).strip().casefold() for value in issued}
            if current in issued_values and not (allow_existing_id and same_id_rows):
                _add_issue(issues, ValidationIssue(definition.id_header, "already_issued_id",
                    f"{definition.id_header} {record_id} has already been issued and cannot be reused."))
    if multi_user:
        issues.extend(validate_required_fields(record, definition.multi_user_required_fields))

    for group in definition.at_least_one_groups:
        if all(is_blank(record.get(f)) for f in group):
            _add_issue(issues, ValidationIssue(group[0], "at_least_one_required",
                f"At least one of these fields is required: {', '.join(group)}."))

    for rule in definition.conditional_requirements:
        if not _rule_active(rule, workflow_record):
            continue
        issues.extend(validate_required_fields(record, rule.required_fields))
        if rule.at_least_one_fields and all(is_blank(record.get(f)) for f in rule.at_least_one_fields):
            _add_issue(issues, ValidationIssue(rule.at_least_one_fields[0], "at_least_one_required",
                f"At least one of these fields is required: {', '.join(rule.at_least_one_fields)}."))
        for field in rule.forbidden_fields:
            if not is_blank(record.get(field)):
                _add_issue(issues, ValidationIssue(field, "field_not_allowed",
                    f"{field} must be blank for {rule.when_field} = {record.get(rule.when_field)}."))

    workflow_choices = dict(DEFAULT_WORKFLOW_CHOICES)
    if choices:
        workflow_choices.update(choices)
    required = set(definition.required_fields)
    for field, allowed in workflow_choices.items():
        if field in definition.columns:
            if field in WORKFLOW_OPTION_LABELS and field in (choices or {}):
                stable_options = isinstance(allowed, Mapping) or (
                    isinstance(allowed, (list, tuple)) and allowed
                    and all(isinstance(item, Mapping) and item.get("key") and item.get("label") for item in allowed)
                )
                if not stable_options:
                    known = {value.casefold() for value in WORKFLOW_OPTION_LABELS[field].values()}
                    known.update(key.casefold() for key in WORKFLOW_OPTION_LABELS[field])
                    configured_values = {str(value).strip().casefold() for value in allowed}
                    if not configured_values.issubset(known):
                        _add_issue(issues, ValidationIssue(
                            field, "stable_option_key_required",
                            f"{field} display labels may be renamed only through stable-key option mappings; plain string choices cannot safely redefine workflow states."
                        ))
            issues.extend(validate_choice(record.get(field), field, allowed, allow_blank=field not in required))

    for field in _DATE_FIELDS.get(entity_key, ()):
        if not is_blank(record.get(field)) and _parse_date(record.get(field), date_format) is None:
            _add_issue(issues, ValidationIssue(field, "invalid_date",
                f"{field} must be a valid date; use ISO YYYY-MM-DD or supply an explicit date format."))

    numeric_rules = {
        "leads": {"Estimated Value": ("non_negative", True)},
        "deals": {"Deal Value": ("non_negative", True)},
        "activities": {"Duration (Minutes)": ("integer", True)},
        "sales_targets": {"Sales Target": ("positive", False), "Won Deals Target": ("positive_integer", True)},
    }
    for field, (rule, optional) in numeric_rules.get(entity_key, {}).items():
        value = record.get(field)
        if rule == "non_negative":
            issues.extend(validate_non_negative_number(value, field))
        elif rule == "integer":
            issues.extend(validate_non_negative_number(value, field, must_be_integer=True))
        elif rule in ("positive", "positive_integer"):
            if is_blank(value) and optional:
                continue
            issues.extend(validate_non_negative_number(value, field, allow_blank=optional,
                                                       must_be_integer=rule == "positive_integer"))
            if not is_blank(value):
                try:
                    if Decimal(str(value).strip()) == 0:
                        _add_issue(issues, ValidationIssue(field, "must_be_positive", f"{field} must be greater than zero."))
                except (InvalidOperation, ValueError, AttributeError):
                    pass

    if "Email" in definition.columns:
        issues.extend(validate_email_format(record.get("Email")))
    if "Website" in definition.columns and not is_blank(record.get("Website")):
        from urllib.parse import urlparse
        raw = str(record.get("Website")).strip()
        parsed = urlparse(raw if "://" in raw else "https://" + raw)
        if not parsed.hostname or "." not in parsed.hostname:
            _add_issue(issues, ValidationIssue("Website", "unusual_website",
                "Website does not look like a complete web address; review it.", "warning"))
    if "Phone" in definition.columns and not is_blank(record.get("Phone")) and not isinstance(record.get("Phone"), str):
        _add_issue(issues, ValidationIssue("Phone", "phone_should_be_text",
            "Phone should be stored as text to preserve leading zeroes and country codes.", "warning"))

    if entity_key == "activities":
        if not is_blank(record.get("Activity Time")) and not _parse_time(record.get("Activity Time")):
            _add_issue(issues, ValidationIssue("Activity Time", "invalid_time", "Activity Time must use HH:MM or HH:MM:SS."))
        activity_date = _parse_date(record.get("Activity Date"), date_format)
        current_day = today or date.today()
        status = str(workflow_record.get("Activity Status", "")).strip()
        if activity_date and status == "Completed" and activity_date > current_day:
            _add_issue(issues, ValidationIssue("Activity Date", "future_completed_activity",
                "A Completed Activity has a future date; review it.", "warning"))
        if activity_date and status == "Planned" and activity_date < current_day:
            _add_issue(issues, ValidationIssue("Activity Date", "past_planned_activity",
                "A Planned Activity has a past date; review its status or date.", "warning"))
        created = _parse_date(record.get("Created Date"), date_format)
        updated = _parse_date(record.get("Last Updated Date"), date_format)
        if created and updated and updated < created:
            _add_issue(issues, ValidationIssue("Last Updated Date", "date_before_created",
                "Last Updated Date cannot be earlier than Created Date."))

    if entity_key == "tasks":
        if not is_blank(record.get("Due Time")) and not _parse_time(record.get("Due Time")):
            _add_issue(issues, ValidationIssue("Due Time", "invalid_time", "Due Time must use HH:MM or HH:MM:SS."))
        task_status = str(workflow_record.get("Task Status", "")).strip()
        if task_status in ("To Do", "In Progress", "Waiting") and is_blank(record.get("Due Date")):
            _add_issue(issues, ValidationIssue("Due Date", "open_task_undated",
                "This open Task has no Due Date; add one if it needs a scheduled deadline.", "warning"))
        task_created = _parse_date(record.get("Created Date"), date_format)
        task_completed = _parse_date(record.get("Last Completed Date"), date_format)
        task_updated = _parse_date(record.get("Last Updated Date"), date_format)
        if task_status == "Completed" and task_completed is None:
            _add_issue(issues, ValidationIssue("Last Completed Date", "completion_date_required",
                "A Completed Task must have a fixed Last Completed Date."))
        if task_created and task_completed and task_completed < task_created:
            _add_issue(issues, ValidationIssue("Last Completed Date", "completion_before_created",
                "Last Completed Date cannot be earlier than Created Date."))
        if task_created and task_updated and task_updated < task_created:
            _add_issue(issues, ValidationIssue("Last Updated Date", "date_before_created",
                "Last Updated Date cannot be earlier than Created Date."))

    if entity_key == "deals":
        created = _parse_date(record.get("Date Created"), date_format)
        expected = _parse_date(record.get("Expected Close Date"), date_format)
        if created and expected and expected < created:
            _add_issue(issues, ValidationIssue("Expected Close Date", "expected_before_created",
                "Expected Close Date is earlier than Date Created; review it.", "warning"))

    if entity_key == "sales_targets":
        start = _parse_date(record.get("Period Start Date"), date_format)
        end = _parse_date(record.get("Period End Date"), date_format)
        if start and end:
            if start > end:
                _add_issue(issues, ValidationIssue("Period End Date", "invalid_period_range",
                    "Period End Date must be on or after Period Start Date."))
            else:
                period = str(workflow_record.get("Period Type", "")).strip()
                expected = None
                if period == "Monthly":
                    from calendar import monthrange
                    expected = (start.replace(day=1), start.replace(day=monthrange(start.year, start.month)[1]))
                elif period == "Quarterly":
                    from calendar import monthrange
                    month = ((start.month - 1) // 3) * 3 + 1
                    expected = (start.replace(month=month, day=1),
                                start.replace(month=month + 2, day=monthrange(start.year, month + 2)[1]))
                elif period == "Annual":
                    expected = (start.replace(month=1, day=1), start.replace(month=12, day=31))
                if expected and (start, end) != expected:
                    _add_issue(issues, ValidationIssue("Period Start Date", "period_type_mismatch",
                        f"{period} dates must match the full calendar period."))

    if context:
        issues.extend(_validate_relationships(entity_key, record, context, choices))
        issues.extend(_validate_duplicates(entity_key, record, context))
    return issues

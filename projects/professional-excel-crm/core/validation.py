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
    value: Any, field: str, choices: Iterable[str], *, allow_blank: bool = False
) -> list[ValidationIssue]:
    if is_blank(value):
        return [] if allow_blank else [ValidationIssue(field, "required", f"{field} is required.")]
    allowed = tuple(choices)
    if value not in allowed:
        return [ValidationIssue(field, "invalid_choice", f"{field} must be one of: {', '.join(allowed)}.")]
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

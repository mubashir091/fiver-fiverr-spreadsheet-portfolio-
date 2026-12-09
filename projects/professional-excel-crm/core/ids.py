"""Permanent, row-independent CRM identifier helpers."""

import re
from collections.abc import Iterable

from config import ID_NUMBER_WIDTH


def format_record_id(prefix: str, sequence: int, width: int = ID_NUMBER_WIDTH) -> str:
    """Format an ID such as LED-0001 without using a worksheet row number."""

    clean_prefix = prefix.strip().upper()
    if not re.fullmatch(r"[A-Z][A-Z0-9]*", clean_prefix):
        raise ValueError("ID prefix must contain only letters and digits and start with a letter.")
    if isinstance(sequence, bool) or not isinstance(sequence, int) or sequence < 1:
        raise ValueError("ID sequence must be a positive integer.")
    if isinstance(width, bool) or not isinstance(width, int) or width < 1:
        raise ValueError("ID width must be a positive integer.")
    return f"{clean_prefix}-{sequence:0{width}d}"


def generate_id_pool(prefix: str, capacity: int, start: int = 1, width: int = ID_NUMBER_WIDTH) -> list[str]:
    """Create a fixed pool of ID values for preallocated CRM record rows."""

    if isinstance(capacity, bool) or not isinstance(capacity, int) or capacity < 0:
        raise ValueError("Capacity must be a non-negative integer.")
    if isinstance(start, bool) or not isinstance(start, int) or start < 1:
        raise ValueError("Start must be a positive integer.")
    return [format_record_id(prefix, number, width) for number in range(start, start + capacity)]


def next_record_id(existing_ids: Iterable[str], prefix: str, width: int = ID_NUMBER_WIDTH) -> str:
    """Return the next sequence after the highest matching ID currently present.

    Keep archived/inactive records in existing_ids. If an ID is manually erased
    from the workbook and no backup exists, this helper cannot know it was retired.
    """

    clean_prefix = prefix.strip().upper()
    pattern = re.compile(rf"^{re.escape(clean_prefix)}-(\d+)$")
    highest = 0
    for value in existing_ids:
        if not isinstance(value, str):
            continue
        match = pattern.fullmatch(value.strip().upper())
        if match:
            highest = max(highest, int(match.group(1)))
    return format_record_id(clean_prefix, highest + 1, width)


def find_duplicate_ids(record_ids: Iterable[str]) -> set[str]:
    """Return duplicate nonblank IDs, case-insensitively."""

    seen: set[str] = set()
    duplicates: set[str] = set()
    for value in record_ids:
        if not isinstance(value, str) or not value.strip():
            continue
        normalized = value.strip().upper()
        if normalized in seen:
            duplicates.add(normalized)
        else:
            seen.add(normalized)
    return duplicates


def validate_id_pool(record_ids: Iterable[str], prefix: str, expected_count: int) -> list[str]:
    """Return pool problems; an empty list means the pool passed validation."""

    values = list(record_ids)
    problems: list[str] = []
    if len(values) != expected_count:
        problems.append(f"Expected {expected_count} IDs, found {len(values)}.")
    duplicates = find_duplicate_ids(values)
    if duplicates:
        problems.append("Duplicate IDs: " + ", ".join(sorted(duplicates)) + ".")
    clean_prefix = prefix.strip().upper()
    wrong_prefix = [
        value for value in values
        if not isinstance(value, str) or not re.fullmatch(rf"{re.escape(clean_prefix)}-\d+", value)
    ]
    if wrong_prefix:
        problems.append(f"{len(wrong_prefix)} IDs do not match the {clean_prefix}-NNNN pattern.")
    return problems

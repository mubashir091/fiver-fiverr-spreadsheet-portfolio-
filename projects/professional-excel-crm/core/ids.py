"""Permanent, row-independent CRM identifier helpers.

The SQLite registry below is the controlled issuance prototype. The older
next_record_id() helper is retained only for previews/tests; it is NOT a safe
allocator because it has no durable memory of deleted or previously issued IDs.
"""
from __future__ import annotations

import re
import sqlite3
import hashlib
import json
from contextlib import closing
from pathlib import Path
from collections.abc import Iterable, Mapping
from typing import Any

from config import ID_NUMBER_WIDTH, ID_PREFIXES


_ID_HEADERS = {
    "leads": "Lead ID",
    "customers": "Customer ID",
    "contacts": "Contact ID",
    "deals": "Deal ID",
    "activities": "Activity ID",
    "tasks": "Task ID",
    "sales_targets": "Target ID",
}


class IDRegistryError(RuntimeError):
    """Base error for persistent ID registry failures."""


class InvalidRecordIDError(IDRegistryError, ValueError):
    """An ID does not match the canonical entity prefix and sequence format."""


class DuplicateRecordIDError(IDRegistryError):
    """An ID has already been reserved, issued, imported or retired."""


class ReservationStateError(IDRegistryError):
    """A reservation cannot make the requested state transition."""


class DuplicateBatchIDError(IDRegistryError):
    """A batch identifier was reused with different staged content."""


def format_record_id(prefix: str, sequence: int, width: int = ID_NUMBER_WIDTH) -> str:
    """Format a permanent ID such as LEAD-0001; width expands when needed."""
    clean_prefix = prefix.strip().upper()
    if not re.fullmatch(r"[A-Z][A-Z0-9]*", clean_prefix):
        raise ValueError("ID prefix must contain only letters and digits and start with a letter.")
    if isinstance(sequence, bool) or not isinstance(sequence, int) or sequence < 1:
        raise ValueError("ID sequence must be a positive integer.")
    if isinstance(width, bool) or not isinstance(width, int) or width < 1:
        raise ValueError("ID width must be a positive integer.")
    return f"{clean_prefix}-{sequence:0{width}d}"


def generate_id_pool(prefix: str, capacity: int, start: int = 1, width: int = ID_NUMBER_WIDTH) -> list[str]:
    """Create a fixed pool for layout tests only; this does not issue IDs."""
    if isinstance(capacity, bool) or not isinstance(capacity, int) or capacity < 0:
        raise ValueError("Capacity must be a non-negative integer.")
    if isinstance(start, bool) or not isinstance(start, int) or start < 1:
        raise ValueError("Start must be a positive integer.")
    return [format_record_id(prefix, number, width) for number in range(start, start + capacity)]


def next_record_id(existing_ids: Iterable[str], prefix: str, width: int = ID_NUMBER_WIDTH) -> str:
    """Return a preview candidate only; never use this as a production allocator.

    This calculation sees only the supplied IDs. It cannot remember a deleted,
    abandoned, imported-then-removed or otherwise retired ID.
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


class SQLiteIDRegistry:
    """Transactional, persistent ID registry for a single authoritative workbook.

    Keep the database sidecar with the workbook and back it up with the workbook.
    SQLite serializes concurrent writers to the same database file. Do not place
    this database on an unsupported network/sync filesystem or let users work
    from independent copies; those scenarios need one centralized issuance
    service. A reservation is durable before its ID is returned. Failed writes
    consume an ID rather than making it reusable.
    """

    _SCHEMA_VERSION = "2"
    def __init__(self, database_path: str | Path, *, timeout_seconds: float = 30.0):
        self.database_path = Path(database_path)
        if str(database_path).strip() in {"", ":memory:"}:
            raise ValueError("A persistent database file path is required; in-memory registries are unsafe.")
        if isinstance(timeout_seconds, bool) or timeout_seconds <= 0:
            raise ValueError("timeout_seconds must be positive.")
        self.timeout_seconds = float(timeout_seconds)
        self.database_path.parent.mkdir(parents=True, exist_ok=True)
        self._initialize()

    def _connect(self) -> sqlite3.Connection:
        connection = sqlite3.connect(
            str(self.database_path), timeout=self.timeout_seconds, isolation_level=None
        )
        connection.row_factory = sqlite3.Row
        connection.execute(f"PRAGMA busy_timeout = {int(self.timeout_seconds * 1000)}")
        connection.execute("PRAGMA foreign_keys = ON")
        connection.execute("PRAGMA synchronous = FULL")
        return connection

    def _initialize(self) -> None:
        with closing(self._connect()) as connection:
            connection.execute("PRAGMA journal_mode = WAL")
            connection.execute("BEGIN IMMEDIATE")
            try:
                connection.execute("""
                    CREATE TABLE IF NOT EXISTS registry_meta (
                        key TEXT PRIMARY KEY,
                        value TEXT NOT NULL
                    )
                """)
                connection.execute("""
                    CREATE TABLE IF NOT EXISTS entity_counters (
                        entity_key TEXT PRIMARY KEY,
                        next_sequence INTEGER NOT NULL CHECK(next_sequence >= 1)
                    )
                """)
                connection.execute("""
                    CREATE TABLE IF NOT EXISTS issued_ids (
                        entity_key TEXT NOT NULL,
                        record_id TEXT NOT NULL,
                        sequence INTEGER NOT NULL CHECK(sequence >= 1),
                        state TEXT NOT NULL CHECK(state IN ('reserved','issued','imported','abandoned')),
                        created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                        updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                        PRIMARY KEY(entity_key, record_id),
                        UNIQUE(entity_key, sequence)
                    )
                """)
                connection.execute("""
                    CREATE TABLE IF NOT EXISTS import_batches (
                        batch_id TEXT PRIMARY KEY,
                        payload_hash TEXT NOT NULL,
                        registered_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
                    )
                """)
                connection.execute("""
                    CREATE TABLE IF NOT EXISTS import_batch_items (
                        batch_id TEXT NOT NULL,
                        entity_key TEXT NOT NULL,
                        record_id TEXT NOT NULL,
                        PRIMARY KEY(batch_id, entity_key, record_id),
                        FOREIGN KEY(batch_id) REFERENCES import_batches(batch_id),
                        FOREIGN KEY(entity_key, record_id)
                            REFERENCES issued_ids(entity_key, record_id)
                    )
                """)
                row = connection.execute(
                    "SELECT value FROM registry_meta WHERE key='schema_version'"
                ).fetchone()
                if row and row["value"] not in {"1", self._SCHEMA_VERSION}:
                    raise IDRegistryError("Unsupported ID registry schema version.")
                connection.execute(
                    """INSERT INTO registry_meta(key,value) VALUES('schema_version',?)
                       ON CONFLICT(key) DO UPDATE SET value=excluded.value""",
                    (self._SCHEMA_VERSION,),
                )
                for entity_key in ID_PREFIXES:
                    connection.execute(
                        "INSERT OR IGNORE INTO entity_counters(entity_key,next_sequence) VALUES(?,1)",
                        (entity_key,),
                    )
                connection.commit()
            except Exception:
                connection.rollback()
                raise

    @staticmethod
    def _entity_prefix(entity_key: str) -> str:
        try:
            return ID_PREFIXES[entity_key]
        except KeyError as exc:
            raise ValueError(f"Unknown CRM entity: {entity_key!r}.") from exc

    @classmethod
    def _parse_id(cls, entity_key: str, record_id: str) -> int:
        prefix = cls._entity_prefix(entity_key)
        if not isinstance(record_id, str):
            raise InvalidRecordIDError("Record ID must be text.")
        match = re.fullmatch(rf"{re.escape(prefix)}-(\d{{{ID_NUMBER_WIDTH},}})", record_id.strip().upper())
        if not match or int(match.group(1)) < 1:
            raise InvalidRecordIDError(
                f"Record ID must match {prefix}-{('0' * (ID_NUMBER_WIDTH - 1))}1 or a higher sequence."
            )
        sequence = int(match.group(1))
        if format_record_id(prefix, sequence) != record_id.strip().upper():
            raise InvalidRecordIDError(
                "Record ID must use the canonical minimum width; only sequences above the width expand."
            )
        return sequence

    @staticmethod
    def _advance_counter(connection: sqlite3.Connection, entity_key: str, sequence: int) -> None:
        connection.execute(
            """UPDATE entity_counters
               SET next_sequence = CASE WHEN next_sequence < ? THEN ? ELSE next_sequence END
               WHERE entity_key = ?""",
            (sequence + 1, sequence + 1, entity_key),
        )

    def reserve_id(self, entity_key: str) -> str:
        """Atomically reserve the next ID and durably record it before returning."""
        prefix = self._entity_prefix(entity_key)
        with closing(self._connect()) as connection:
            connection.execute("BEGIN IMMEDIATE")
            try:
                row = connection.execute(
                    "SELECT next_sequence FROM entity_counters WHERE entity_key=?",
                    (entity_key,),
                ).fetchone()
                sequence = int(row["next_sequence"])
                record_id = format_record_id(prefix, sequence)
                connection.execute(
                    "INSERT INTO issued_ids(entity_key,record_id,sequence,state) VALUES(?,?,?,'reserved')",
                    (entity_key, record_id, sequence),
                )
                self._advance_counter(connection, entity_key, sequence)
                connection.commit()
                return record_id
            except Exception:
                connection.rollback()
                raise

    def register_imported_id(self, entity_key: str, record_id: str) -> str:
        """Permanently register a valid imported ID; duplicates are rejected."""
        sequence = self._parse_id(entity_key, record_id)
        canonical = record_id.strip().upper()
        with closing(self._connect()) as connection:
            connection.execute("BEGIN IMMEDIATE")
            try:
                connection.execute(
                    "INSERT INTO issued_ids(entity_key,record_id,sequence,state) VALUES(?,?,?,'imported')",
                    (entity_key, canonical, sequence),
                )
                self._advance_counter(connection, entity_key, sequence)
                connection.commit()
                return canonical
            except sqlite3.IntegrityError as exc:
                connection.rollback()
                raise DuplicateRecordIDError(
                    f"{canonical} has already been reserved, issued, imported or retired."
                ) from exc
            except Exception:
                connection.rollback()
                raise

    def register_imported_ids_batch(
        self,
        batch_id: str,
        records_by_entity: Mapping[str, Iterable[Mapping[str, Any]]],
    ) -> int:
        """Register every ID in a confirmed import batch in one transaction.

        Repeating the same Batch ID and identical staged content is idempotent.
        Reusing a Batch ID for different content is blocked. Any duplicate record
        ID rolls back the entire registration; no partial registry update occurs.
        Call this only after shared validation and warning review have passed,
        and before writing imported records to the workbook. If the workbook
        write later fails, IDs remain consumed and the same batch can be safely
        reconciled without issuing them again.
        """
        clean_batch_id = batch_id.strip().upper() if isinstance(batch_id, str) else ""
        if not clean_batch_id:
            raise ValueError("A nonblank Batch ID is required.")
        prepared: list[tuple[str, str, int]] = []
        canonical_payload: dict[str, list[dict[str, Any]]] = {}
        seen: set[tuple[str, str]] = set()
        for entity_key in sorted(records_by_entity):
            self._entity_prefix(entity_key)
            header = _ID_HEADERS[entity_key]
            canonical_payload[entity_key] = []
            for record in records_by_entity[entity_key]:
                if not isinstance(record, Mapping):
                    raise TypeError("Every imported record must be a field-to-value mapping.")
                canonical_record = dict(record)
                canonical_payload[entity_key].append(canonical_record)
                raw_id = record.get(header, "")
                if not isinstance(raw_id, str) or not raw_id.strip():
                    raise InvalidRecordIDError(f"{header} is required before import ID registration.")
                record_id = raw_id.strip().upper()
                sequence = self._parse_id(entity_key, record_id)
                identity = (entity_key, record_id)
                if identity in seen:
                    raise DuplicateRecordIDError(f"Duplicate {record_id} occurs within the import batch.")
                seen.add(identity)
                prepared.append((entity_key, record_id, sequence))

        payload_hash = hashlib.sha256(
            json.dumps(canonical_payload, sort_keys=True, separators=(",", ":"), default=str).encode("utf-8")
        ).hexdigest()
        with closing(self._connect()) as connection:
            connection.execute("BEGIN IMMEDIATE")
            try:
                existing_batch = connection.execute(
                    "SELECT payload_hash FROM import_batches WHERE batch_id=?",
                    (clean_batch_id,),
                ).fetchone()
                if existing_batch:
                    if existing_batch["payload_hash"] != payload_hash:
                        raise DuplicateBatchIDError(
                            f"Batch ID {clean_batch_id} was already registered with different content."
                        )
                    connection.commit()
                    return 0

                connection.execute(
                    "INSERT INTO import_batches(batch_id,payload_hash) VALUES(?,?)",
                    (clean_batch_id, payload_hash),
                )
                for entity_key, record_id, sequence in prepared:
                    connection.execute(
                        "INSERT INTO issued_ids(entity_key,record_id,sequence,state) VALUES(?,?,?,'imported')",
                        (entity_key, record_id, sequence),
                    )
                    self._advance_counter(connection, entity_key, sequence)
                    connection.execute(
                        "INSERT INTO import_batch_items(batch_id,entity_key,record_id) VALUES(?,?,?)",
                        (clean_batch_id, entity_key, record_id),
                    )
                connection.commit()
                return len(prepared)
            except sqlite3.IntegrityError as exc:
                connection.rollback()
                raise DuplicateRecordIDError(
                    "The import batch contains an ID already present in the permanent registry."
                ) from exc
            except Exception:
                connection.rollback()
                raise

    def list_import_batch_ids(self) -> list[str]:
        """Return all batch IDs permanently retained in registry history."""
        with closing(self._connect()) as connection:
            rows = connection.execute(
                "SELECT batch_id FROM import_batches ORDER BY registered_at, batch_id"
            ).fetchall()
            return [row["batch_id"] for row in rows]

    def get_import_batch_hashes(self) -> dict[str, str]:
        """Return immutable hashes used to recognize exact batch retries."""
        with closing(self._connect()) as connection:
            rows = connection.execute("SELECT batch_id, payload_hash FROM import_batches").fetchall()
            return {row["batch_id"]: row["payload_hash"] for row in rows}

    def list_import_batch_items(self) -> dict[str, dict[str, list[str]]]:
        """Return record IDs permanently associated with each registered batch."""
        result: dict[str, dict[str, list[str]]] = {}
        with closing(self._connect()) as connection:
            rows = connection.execute(
                "SELECT batch_id, entity_key, record_id FROM import_batch_items "
                "ORDER BY batch_id, entity_key, record_id"
            ).fetchall()
            for row in rows:
                result.setdefault(row["batch_id"], {}).setdefault(row["entity_key"], []).append(row["record_id"])
        return result

    def bootstrap_existing_ids(self, records_by_entity: Mapping[str, Iterable[Mapping[str, Any]]]) -> int:
        """One-time/idempotent migration of IDs already present in a workbook.

        Existing IDs found in the persistent registry are accepted as already
        known. Duplicate IDs within the supplied workbook are rejected. No
        existing ID is rewritten. Run only against the authoritative workbook.
        """
        required_entities = set(ID_PREFIXES)
        missing_entities = required_entities - set(records_by_entity)
        if missing_entities:
            raise ValueError(
                f"Bootstrap requires a complete snapshot of all {len(required_entities)} CRM entity tables; missing: "
                + ", ".join(sorted(missing_entities)) + "."
            )
        prepared: dict[str, list[tuple[str, int]]] = {}
        for entity_key, records in records_by_entity.items():
            self._entity_prefix(entity_key)
            definition_id = _ID_HEADERS[entity_key]
            seen: set[str] = set()
            prepared[entity_key] = []
            for record in records:
                record_id = record.get(definition_id, "")
                if not isinstance(record_id, str) or not record_id.strip():
                    continue
                canonical = record_id.strip().upper()
                sequence = self._parse_id(entity_key, canonical)
                if canonical in seen:
                    raise DuplicateRecordIDError(f"Duplicate {canonical} exists in the workbook.")
                seen.add(canonical)
                prepared[entity_key].append((canonical, sequence))

        inserted = 0
        with closing(self._connect()) as connection:
            connection.execute("BEGIN IMMEDIATE")
            try:
                for entity_key, ids in prepared.items():
                    for record_id, sequence in ids:
                        existing = connection.execute(
                            "SELECT sequence,state FROM issued_ids WHERE entity_key=? AND record_id=?",
                            (entity_key, record_id),
                        ).fetchone()
                        if existing:
                            if int(existing["sequence"]) != sequence:
                                raise IDRegistryError(f"Registry sequence mismatch for {record_id}.")
                            if existing["state"] in {"reserved", "abandoned"}:
                                connection.execute(
                                    """UPDATE issued_ids SET state='issued', updated_at=CURRENT_TIMESTAMP
                                       WHERE entity_key=? AND record_id=?""",
                                    (entity_key, record_id),
                                )
                            continue
                        connection.execute(
                            "INSERT INTO issued_ids(entity_key,record_id,sequence,state) VALUES(?,?,?,'issued')",
                            (entity_key, record_id, sequence),
                        )
                        self._advance_counter(connection, entity_key, sequence)
                        inserted += 1
                connection.commit()
                return inserted
            except Exception:
                connection.rollback()
                raise

    def mark_issued(self, entity_key: str, record_id: str) -> None:
        """Confirm that a previously reserved ID was written as a fixed value."""
        self._transition(entity_key, record_id, expected="reserved", target="issued")

    def abandon_reservation(self, entity_key: str, record_id: str) -> None:
        """Retire an unused reservation permanently; never returns it to the pool."""
        self._transition(entity_key, record_id, expected="reserved", target="abandoned")

    def _transition(self, entity_key: str, record_id: str, *, expected: str, target: str) -> None:
        canonical = record_id.strip().upper()
        self._parse_id(entity_key, canonical)
        with closing(self._connect()) as connection:
            connection.execute("BEGIN IMMEDIATE")
            try:
                cursor = connection.execute(
                    """UPDATE issued_ids SET state=?, updated_at=CURRENT_TIMESTAMP
                       WHERE entity_key=? AND record_id=? AND state=?""",
                    (target, entity_key, canonical, expected),
                )
                if cursor.rowcount != 1:
                    raise ReservationStateError(
                        f"{canonical} must be in {expected!r} state before it can become {target!r}."
                    )
                connection.commit()
            except Exception:
                connection.rollback()
                raise

    def list_issued_ids(self, entity_key: str | None = None) -> list[str] | dict[str, list[str]]:
        """Return every reserved, issued, imported and abandoned ID."""
        with closing(self._connect()) as connection:
            if entity_key is not None:
                self._entity_prefix(entity_key)
                rows = connection.execute(
                    "SELECT record_id FROM issued_ids WHERE entity_key=? ORDER BY sequence",
                    (entity_key,),
                ).fetchall()
                return [row["record_id"] for row in rows]
            result: dict[str, list[str]] = {}
            for key in ID_PREFIXES:
                rows = connection.execute(
                    "SELECT record_id FROM issued_ids WHERE entity_key=? ORDER BY sequence",
                    (key,),
                ).fetchall()
                result[key] = [row["record_id"] for row in rows]
            return result

    def get_state(self, entity_key: str, record_id: str) -> str | None:
        self._entity_prefix(entity_key)
        with closing(self._connect()) as connection:
            row = connection.execute(
                "SELECT state FROM issued_ids WHERE entity_key=? AND record_id=?",
                (entity_key, record_id.strip().upper()),
            ).fetchone()
            return row["state"] if row else None

    def next_sequence(self, entity_key: str) -> int:
        self._entity_prefix(entity_key)
        with closing(self._connect()) as connection:
            row = connection.execute(
                "SELECT next_sequence FROM entity_counters WHERE entity_key=?",
                (entity_key,),
            ).fetchone()
            return int(row["next_sequence"])

    def validation_context(
        self,
        *,
        exclude_reserved: Mapping[str, str] | None = None,
    ) -> dict[str, dict[str, list[str]]]:
        """Return a consistent registry snapshot for the shared validator."""
        issued: dict[str, list[str]] = {key: [] for key in ID_PREFIXES}
        reserved: dict[str, list[str]] = {key: [] for key in ID_PREFIXES}
        with closing(self._connect()) as connection:
            connection.execute("BEGIN")
            for entity_key in ID_PREFIXES:
                rows = connection.execute(
                    "SELECT record_id,state FROM issued_ids WHERE entity_key=? ORDER BY sequence",
                    (entity_key,),
                ).fetchall()
                issued[entity_key] = [row["record_id"] for row in rows]
                reserved[entity_key] = [
                    row["record_id"] for row in rows if row["state"] == "reserved"
                ]
            connection.commit()
        for entity_key, record_id in (exclude_reserved or {}).items():
            self._entity_prefix(entity_key)
            canonical = record_id.strip().upper()
            if canonical not in reserved[entity_key]:
                raise ReservationStateError(
                    f"{canonical} is not an active reservation and cannot be excluded from duplicate validation."
                )
            issued[entity_key] = [value for value in issued[entity_key] if value != canonical]
        return {"issued_ids": issued, "reserved_ids": reserved}

    def integrity_check(self) -> list[str]:
        with closing(self._connect()) as connection:
            rows = connection.execute("PRAGMA integrity_check").fetchall()
            return [row[0] for row in rows]

    def backup_to(self, backup_path: str | Path) -> Path:
        """Create a transactionally consistent SQLite backup of the registry."""
        target = Path(backup_path)
        if target.resolve() == self.database_path.resolve():
            raise ValueError("Backup path must differ from the active registry path.")
        target.parent.mkdir(parents=True, exist_ok=True)
        with self._connect() as source:
            destination = sqlite3.connect(str(target))
            try:
                source.backup(destination)
            finally:
                destination.close()
        return target

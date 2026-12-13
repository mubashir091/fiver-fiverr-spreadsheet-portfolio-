"""Transactional persistence contract and SQLite conformance adapter.

SQLite is for deterministic local tests only. Production must implement the
same contract using the approved hosted central database and authenticated
actor context; never point this adapter at a shared/user-facing database.
"""
from __future__ import annotations

import hashlib
import json
import sqlite3
import uuid
from dataclasses import dataclass
from datetime import date, datetime, timezone
from pathlib import Path
from typing import Protocol

from core.attribution import AttributionCorrection, ClosureAttribution


class PersistenceConflict(RuntimeError):
    """The command conflicts with existing history or a stale Deal version."""


class IdempotencyConflict(PersistenceConflict):
    """An idempotency key was reused for a different command payload."""


@dataclass(frozen=True)
class PersistedClosure:
    snapshot: ClosureAttribution
    version: int
    snapshot_id: str
    deal_version: int
    replayed: bool = False


class ClosureAttributionRepository(Protocol):
    def close_deal(self, *, snapshot: ClosureAttribution, stage_category: str,
                   owner_display: str | None, expected_deal_version: int,
                   idempotency_key: str) -> PersistedClosure: ...
    def correct_attribution(self, *, replacement: ClosureAttribution,
                            audit_event: AttributionCorrection,
                            expected_snapshot_version: int,
                            expected_deal_version: int,
                            owner_display: str | None,
                            idempotency_key: str) -> PersistedClosure: ...
    def get_current_snapshot(self, workspace_id: str, deal_id: str) -> PersistedClosure | None: ...
    def list_current_snapshots(self, workspace_id: str) -> tuple[PersistedClosure, ...]: ...
    def list_snapshot_history(self, workspace_id: str, deal_id: str) -> tuple[PersistedClosure, ...]: ...


class SQLiteClosureAttributionRepository:
    """SQLite reference adapter; one transaction covers Deal + snapshot + audit."""

    def __init__(self, database: str | Path = ":memory:"):
        self.database = str(database)
        self._connection = sqlite3.connect(
            self.database, timeout=15, isolation_level=None, check_same_thread=False
        )
        self._connection.row_factory = sqlite3.Row
        self._connection.execute("PRAGMA foreign_keys = ON")
        self._connection.execute("PRAGMA busy_timeout = 15000")
        self._initialize()

    def close(self) -> None:
        self._connection.close()

    def _initialize(self) -> None:
        schema_path = Path(__file__).resolve().parents[1] / "database" / "closure_attribution.sql"
        self._connection.executescript(schema_path.read_text(encoding="utf-8"))
        self._connection.executescript("""
        CREATE TRIGGER IF NOT EXISTS closure_history_no_update
        BEFORE UPDATE ON closure_attribution_history
        BEGIN SELECT RAISE(ABORT, 'closure history is append-only'); END;
        CREATE TRIGGER IF NOT EXISTS closure_history_no_delete
        BEFORE DELETE ON closure_attribution_history
        BEGIN SELECT RAISE(ABORT, 'closure history is append-only'); END;
        CREATE TRIGGER IF NOT EXISTS closure_audit_no_update
        BEFORE UPDATE ON closure_attribution_audit
        BEGIN SELECT RAISE(ABORT, 'closure audit is append-only'); END;
        CREATE TRIGGER IF NOT EXISTS closure_audit_no_delete
        BEFORE DELETE ON closure_attribution_audit
        BEGIN SELECT RAISE(ABORT, 'closure audit is append-only'); END;
        """)

    @staticmethod
    def _request_hash(command: dict) -> str:
        raw = json.dumps(command, sort_keys=True, separators=(",", ":"))
        return hashlib.sha256(raw.encode("utf-8")).hexdigest()

    @staticmethod
    def _validate_key(value: str) -> str:
        key = str(value or "").strip()
        if not key:
            raise ValueError("A nonblank idempotency key is required.")
        return key

    @staticmethod
    def _snapshot_from_row(row: sqlite3.Row) -> PersistedClosure:
        return PersistedClosure(
            snapshot=ClosureAttribution(
                workspace_id=row["workspace_id"],
                deal_id=row["deal_id"],
                actual_close_date=date.fromisoformat(row["actual_close_date"]),
                owner_id_at_close=row["owner_id_at_close"],
                team_id_at_close=row["team_id_at_close"],
            ),
            version=row["version"], snapshot_id=row["snapshot_id"],
            deal_version=row["deal_version"], replayed=False,
        )

    def _load_snapshot(self, snapshot_id: str) -> PersistedClosure:
        row = self._connection.execute("""
            SELECT h.*, d.version AS deal_version
            FROM closure_attribution_history h
            JOIN crm_deals d USING(workspace_id, deal_id)
            WHERE h.snapshot_id = ?
        """, (snapshot_id,)).fetchone()
        if row is None:
            raise PersistenceConflict("Persisted snapshot reference is missing.")
        return self._snapshot_from_row(row)

    def _replay(self, workspace_id: str, key: str, request_hash: str) -> PersistedClosure | None:
        row = self._connection.execute("""
            SELECT request_hash, result_snapshot_id
            FROM persistence_commands WHERE workspace_id = ? AND idempotency_key = ?
        """, (workspace_id, key)).fetchone()
        if row is None:
            return None
        if row["request_hash"] != request_hash:
            raise IdempotencyConflict("Idempotency key was already used for a different command.")
        result = self._load_snapshot(row["result_snapshot_id"])
        return PersistedClosure(result.snapshot, result.version, result.snapshot_id,
                                result.deal_version, replayed=True)

    @staticmethod
    def _validate_snapshot(snapshot: ClosureAttribution) -> None:
        if not snapshot.workspace_id.strip() or not snapshot.deal_id.strip():
            raise ValueError("Workspace ID and Deal ID are required.")
        if not isinstance(snapshot.actual_close_date, date):
            raise ValueError("A valid Actual Close Date is required.")

    def close_deal(self, *, snapshot: ClosureAttribution, stage_category: str,
                   owner_display: str | None, expected_deal_version: int,
                   idempotency_key: str) -> PersistedClosure:
        self._validate_snapshot(snapshot)
        if stage_category not in {"won", "lost"}:
            raise ValueError("Only Won or Lost Deals can be closed.")
        key = self._validate_key(idempotency_key)
        command = {"type":"close","workspace":snapshot.workspace_id,"deal":snapshot.deal_id,
                   "date":snapshot.actual_close_date.isoformat(),"owner":snapshot.owner_id_at_close,
                   "team":snapshot.team_id_at_close,"stage":stage_category,
                   "owner_display":owner_display,"expected_version":expected_deal_version}
        digest = self._request_hash(command)
        self._connection.execute("BEGIN IMMEDIATE")
        try:
            replay = self._replay(snapshot.workspace_id, key, digest)
            if replay:
                self._connection.commit()
                return replay
            deal = self._connection.execute("""
                SELECT version, stage_category FROM crm_deals
                WHERE workspace_id = ? AND deal_id = ?
            """, (snapshot.workspace_id, snapshot.deal_id)).fetchone()
            if deal is None:
                if expected_deal_version != 0:
                    raise PersistenceConflict("Deal does not exist; expected version must be zero.")
                deal_version = 1
                self._connection.execute("""
                    INSERT INTO crm_deals(workspace_id,deal_id,stage_category,actual_close_date,
                                           owner_display,version)
                    VALUES(?,?,?,?,?,?)
                """, (snapshot.workspace_id,snapshot.deal_id,stage_category,
                      snapshot.actual_close_date.isoformat(),owner_display,deal_version))
            else:
                if deal["version"] != expected_deal_version:
                    raise PersistenceConflict("Deal version is stale; reload before closing.")
                if deal["stage_category"] != "open":
                    raise PersistenceConflict("Only an Open Deal can be closed by this command.")
                deal_version = deal["version"] + 1
                self._connection.execute("""
                    UPDATE crm_deals SET stage_category=?,actual_close_date=?,owner_display=?,version=?
                    WHERE workspace_id=? AND deal_id=? AND version=?
                """, (stage_category,snapshot.actual_close_date.isoformat(),owner_display,
                      deal_version,snapshot.workspace_id,snapshot.deal_id,expected_deal_version))
            snapshot_id = str(uuid.uuid4())
            recorded = datetime.now(timezone.utc).isoformat()
            self._connection.execute("""
                INSERT INTO closure_attribution_history
                (snapshot_id,workspace_id,deal_id,actual_close_date,owner_id_at_close,
                 team_id_at_close,version,recorded_at,idempotency_key,request_hash)
                VALUES(?,?,?,?,?,?,?,?,?,?)
            """, (snapshot_id,snapshot.workspace_id,snapshot.deal_id,
                  snapshot.actual_close_date.isoformat(),snapshot.owner_id_at_close,
                  snapshot.team_id_at_close,1,recorded,key,digest))
            self._connection.execute("""
                INSERT INTO persistence_commands
                (workspace_id,idempotency_key,request_hash,result_snapshot_id,command_type)
                VALUES(?,?,?,?, 'close')
            """, (snapshot.workspace_id,key,digest,snapshot_id))
            self._connection.commit()
            return PersistedClosure(snapshot,1,snapshot_id,deal_version)
        except Exception:
            self._connection.rollback()
            raise

    def correct_attribution(self, *, replacement: ClosureAttribution,
                            audit_event: AttributionCorrection,
                            expected_snapshot_version: int,
                            expected_deal_version: int,
                            owner_display: str | None,
                            idempotency_key: str) -> PersistedClosure:
        self._validate_snapshot(replacement)
        if (replacement.workspace_id != audit_event.workspace_id or
            replacement.deal_id != audit_event.deal_id or
            replacement.actual_close_date != audit_event.effective_date):
            raise ValueError("Replacement snapshot and audit event must refer to the same closure.")
        if not audit_event.actor_id.strip() or not audit_event.reason.strip():
            raise ValueError("Authenticated actor ID and correction reason are required.")
        key = self._validate_key(idempotency_key)
        command = {"type":"correct","workspace":replacement.workspace_id,
                   "deal":replacement.deal_id,"date":replacement.actual_close_date.isoformat(),
                   "owner":replacement.owner_id_at_close,"team":replacement.team_id_at_close,
                   "actor":audit_event.actor_id,"reason":audit_event.reason,"owner_display":owner_display,
                   "corrected_at":audit_event.corrected_at.isoformat(),
                   "expected_snapshot_version":expected_snapshot_version,
                   "expected_deal_version":expected_deal_version}
        digest = self._request_hash(command)
        self._connection.execute("BEGIN IMMEDIATE")
        try:
            replay = self._replay(replacement.workspace_id,key,digest)
            if replay:
                self._connection.commit()
                return replay
            deal = self._connection.execute("""
                SELECT version,stage_category,actual_close_date FROM crm_deals
                WHERE workspace_id=? AND deal_id=?
            """,(replacement.workspace_id,replacement.deal_id)).fetchone()
            if deal is None or deal["stage_category"] not in {"won","lost"}:
                raise PersistenceConflict("Only an existing closed Deal can receive an attribution correction.")
            if deal["version"] != expected_deal_version:
                raise PersistenceConflict("Deal version is stale; reload before correcting attribution.")
            if deal["actual_close_date"] != replacement.actual_close_date.isoformat():
                raise PersistenceConflict("Correction cannot silently change the Actual Close Date.")
            previous = self._connection.execute("""
                SELECT snapshot_id,version,owner_id_at_close,team_id_at_close
                FROM closure_attribution_history
                WHERE workspace_id=? AND deal_id=? ORDER BY version DESC LIMIT 1
            """,(replacement.workspace_id,replacement.deal_id)).fetchone()
            if previous is None or previous["version"] != expected_snapshot_version:
                raise PersistenceConflict("Closure snapshot version is stale; reload history before correcting.")
            if (previous["owner_id_at_close"] != audit_event.previous_owner_id or
                previous["team_id_at_close"] != audit_event.previous_team_id):
                raise PersistenceConflict("Audit event previous values do not match the current snapshot.")
            if (replacement.owner_id_at_close != audit_event.corrected_owner_id or
                replacement.team_id_at_close != audit_event.corrected_team_id):
                raise ValueError("Audit event corrected values must match the replacement snapshot.")
            new_version = previous["version"] + 1
            snapshot_id, audit_id = str(uuid.uuid4()), str(uuid.uuid4())
            recorded = datetime.now(timezone.utc).isoformat()
            self._connection.execute("""
                INSERT INTO closure_attribution_history
                (snapshot_id,workspace_id,deal_id,actual_close_date,owner_id_at_close,
                 team_id_at_close,version,recorded_at,idempotency_key,request_hash)
                VALUES(?,?,?,?,?,?,?,?,?,?)
            """,(snapshot_id,replacement.workspace_id,replacement.deal_id,
                 replacement.actual_close_date.isoformat(),replacement.owner_id_at_close,
                 replacement.team_id_at_close,new_version,recorded,key,digest))
            self._connection.execute("""
                INSERT INTO closure_attribution_audit
                (audit_id,workspace_id,deal_id,effective_close_date,corrected_at,actor_id,
                 reason,previous_snapshot_id,corrected_snapshot_id,idempotency_key,request_hash)
                VALUES(?,?,?,?,?,?,?,?,?,?,?)
            """,(audit_id,replacement.workspace_id,replacement.deal_id,
                 audit_event.effective_date.isoformat(),audit_event.corrected_at.isoformat(),
                 audit_event.actor_id,audit_event.reason,previous["snapshot_id"],
                 snapshot_id,key,digest))
            deal_version = deal["version"] + 1
            self._connection.execute("""
                UPDATE crm_deals SET owner_display=?,version=?
                WHERE workspace_id=? AND deal_id=? AND version=?
            """,(owner_display,deal_version,replacement.workspace_id,replacement.deal_id,expected_deal_version))
            self._connection.execute("""
                INSERT INTO persistence_commands
                (workspace_id,idempotency_key,request_hash,result_snapshot_id,command_type)
                VALUES(?,?,?,?, 'correct')
            """,(replacement.workspace_id,key,digest,snapshot_id))
            self._connection.commit()
            return PersistedClosure(replacement,new_version,snapshot_id,deal_version)
        except Exception:
            self._connection.rollback()
            raise

    def get_current_snapshot(self, workspace_id: str, deal_id: str) -> PersistedClosure | None:
        row = self._connection.execute("""
            SELECT h.*,d.version AS deal_version FROM closure_attribution_history h
            JOIN crm_deals d USING(workspace_id,deal_id)
            WHERE h.workspace_id=? AND h.deal_id=? ORDER BY h.version DESC LIMIT 1
        """,(workspace_id,deal_id)).fetchone()
        return self._snapshot_from_row(row) if row else None

    def list_current_snapshots(self, workspace_id: str) -> tuple[PersistedClosure, ...]:
        """Return one latest immutable attribution snapshot per Deal in a workspace."""
        rows = self._connection.execute("""
            SELECT h.*,d.version AS deal_version
            FROM closure_attribution_history h
            JOIN crm_deals d USING(workspace_id,deal_id)
            JOIN (
                SELECT workspace_id,deal_id,MAX(version) AS latest_version
                FROM closure_attribution_history
                WHERE workspace_id=?
                GROUP BY workspace_id,deal_id
            ) latest
              ON latest.workspace_id=h.workspace_id
             AND latest.deal_id=h.deal_id
             AND latest.latest_version=h.version
            ORDER BY h.deal_id
        """,(workspace_id,)).fetchall()
        return tuple(self._snapshot_from_row(row) for row in rows)

    def list_snapshot_history(self, workspace_id: str, deal_id: str) -> tuple[PersistedClosure, ...]:
        rows = self._connection.execute("""
            SELECT h.*,d.version AS deal_version FROM closure_attribution_history h
            JOIN crm_deals d USING(workspace_id,deal_id)
            WHERE h.workspace_id=? AND h.deal_id=? ORDER BY h.version
        """,(workspace_id,deal_id)).fetchall()
        return tuple(self._snapshot_from_row(row) for row in rows)

    def list_audit_events(self, workspace_id: str, deal_id: str) -> tuple[dict, ...]:
        rows = self._connection.execute("""
            SELECT * FROM closure_attribution_audit
            WHERE workspace_id=? AND deal_id=? ORDER BY corrected_at,audit_id
        """,(workspace_id,deal_id)).fetchall()
        return tuple(dict(row) for row in rows)

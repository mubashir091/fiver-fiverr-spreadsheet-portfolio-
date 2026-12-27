"""Transactional closure persistence, audit and idempotency tests."""
import sqlite3
import tempfile
import unittest
from datetime import date
from pathlib import Path

from core.attribution import AttributionCorrection, ClosureAttribution
from core.closure_persistence import (
    IdempotencyConflict, PersistenceConflict, SQLiteClosureAttributionRepository,
)


class TestClosurePersistence(unittest.TestCase):
    def setUp(self):
        self.repo = SQLiteClosureAttributionRepository()
        self.snapshot = ClosureAttribution("WS-1","D-1",date(2026,12,12),"OWN-1","TEAM-1")

    def tearDown(self):
        self.repo.close()

    def close(self, key="close-1"):
        return self.repo.close_deal(snapshot=self.snapshot,stage_category="won",
            owner_display="Alex",expected_deal_version=0,idempotency_key=key)

    def test_close_persists_deal_and_snapshot_atomically(self):
        saved = self.close()
        self.assertEqual(saved.version,1)
        self.assertEqual(saved.deal_version,1)
        self.assertEqual(self.repo.get_current_snapshot("WS-1","D-1").snapshot,self.snapshot)

    def test_close_is_idempotent_for_same_key_and_payload(self):
        first = self.close()
        replay = self.close()
        self.assertTrue(replay.replayed)
        self.assertEqual(first.snapshot_id,replay.snapshot_id)
        self.assertEqual(len(self.repo.list_snapshot_history("WS-1","D-1")),1)

    def test_idempotency_key_cannot_be_reused_for_different_payload(self):
        self.close()
        changed = ClosureAttribution("WS-1","D-1",date(2026,12,12),"OWN-2","TEAM-2")
        with self.assertRaises(IdempotencyConflict):
            self.repo.close_deal(snapshot=changed,stage_category="won",owner_display="Jamie",
                expected_deal_version=0,idempotency_key="close-1")

    def test_stale_deal_version_is_rejected_without_partial_snapshot(self):
        self.close()
        second = ClosureAttribution("WS-1","D-2",date(2026,12,12),"OWN-2","TEAM-2")
        with self.assertRaises(PersistenceConflict):
            self.repo.close_deal(snapshot=second,stage_category="won",owner_display="Jamie",
                expected_deal_version=9,idempotency_key="close-2")
        self.assertIsNone(self.repo.get_current_snapshot("WS-1","D-2"))

    def test_failed_transaction_rolls_back_deal_and_snapshot_together(self):
        self.repo._connection.execute("""
            CREATE TRIGGER fail_snapshot BEFORE INSERT ON closure_attribution_history
            BEGIN SELECT RAISE(ABORT,'forced snapshot failure'); END
        """)
        with self.assertRaises(sqlite3.IntegrityError):
            self.close()
        deal = self.repo._connection.execute(
            "SELECT 1 FROM crm_deals WHERE workspace_id='WS-1' AND deal_id='D-1'"
        ).fetchone()
        self.assertIsNone(deal)
        self.assertIsNone(self.repo.get_current_snapshot("WS-1","D-1"))

    def test_correction_appends_new_snapshot_and_audit_event(self):
        first = self.close()
        event = AttributionCorrection("WS-1","D-1",date(2026,12,13),date(2026,12,12),
            "OWN-1","OWN-2","TEAM-1","TEAM-2","USER-9","Approved correction")
        replacement = ClosureAttribution("WS-1","D-1",date(2026,12,12),"OWN-2","TEAM-2")
        second = self.repo.correct_attribution(replacement=replacement,audit_event=event,
            expected_snapshot_version=1,expected_deal_version=first.deal_version,owner_display="Jamie",
            idempotency_key="correct-1")
        history = self.repo.list_snapshot_history("WS-1","D-1")
        audit = self.repo.list_audit_events("WS-1","D-1")
        self.assertEqual([x.version for x in history],[1,2])
        self.assertEqual(history[0].snapshot.owner_id_at_close,"OWN-1")
        self.assertEqual(history[1].snapshot.owner_id_at_close,"OWN-2")
        self.assertEqual(len(audit),1)
        self.assertEqual(audit[0]["actor_id"],"USER-9")
        self.assertEqual(audit[0]["reason"],"Approved correction")
        self.assertEqual(self.repo._connection.execute("SELECT owner_display FROM crm_deals WHERE workspace_id=? AND deal_id=?", ("WS-1","D-1")).fetchone()[0],"Jamie")
        self.assertEqual(audit[0]["previous_snapshot_id"],first.snapshot_id)
        self.assertEqual(audit[0]["corrected_snapshot_id"],second.snapshot_id)

    def test_correction_is_idempotent_and_conflicting_replay_is_rejected(self):
        first = self.close()
        event = AttributionCorrection("WS-1","D-1",date(2026,12,13),date(2026,12,12),
            "OWN-1","OWN-2","TEAM-1","TEAM-2","USER-9","Approved correction")
        replacement = ClosureAttribution("WS-1","D-1",date(2026,12,12),"OWN-2","TEAM-2")
        args = dict(replacement=replacement,audit_event=event,expected_snapshot_version=1,
                    expected_deal_version=first.deal_version,owner_display="Jamie",idempotency_key="correct-1")
        saved = self.repo.correct_attribution(**args)
        replay = self.repo.correct_attribution(**args)
        self.assertTrue(replay.replayed)
        self.assertEqual(saved.snapshot_id,replay.snapshot_id)
        self.assertEqual(len(self.repo.list_snapshot_history("WS-1","D-1")),2)
        changed = AttributionCorrection("WS-1","D-1",date(2026,12,13),date(2026,12,12),
            "OWN-1","OWN-2","TEAM-1","TEAM-2","USER-8","Different actor")
        with self.assertRaises(IdempotencyConflict):
            self.repo.correct_attribution(**{**args,"audit_event":changed})

    def test_current_snapshot_feed_returns_latest_corrected_version_only(self):
        first = self.close()
        event = AttributionCorrection("WS-1","D-1",date(2026,12,13),date(2026,12,12),
            "OWN-1","OWN-2","TEAM-1","TEAM-2","USER-9","Approved correction")
        replacement = ClosureAttribution("WS-1","D-1",date(2026,12,12),"OWN-2","TEAM-2")
        self.repo.correct_attribution(replacement=replacement,audit_event=event,
            expected_snapshot_version=1,expected_deal_version=first.deal_version,
            owner_display="Jamie",idempotency_key="latest-feed")
        current = self.repo.list_current_snapshots("WS-1")
        self.assertEqual(len(current),1)
        self.assertEqual(current[0].version,2)
        self.assertEqual(current[0].snapshot.owner_id_at_close,"OWN-2")

    def test_correction_snapshot_and_audit_are_atomic(self):
        first = self.close()
        self.repo._connection.execute("""
            CREATE TRIGGER fail_audit BEFORE INSERT ON closure_attribution_audit
            BEGIN SELECT RAISE(ABORT,'forced audit failure'); END
        """)
        event = AttributionCorrection("WS-1","D-1",date(2026,12,13),date(2026,12,12),
            "OWN-1","OWN-2","TEAM-1","TEAM-2","USER-9","Approved correction")
        replacement = ClosureAttribution("WS-1","D-1",date(2026,12,12),"OWN-2","TEAM-2")
        with self.assertRaises(sqlite3.IntegrityError):
            self.repo.correct_attribution(replacement=replacement,audit_event=event,
                expected_snapshot_version=1,expected_deal_version=first.deal_version,
                owner_display="Jamie",idempotency_key="rollback-correction")
        self.assertEqual(len(self.repo.list_snapshot_history("WS-1","D-1")),1)
        self.assertEqual(self.repo.list_audit_events("WS-1","D-1"),())
        self.assertEqual(self.repo._connection.execute(
            "SELECT version FROM crm_deals WHERE workspace_id=? AND deal_id=?",("WS-1","D-1")
        ).fetchone()[0],1)

    def test_snapshot_and_audit_rows_cannot_be_updated_or_deleted(self):
        first = self.close()
        event = AttributionCorrection("WS-1","D-1",date(2026,12,13),date(2026,12,12),
            "OWN-1","OWN-2","TEAM-1","TEAM-2","USER-9","Approved correction")
        replacement = ClosureAttribution("WS-1","D-1",date(2026,12,12),"OWN-2","TEAM-2")
        self.repo.correct_attribution(replacement=replacement,audit_event=event,
            expected_snapshot_version=1,expected_deal_version=first.deal_version,
            owner_display="Jamie",idempotency_key="immutable-audit")
        with self.assertRaises(sqlite3.IntegrityError):
            self.repo._connection.execute("UPDATE closure_attribution_history SET owner_id_at_close='OWN-X'")
        with self.assertRaises(sqlite3.IntegrityError):
            self.repo._connection.execute("DELETE FROM closure_attribution_history")
        with self.assertRaises(sqlite3.IntegrityError):
            self.repo._connection.execute("UPDATE closure_attribution_audit SET reason='changed'")
        with self.assertRaises(sqlite3.IntegrityError):
            self.repo._connection.execute("DELETE FROM closure_attribution_audit")

    def test_two_connections_cannot_both_close_same_deal_version(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "shared.sqlite"
            one = SQLiteClosureAttributionRepository(path)
            two = SQLiteClosureAttributionRepository(path)
            try:
                one.close_deal(snapshot=self.snapshot,stage_category="won",owner_display="Alex",
                    expected_deal_version=0,idempotency_key="parallel-one")
                with self.assertRaises(PersistenceConflict):
                    two.close_deal(snapshot=self.snapshot,stage_category="won",owner_display="Alex",
                        expected_deal_version=0,idempotency_key="parallel-two")
                self.assertEqual(len(two.list_snapshot_history("WS-1","D-1")),1)
            finally:
                one.close()
                two.close()


if __name__ == "__main__":
    unittest.main()

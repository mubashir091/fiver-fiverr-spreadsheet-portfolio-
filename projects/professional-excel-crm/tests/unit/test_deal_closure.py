"""Tests for controlled Deal closure attribution preparation."""
import unittest
from datetime import date

from core.attribution import ClosureAttribution
from core.deal_closure import prepare_deal_closure


class TestDealClosureWorkflow(unittest.TestCase):
    def setUp(self):
        self.workspace = "WS-01"
        self.stages = [
            {"Stage Key": "discovery", "Stage Name": "Discovery", "Stage Category": "Open"},
            {"Stage Key": "qualified", "Stage Name": "Qualified", "Stage Category": "Open"},
            {"Stage Key": "closed_won", "Stage Name": "Closed Won", "Stage Category": "Won"},
            {"Stage Key": "closed_lost", "Stage Name": "Closed Lost", "Stage Category": "Lost"},
        ]
        self.owners = [
            {"Owner ID": "OWN-001", "Owner Name": "Alex Morgan", "Active Status": "Active",
             "Start Date": "2025-01-01", "End Date": ""},
            {"Owner ID": "OWN-002", "Owner Name": "Jamie Lee", "Active Status": "Inactive",
             "Start Date": "2025-01-01", "End Date": ""},
        ]
        self.teams = [
            {"Team ID": "TEAM-01", "Team Name": "North", "Active Status": "Active"},
            {"Team ID": "TEAM-02", "Team Name": "South", "Active Status": "Inactive"},
        ]
        self.memberships = [
            {"Owner ID": "OWN-001", "Team ID": "TEAM-01",
             "Effective From": "2025-01-01", "Effective To": ""},
            {"Owner ID": "OWN-002", "Team ID": "TEAM-02",
             "Effective From": "2025-01-01", "Effective To": ""},
        ]
        self.open_deal = {
            "Deal ID": "DEAL-0001", "Deal Name": "Website renewal",
            "Deal Owner": "Alex Morgan", "Deal Stage": "Discovery",
            "Date Created": "2026-10-01", "Expected Close Date": "2026-12-30",
            "Actual Close Date": "", "Lost Reason": "",
        }
        self.closed_won = {
            **self.open_deal, "Deal Stage": "Closed Won",
            "Actual Close Date": "2026-12-12",
        }
        self.closed_lost = {
            **self.open_deal, "Deal Stage": "Closed Lost",
            "Actual Close Date": "2026-12-12", "Lost Reason": "Other",
        }

    def prepare(self, deal, **kwargs):
        return prepare_deal_closure(
            deal,
            workspace_id=kwargs.pop("workspace_id", self.workspace),
            stage_settings=kwargs.pop("stage_settings", self.stages),
            owners=kwargs.pop("owners", self.owners),
            teams=kwargs.pop("teams", self.teams),
            memberships=kwargs.pop("memberships", self.memberships),
            **kwargs,
        )

    def snapshot(self, owner="OWN-001", team="TEAM-01", close_date=date(2026, 12, 12)):
        return ClosureAttribution(self.workspace, "DEAL-0001", close_date, owner, team)

    def test_open_deal_requires_no_snapshot(self):
        result = self.prepare(self.open_deal)
        self.assertTrue(result.is_valid)
        self.assertEqual(result.action, "no_snapshot_required")
        self.assertIsNone(result.snapshot)
        self.assertFalse(result.requires_persistence)

    def test_open_to_closed_won_creates_owner_and_team_snapshot(self):
        result = self.prepare(self.closed_won, existing_deal=self.open_deal)
        self.assertTrue(result.is_valid)
        self.assertEqual(result.action, "create_snapshot")
        self.assertEqual(result.snapshot.owner_id_at_close, "OWN-001")
        self.assertEqual(result.snapshot.team_id_at_close, "TEAM-01")
        self.assertEqual(result.snapshot.actual_close_date, date(2026, 12, 12))
        self.assertTrue(result.requires_persistence)

    def test_closed_lost_creates_snapshot_only_with_actual_date_and_reason(self):
        result = self.prepare(self.closed_lost)
        self.assertTrue(result.is_valid)
        self.assertEqual(result.action, "create_snapshot")
        self.assertEqual(result.snapshot.owner_id_at_close, "OWN-001")

    def test_closed_lost_without_reason_is_blocked(self):
        deal = {**self.closed_lost, "Lost Reason": ""}
        result = self.prepare(deal)
        self.assertFalse(result.is_valid)
        self.assertIn("requires a Lost Reason", result.issues[0])

    def test_closed_won_with_lost_reason_is_blocked(self):
        deal = {**self.closed_won, "Lost Reason": "Other"}
        result = self.prepare(deal)
        self.assertFalse(result.is_valid)
        self.assertIn("must not have a Lost Reason", result.issues[0])

    def test_open_deal_requires_expected_close_date_and_no_closure_fields(self):
        cases = (
            ({**self.open_deal, "Expected Close Date": ""}, "Expected Close Date"),
            ({**self.open_deal, "Actual Close Date": "2026-12-12"}, "Actual Close Date"),
            ({**self.open_deal, "Lost Reason": "Other"}, "Lost Reason"),
        )
        for deal, expected in cases:
            with self.subTest(expected=expected):
                result = self.prepare(deal)
                self.assertFalse(result.is_valid)
                self.assertIn(expected, result.issues[0])

    def test_unassigned_closed_deal_is_preserved_but_warned(self):
        deal = {**self.closed_won, "Deal Owner": ""}
        result = self.prepare(deal)
        self.assertTrue(result.is_valid)
        self.assertIsNone(result.snapshot.owner_id_at_close)
        self.assertIsNone(result.snapshot.team_id_at_close)
        self.assertTrue(any("Deal Owner is blank" in warning for warning in result.warnings))

    def test_missing_team_membership_keeps_individual_attribution(self):
        result = self.prepare(self.closed_won, memberships=[])
        self.assertTrue(result.is_valid)
        self.assertEqual(result.snapshot.owner_id_at_close, "OWN-001")
        self.assertIsNone(result.snapshot.team_id_at_close)
        self.assertTrue(any("no primary team" in warning for warning in result.warnings))

    def test_unchanged_closed_deal_reuses_exactly_one_existing_snapshot(self):
        old = self.snapshot()
        result = self.prepare(
            self.closed_won,
            existing_deal=self.closed_won,
            closure_snapshots=[old],
        )
        self.assertTrue(result.is_valid)
        self.assertEqual(result.action, "reuse_snapshot")
        self.assertIs(result.snapshot, old)
        self.assertFalse(result.requires_persistence)

    def test_same_stable_owner_id_reuses_snapshot_even_if_display_value_changes(self):
        old = self.snapshot()
        existing = {**self.closed_won, "Deal Owner": "Alex Morgan"}
        proposed = {**self.closed_won, "Deal Owner": "OWN-001"}
        result = self.prepare(
            proposed, existing_deal=existing, closure_snapshots=[old],
        )
        self.assertEqual(result.action, "reuse_snapshot")
        self.assertIs(result.snapshot, old)

    def test_owner_change_requires_reason_actor_and_correction_date(self):
        old = self.snapshot()
        proposed = {**self.closed_won, "Deal Owner": "Jamie Lee"}
        missing_reason = self.prepare(
            proposed, existing_deal=self.closed_won, closure_snapshots=[old],
            actor_id="USER-01", corrected_at=date(2026, 12, 13),
        )
        self.assertFalse(missing_reason.is_valid)
        self.assertIn("reason is required", missing_reason.issues[0])

        missing_actor = self.prepare(
            proposed, existing_deal=self.closed_won, closure_snapshots=[old],
            correction_reason="Correct owner", corrected_at=date(2026, 12, 13),
        )
        self.assertFalse(missing_actor.is_valid)
        self.assertIn("authenticated actor ID is required", missing_actor.issues[0])

        missing_date = self.prepare(
            proposed, existing_deal=self.closed_won, closure_snapshots=[old],
            correction_reason="Correct owner", actor_id="USER-01",
        )
        self.assertFalse(missing_date.is_valid)
        self.assertIn("correction date is required", missing_date.issues[0])

    def test_owner_correction_returns_new_snapshot_and_audit_event_without_mutating_old(self):
        old = self.snapshot()
        proposed = {**self.closed_won, "Deal Owner": "Jamie Lee"}
        result = self.prepare(
            proposed, existing_deal=self.closed_won, closure_snapshots=[old],
            correction_reason="Owner was assigned incorrectly",
            actor_id="USER-01", corrected_at=date(2026, 12, 13),
        )
        self.assertTrue(result.is_valid)
        self.assertEqual(result.action, "correct_snapshot")
        self.assertEqual(result.snapshot.owner_id_at_close, "OWN-002")
        self.assertEqual(result.snapshot.team_id_at_close, "TEAM-02")
        self.assertEqual(result.audit_event.previous_owner_id, "OWN-001")
        self.assertEqual(result.audit_event.corrected_owner_id, "OWN-002")
        self.assertEqual(result.audit_event.actor_id, "USER-01")
        self.assertEqual(old.owner_id_at_close, "OWN-001")
        self.assertTrue(result.requires_persistence)

    def test_missing_or_duplicate_snapshot_blocks_closed_deal_update(self):
        no_snapshot = self.prepare(
            self.closed_won, existing_deal=self.closed_won, closure_snapshots=[],
        )
        duplicate = self.prepare(
            self.closed_won, existing_deal=self.closed_won,
            closure_snapshots=[self.snapshot(), self.snapshot()],
        )
        self.assertFalse(no_snapshot.is_valid)
        self.assertFalse(duplicate.is_valid)
        self.assertIn("exactly one existing attribution snapshot", no_snapshot.issues[0])
        self.assertIn("exactly one existing attribution snapshot", duplicate.issues[0])

    def test_closed_deal_cannot_be_reopened_or_change_outcome_automatically(self):
        old = self.snapshot()
        reopened = {
            **self.open_deal, "Deal Stage": "Discovery",
            "Expected Close Date": "2027-01-31",
        }
        result = self.prepare(
            reopened, existing_deal=self.closed_won, closure_snapshots=[old],
        )
        self.assertFalse(result.is_valid)
        self.assertIn("cannot be reopened", result.issues[0])

        changed_outcome = {**self.closed_lost}
        result = self.prepare(
            changed_outcome, existing_deal=self.closed_won, closure_snapshots=[old],
        )
        self.assertFalse(result.is_valid)
        self.assertIn("outcome-correction workflow", result.issues[0])

    def test_actual_close_date_change_is_blocked_until_audited_date_correction_exists(self):
        old = self.snapshot()
        proposed = {**self.closed_won, "Actual Close Date": "2026-12-13"}
        result = self.prepare(
            proposed, existing_deal=self.closed_won, closure_snapshots=[old],
        )
        self.assertFalse(result.is_valid)
        self.assertIn("date-correction workflow", result.issues[0])
        self.assertEqual(old.actual_close_date, date(2026, 12, 12))

    def test_deal_id_workspace_and_stage_configuration_are_required(self):
        missing_id = self.prepare({**self.closed_won, "Deal ID": ""})
        missing_workspace = self.prepare(self.closed_won, workspace_id="")
        unknown_stage = self.prepare({**self.open_deal, "Deal Stage": "Unknown"})
        self.assertFalse(missing_id.is_valid)
        self.assertFalse(missing_workspace.is_valid)
        self.assertFalse(unknown_stage.is_valid)
        self.assertIn("Workspace ID and Deal ID", missing_id.issues[0])
        self.assertIn("Workspace ID and Deal ID", missing_workspace.issues[0])
        self.assertIn("missing from Settings", unknown_stage.issues[0])

    def test_update_cannot_change_immutable_deal_id(self):
        proposed = {**self.open_deal, "Deal ID": "DEAL-0002"}
        result = self.prepare(proposed, existing_deal=self.open_deal)
        self.assertFalse(result.is_valid)
        self.assertIn("immutable Deal ID", result.issues[0])


if __name__ == "__main__":
    unittest.main()

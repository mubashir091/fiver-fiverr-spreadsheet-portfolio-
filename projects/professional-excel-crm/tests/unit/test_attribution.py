"""Regression tests for stable owner/team identity and closure attribution."""
import unittest
from datetime import date

from core.attribution import (
    ClosureAttribution,
    build_closure_attribution_snapshot,
    build_membership_correction_event,
    correct_closure_attribution,
    matches_target_attribution,
    primary_team_on_date,
    resolve_owner_id,
    resolve_team_id,
    validate_identity_configuration,
)


class TestIdentityConfiguration(unittest.TestCase):
    def setUp(self):
        self.owners = [
            {"Owner ID": "OWN-001", "Owner Name": "Alex Morgan",
             "Active Status": "Active", "Start Date": "2025-01-01", "End Date": ""},
            {"Owner ID": "OWN-002", "Owner Name": "Jamie Lee",
             "Active Status": "Active", "Start Date": "2025-01-01", "End Date": ""},
        ]
        self.teams = [
            {"Team ID": "TEAM-01", "Team Name": "North",
             "Active Status": "Active", "Start Date": "", "End Date": ""},
            {"Team ID": "TEAM-02", "Team Name": "South",
             "Active Status": "Active", "Start Date": "", "End Date": ""},
        ]
        self.memberships = [
            {"Owner ID": "OWN-001", "Team ID": "TEAM-01",
             "Effective From": "2025-01-01", "Effective To": "2026-06-30"},
            {"Owner ID": "OWN-001", "Team ID": "TEAM-02",
             "Effective From": "2026-07-01", "Effective To": ""},
            {"Owner ID": "OWN-002", "Team ID": "TEAM-02",
             "Effective From": "2025-01-01", "Effective To": ""},
        ]

    def test_valid_owner_team_and_membership_configuration_passes(self):
        self.assertEqual(validate_identity_configuration(
            self.owners, self.teams, self.memberships
        ), ())

    def test_duplicate_owner_and_team_ids_are_reported(self):
        owners = self.owners + [dict(self.owners[0])]
        teams = self.teams + [dict(self.teams[0])]
        issues = validate_identity_configuration(owners, teams, self.memberships)
        self.assertTrue(any("Owner ID" in issue and "duplicated" in issue for issue in issues))
        self.assertTrue(any("Team ID" in issue and "duplicated" in issue for issue in issues))

    def test_unknown_membership_references_and_invalid_dates_are_reported(self):
        memberships = [{
            "Owner ID": "UNKNOWN", "Team ID": "UNKNOWN-TEAM",
            "Effective From": "not-a-date", "Effective To": "2025-01-01",
        }]
        issues = validate_identity_configuration(self.owners, self.teams, memberships)
        self.assertTrue(any("unknown Owner ID" in issue for issue in issues))
        self.assertTrue(any("unknown Team ID" in issue for issue in issues))
        self.assertTrue(any("valid date" in issue for issue in issues))

    def test_overlapping_inclusive_membership_ranges_are_rejected(self):
        memberships = [
            {"Owner ID": "OWN-001", "Team ID": "TEAM-01",
             "Effective From": "2025-01-01", "Effective To": "2026-07-01"},
            {"Owner ID": "OWN-001", "Team ID": "TEAM-02",
             "Effective From": "2026-07-01", "Effective To": ""},
        ]
        issues = validate_identity_configuration(self.owners, self.teams, memberships)
        self.assertTrue(any("overlapping primary-team membership" in issue for issue in issues))

    def test_open_ended_membership_prevents_later_overlapping_membership(self):
        memberships = [
            {"Owner ID": "OWN-001", "Team ID": "TEAM-01",
             "Effective From": "2025-01-01", "Effective To": ""},
            {"Owner ID": "OWN-001", "Team ID": "TEAM-02",
             "Effective From": "2026-01-01", "Effective To": ""},
        ]
        issues = validate_identity_configuration(self.owners, self.teams, memberships)
        self.assertTrue(any("overlapping primary-team membership" in issue for issue in issues))


class TestIdentityResolution(unittest.TestCase):
    def setUp(self):
        self.owners = [
            {"Owner ID": "OWN-001", "Owner Name": "Alex Morgan",
             "Active Status": "Active", "Start Date": "2025-01-01", "End Date": ""},
            {"Owner ID": "OWN-002", "Owner Name": "Jamie Lee",
             "Active Status": "Inactive", "Start Date": "2024-01-01", "End Date": "2025-12-31"},
        ]
        self.teams = [
            {"Team ID": "TEAM-01", "Team Name": "North", "Active Status": "Active"},
            {"Team ID": "TEAM-02", "Team Name": "North", "Active Status": "Active"},
        ]

    def test_owner_resolves_by_stable_id_or_unique_display_name(self):
        by_id, issue_id = resolve_owner_id(
            "OWN-001", self.owners, as_of=date(2026, 12, 12)
        )
        by_name, issue_name = resolve_owner_id(
            "Alex Morgan", self.owners, as_of=date(2026, 12, 12)
        )
        self.assertEqual(by_id, "OWN-001")
        self.assertEqual(by_name, "OWN-001")
        self.assertIsNone(issue_id)
        self.assertIsNone(issue_name)

    def test_duplicate_owner_display_names_are_ambiguous_not_guessed(self):
        owners = self.owners + [{
            "Owner ID": "OWN-003", "Owner Name": "Alex Morgan",
            "Active Status": "Active", "Start Date": "2025-01-01", "End Date": "",
        }]
        owner_id, issue = resolve_owner_id(
            "Alex Morgan", owners, as_of=date(2026, 12, 12)
        )
        self.assertIsNone(owner_id)
        self.assertIn("ambiguous", issue)

    def test_inactive_owner_is_blocked_for_new_assignment_but_can_resolve_historically(self):
        blocked, issue = resolve_owner_id(
            "OWN-002", self.owners, as_of=date(2025, 6, 1), require_active=True
        )
        historical, historical_issue = resolve_owner_id(
            "OWN-002", self.owners, as_of=date(2025, 6, 1), require_active=False
        )
        self.assertIsNone(blocked)
        self.assertIn("inactive", issue)
        self.assertEqual(historical, "OWN-002")
        self.assertIsNone(historical_issue)

    def test_owner_effective_dates_are_enforced(self):
        owner_id, issue = resolve_owner_id(
            "OWN-002", self.owners, as_of=date(2026, 1, 1), require_active=False
        )
        self.assertIsNone(owner_id)
        self.assertIn("no longer effective", issue)

    def test_duplicate_team_display_names_are_ambiguous(self):
        team_id, issue = resolve_team_id("North", self.teams)
        self.assertIsNone(team_id)
        self.assertIn("ambiguous", issue)

    def test_membership_is_resolved_using_inclusive_effective_dates(self):
        membership = [
            {"Owner ID": "OWN-001", "Team ID": "TEAM-01",
             "Effective From": "2025-01-01", "Effective To": "2026-06-30"},
            {"Owner ID": "OWN-001", "Team ID": "TEAM-02",
             "Effective From": "2026-07-01", "Effective To": ""},
        ]
        self.assertEqual(primary_team_on_date(
            "OWN-001", date(2026, 6, 30), membership
        ), ("TEAM-01", None))
        self.assertEqual(primary_team_on_date(
            "OWN-001", date(2026, 7, 1), membership
        ), ("TEAM-02", None))

    def test_overlapping_membership_is_not_silently_resolved(self):
        membership = [
            {"Owner ID": "OWN-001", "Team ID": "TEAM-01",
             "Effective From": "2025-01-01", "Effective To": ""},
            {"Owner ID": "OWN-001", "Team ID": "TEAM-02",
             "Effective From": "2026-01-01", "Effective To": ""},
        ]
        team_id, issue = primary_team_on_date(
            "OWN-001", date(2026, 6, 1), membership
        )
        self.assertIsNone(team_id)
        self.assertIn("overlapping", issue)


class TestHistoricalClosureAttribution(unittest.TestCase):
    def setUp(self):
        self.owners = [
            {"Owner ID": "OWN-001", "Owner Name": "Alex Morgan",
             "Active Status": "Active", "Start Date": "2025-01-01", "End Date": ""},
            {"Owner ID": "OWN-002", "Owner Name": "Jamie Lee",
             "Active Status": "Active", "Start Date": "2025-01-01", "End Date": ""},
        ]
        self.teams = [
            {"Team ID": "TEAM-01", "Team Name": "North", "Active Status": "Active"},
            {"Team ID": "TEAM-02", "Team Name": "South", "Active Status": "Active"},
        ]
        self.memberships = [
            {"Owner ID": "OWN-001", "Team ID": "TEAM-01",
             "Effective From": "2025-01-01", "Effective To": "2026-06-30"},
            {"Owner ID": "OWN-001", "Team ID": "TEAM-02",
             "Effective From": "2026-07-01", "Effective To": ""},
            {"Owner ID": "OWN-002", "Team ID": "TEAM-02",
             "Effective From": "2025-01-01", "Effective To": ""},
        ]

    def test_closure_snapshot_captures_owner_and_team_on_actual_close_date(self):
        result = build_closure_attribution_snapshot(
            workspace_id="WS-01", deal_id="DEAL-100",
            deal_owner="Alex Morgan", actual_close_date="2026-06-30",
            owners=self.owners, teams=self.teams, memberships=self.memberships,
        )
        self.assertIsNotNone(result.snapshot)
        self.assertEqual(result.snapshot.owner_id_at_close, "OWN-001")
        self.assertEqual(result.snapshot.team_id_at_close, "TEAM-01")
        self.assertEqual(result.snapshot.actual_close_date, date(2026, 6, 30))
        self.assertEqual(result.issues, ())
        self.assertEqual(result.warnings, ())

    def test_later_team_transfer_does_not_change_existing_snapshot(self):
        result = build_closure_attribution_snapshot(
            workspace_id="WS-01", deal_id="DEAL-100",
            deal_owner="OWN-001", actual_close_date="2026-06-30",
            owners=self.owners, teams=self.teams, memberships=self.memberships,
        )
        self.assertEqual(result.snapshot.team_id_at_close, "TEAM-01")
        self.assertEqual(primary_team_on_date(
            "OWN-001", date(2026, 12, 12), self.memberships
        )[0], "TEAM-02")
        self.assertEqual(result.snapshot.team_id_at_close, "TEAM-01")

    def test_unassigned_deal_is_preserved_but_warned_and_not_attributed(self):
        result = build_closure_attribution_snapshot(
            workspace_id="WS-01", deal_id="DEAL-101",
            deal_owner="", actual_close_date="2026-06-30",
            owners=self.owners, teams=self.teams, memberships=self.memberships,
        )
        self.assertIsNone(result.snapshot.owner_id_at_close)
        self.assertTrue(result.warnings)
        self.assertFalse(matches_target_attribution(
            result.snapshot, target_workspace_id="WS-01",
            target_scope="Individual", target_owner_id="OWN-001",
        ))

    def test_missing_membership_keeps_individual_attribution_but_not_team_attribution(self):
        result = build_closure_attribution_snapshot(
            workspace_id="WS-01", deal_id="DEAL-102",
            deal_owner="OWN-003", actual_close_date="2025-01-01",
            owners=self.owners + [{
                "Owner ID": "OWN-003", "Owner Name": "Taylor Quinn",
                "Active Status": "Active", "Start Date": "2024-01-01", "End Date": "",
            }], teams=self.teams, memberships=self.memberships,
        )
        self.assertEqual(result.snapshot.owner_id_at_close, "OWN-003")
        self.assertIsNone(result.snapshot.team_id_at_close)
        self.assertTrue(result.warnings)
        self.assertTrue(matches_target_attribution(
            result.snapshot, target_workspace_id="WS-01",
            target_scope="Individual", target_owner_id="OWN-003",
        ))
        self.assertFalse(matches_target_attribution(
            result.snapshot, target_workspace_id="WS-01",
            target_scope="Team", target_owner_id="TEAM-01",
        ))

    def test_target_matching_requires_workspace_and_stable_ids(self):
        snapshot = ClosureAttribution(
            "WS-01", "DEAL-100", date(2026, 6, 30), "OWN-001", "TEAM-01"
        )
        self.assertTrue(matches_target_attribution(
            snapshot, target_workspace_id="WS-01",
            target_scope="Individual", target_owner_id="OWN-001",
        ))
        self.assertFalse(matches_target_attribution(
            snapshot, target_workspace_id="WS-02",
            target_scope="Individual", target_owner_id="OWN-001",
        ))
        self.assertFalse(matches_target_attribution(
            snapshot, target_workspace_id="WS-01",
            target_scope="Individual", target_owner_id="Alex Morgan",
        ))

    def test_owner_correction_preserves_old_snapshot_and_creates_audit_event(self):
        original = ClosureAttribution(
            "WS-01", "DEAL-100", date(2026, 6, 30), "OWN-001", "TEAM-01"
        )
        corrected = correct_closure_attribution(
            original, corrected_owner="OWN-002", reason="Approved ownership correction",
            corrected_at=date(2026, 12, 12), actor_id="USER-7", owners=self.owners, teams=self.teams,
            memberships=self.memberships,
        )
        self.assertEqual(original.owner_id_at_close, "OWN-001")
        self.assertEqual(original.team_id_at_close, "TEAM-01")
        self.assertEqual(corrected.snapshot.owner_id_at_close, "OWN-002")
        self.assertEqual(corrected.snapshot.team_id_at_close, "TEAM-02")
        self.assertEqual(corrected.audit_event.previous_owner_id, "OWN-001")
        self.assertEqual(corrected.audit_event.corrected_owner_id, "OWN-002")
        self.assertEqual(corrected.audit_event.previous_team_id, "TEAM-01")
        self.assertEqual(corrected.audit_event.corrected_team_id, "TEAM-02")
        self.assertEqual(corrected.audit_event.effective_date, date(2026, 6, 30))
        self.assertEqual(corrected.audit_event.corrected_at, date(2026, 12, 12))
        self.assertEqual(corrected.audit_event.actor_id, "USER-7")
        self.assertEqual(corrected.audit_event.reason, "Approved ownership correction")

    def test_owner_correction_requires_reason_and_does_not_create_audit_event(self):
        original = ClosureAttribution(
            "WS-01", "DEAL-100", date(2026, 6, 30), "OWN-001", "TEAM-01"
        )
        result = correct_closure_attribution(
            original, corrected_owner="OWN-002", reason="",
            corrected_at=date(2026, 12, 12), actor_id="USER-7", owners=self.owners, teams=self.teams,
            memberships=self.memberships,
        )
        self.assertIsNone(result.snapshot)
        self.assertIsNone(result.audit_event)
        self.assertTrue(result.issues)


if __name__ == "__main__":
    unittest.main()


class TestMembershipCorrectionAudit(unittest.TestCase):
    def test_membership_correction_preserves_old_and_new_history_values(self):
        previous = {
            "Owner ID": "OWN-001", "Team ID": "TEAM-01",
            "Effective From": "2025-01-01", "Effective To": "2026-06-30",
        }
        corrected = {
            "Owner ID": "OWN-001", "Team ID": "TEAM-02",
            "Effective From": "2025-01-01", "Effective To": "2026-06-30",
        }
        event, issues = build_membership_correction_event(
            workspace_id="WS-01", previous_membership=previous,
            corrected_membership=corrected, corrected_at=date(2026, 12, 12),
            actor_id="USER-7", reason="Approved team-history correction",
        )
        self.assertEqual(issues, ())
        self.assertEqual(event.owner_id, "OWN-001")
        self.assertEqual(event.previous_team_id, "TEAM-01")
        self.assertEqual(event.corrected_team_id, "TEAM-02")
        self.assertEqual(event.previous_effective_from, date(2025, 1, 1))
        self.assertEqual(event.corrected_effective_from, date(2025, 1, 1))
        self.assertEqual(event.previous_effective_to, date(2026, 6, 30))
        self.assertEqual(event.corrected_effective_to, date(2026, 6, 30))
        self.assertEqual(event.corrected_at, date(2026, 12, 12))
        self.assertEqual(event.actor_id, "USER-7")
        self.assertEqual(event.reason, "Approved team-history correction")
        self.assertEqual(previous["Team ID"], "TEAM-01")

    def test_membership_correction_rejects_owner_change_or_missing_reason(self):
        previous = {
            "Owner ID": "OWN-001", "Team ID": "TEAM-01",
            "Effective From": "2025-01-01", "Effective To": "",
        }
        changed_owner = {
            "Owner ID": "OWN-002", "Team ID": "TEAM-02",
            "Effective From": "2025-01-01", "Effective To": "",
        }
        event, issues = build_membership_correction_event(
            workspace_id="WS-01", previous_membership=previous,
            corrected_membership=changed_owner, corrected_at=date(2026, 12, 12),
            actor_id="USER-7", reason="Correction",
        )
        self.assertIsNone(event)
        self.assertTrue(issues)

        corrected = {
            "Owner ID": "OWN-001", "Team ID": "TEAM-02",
            "Effective From": "2025-01-01", "Effective To": "",
        }
        event, issues = build_membership_correction_event(
            workspace_id="WS-01", previous_membership=previous,
            corrected_membership=corrected, corrected_at=date(2026, 12, 12),
            actor_id="USER-7", reason="",
        )
        self.assertIsNone(event)
        self.assertIn("reason is required", issues[0])

    def test_membership_correction_requires_authenticated_actor(self):
        previous = {
            "Owner ID": "OWN-001", "Team ID": "TEAM-01",
            "Effective From": "2025-01-01", "Effective To": "",
        }
        corrected = {
            "Owner ID": "OWN-001", "Team ID": "TEAM-02",
            "Effective From": "2025-01-01", "Effective To": "",
        }
        event, issues = build_membership_correction_event(
            workspace_id="WS-01", previous_membership=previous,
            corrected_membership=corrected, corrected_at=date(2026, 12, 12),
            actor_id="", reason="Approved correction",
        )
        self.assertIsNone(event)
        self.assertIn("actor ID is required", issues[0])


if __name__ == "__main__":
    unittest.main()

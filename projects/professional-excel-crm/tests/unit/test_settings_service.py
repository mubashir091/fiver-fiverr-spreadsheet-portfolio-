"""Tests for the first Settings service stage: options and stable identities."""
import unittest

from core.settings import (
    OwnerIdentity,
    SettingsOption,
    TeamIdentity,
    TeamMembership,
    validate_identity_configuration_change,
    validate_option_table,
    validate_option_table_change,
    validate_workspace_identity_configuration,
)


class TestConfigurableOptionTables(unittest.TestCase):
    def setUp(self):
        self.options = [
            SettingsOption("inbound", "Inbound", True, 1),
            SettingsOption("referral", "Referral", True, 2),
            SettingsOption("legacy", "Legacy Source", False, 3),
        ]

    def test_valid_options_and_extra_flags_pass(self):
        rows = [
            {"key": "call", "label": "Call", "active": True, "display_order": 1,
             "Counts as Last Contact": True},
            {"key": "email", "label": "Email", "active": True, "display_order": 2,
             "Counts as Last Contact": True},
        ]
        self.assertEqual(validate_option_table(rows, group_name="Activity Types"), ())

    def test_duplicate_keys_labels_and_display_orders_are_reported(self):
        rows = [
            {"key": "call", "label": "Call", "active": True, "display_order": 1},
            {"key": "CALL", "label": "Call", "active": True, "display_order": 1},
        ]
        issues = validate_option_table(rows, group_name="Activity Types")
        self.assertTrue(any("duplicate stable key" in issue for issue in issues))
        self.assertTrue(any("duplicate display label" in issue for issue in issues))
        self.assertTrue(any("duplicate Display Order" in issue for issue in issues))

    def test_missing_or_invalid_fields_are_reported(self):
        issues = validate_option_table(
            [{"key": "", "label": "", "active": "maybe", "display_order": 0}],
            group_name="Lead Sources",
        )
        self.assertTrue(any("stable option key" in issue for issue in issues))
        self.assertTrue(any("display label" in issue for issue in issues))
        self.assertTrue(any("Active or Inactive" in issue for issue in issues))
        self.assertTrue(any("positive whole number" in issue for issue in issues))

    def test_required_semantic_option_must_exist_and_remain_active(self):
        issues = validate_option_table(
            [{"key": "converted", "label": "Converted", "active": False, "display_order": 1}],
            group_name="Lead Status",
            required_active_keys=("converted", "lost"),
        )
        self.assertTrue(any("must remain active" in issue for issue in issues))
        self.assertTrue(any("must retain required option key 'lost'" in issue for issue in issues))

    def test_inactive_historical_options_are_valid(self):
        self.assertEqual(validate_option_table(
            self.options, group_name="Lead Sources"
        ), ())

    def test_option_rename_is_allowed_but_historical_key_deletion_is_blocked(self):
        renamed = [
            SettingsOption("inbound", "Website", True, 1),
            SettingsOption("referral", "Partner Referral", True, 2),
            SettingsOption("legacy", "Legacy Source", False, 3),
        ]
        self.assertEqual(validate_option_table_change(
            self.options, renamed, group_name="Lead Sources"
        ), ())
        issues = validate_option_table_change(
            self.options, renamed[:2], group_name="Lead Sources"
        )
        self.assertTrue(any("cannot delete historical option key 'legacy'" in issue for issue in issues))


class TestWorkspaceIdentityConfiguration(unittest.TestCase):
    def setUp(self):
        self.owners = [
            OwnerIdentity("WS-1", "OWN-001", "Alex Morgan", "Active", "2025-01-01"),
            OwnerIdentity("WS-1", "OWN-002", "Jamie Lee", "Active", "2025-01-01"),
        ]
        self.teams = [
            TeamIdentity("WS-1", "TEAM-01", "North", "Active"),
            TeamIdentity("WS-1", "TEAM-02", "South", "Active"),
        ]
        self.memberships = [
            TeamMembership("WS-1", "OWN-001", "TEAM-01", "2025-01-01", "2026-06-30"),
            TeamMembership("WS-1", "OWN-001", "TEAM-02", "2026-07-01"),
            TeamMembership("WS-1", "OWN-002", "TEAM-02", "2025-01-01"),
        ]

    def test_valid_workspace_identity_configuration_passes(self):
        self.assertEqual(validate_workspace_identity_configuration(
            "WS-1", self.owners, self.teams, self.memberships
        ), ())

    def test_missing_workspace_id_is_blocked(self):
        issues = validate_workspace_identity_configuration(
            "", self.owners, self.teams, self.memberships
        )
        self.assertIn("Workspace ID is required for Settings identity configuration.", issues)

    def test_cross_workspace_owner_team_or_membership_is_blocked(self):
        owners = [self.owners[0], OwnerIdentity("WS-2", "OWN-002", "Jamie Lee", "Active")]
        teams = [self.teams[0], TeamIdentity("WS-2", "TEAM-02", "South", "Active")]
        memberships = [TeamMembership("WS-2", "OWN-001", "TEAM-02", "2025-01-01")]
        issues = validate_workspace_identity_configuration("WS-1", owners, teams, memberships)
        self.assertEqual(sum("different Workspace ID" in issue for issue in issues), 3)

    def test_duplicate_ids_and_overlapping_membership_are_still_rejected(self):
        owners = self.owners + [self.owners[0]]
        teams = self.teams + [self.teams[0]]
        memberships = [
            TeamMembership("WS-1", "OWN-001", "TEAM-01", "2025-01-01"),
            TeamMembership("WS-1", "OWN-001", "TEAM-02", "2026-01-01"),
        ]
        issues = validate_workspace_identity_configuration("WS-1", owners, teams, memberships)
        self.assertTrue(any("Owner ID" in issue and "duplicated" in issue for issue in issues))
        self.assertTrue(any("Team ID" in issue and "duplicated" in issue for issue in issues))
        self.assertTrue(any("overlapping primary-team membership" in issue for issue in issues))

    def test_identity_rename_and_deactivation_do_not_change_stable_ids(self):
        old = [{"Workspace ID": "WS-1", "Owner ID": "OWN-001",
                "Owner Name": "Alex Morgan", "Active Status": "Active"}]
        new = [{"Workspace ID": "WS-1", "Owner ID": "OWN-001",
                "Owner Name": "Alex M.", "Active Status": "Inactive"}]
        self.assertEqual(validate_identity_configuration_change(
            "Owner", old, new, id_field="Owner ID", workspace_id="WS-1"
        ), ())

    def test_identity_deletion_or_workspace_move_is_blocked(self):
        old = [{"Workspace ID": "WS-1", "Owner ID": "OWN-001",
                "Owner Name": "Alex Morgan", "Active Status": "Active"}]
        self.assertTrue(validate_identity_configuration_change(
            "Owner", old, [], id_field="Owner ID", workspace_id="WS-1"
        ))
        moved = [{"Workspace ID": "WS-2", "Owner ID": "OWN-001",
                  "Owner Name": "Alex Morgan", "Active Status": "Active"}]
        self.assertTrue(validate_identity_configuration_change(
            "Owner", old, moved, id_field="Owner ID", workspace_id="WS-1"
        ))


if __name__ == "__main__":
    unittest.main()

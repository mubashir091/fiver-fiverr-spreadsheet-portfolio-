"""Tests for the first Settings service stage: options and stable identities."""
import unittest

from core.settings import (
    DealStage,
    OwnerIdentity,
    ReportingCurrency,
    SettingsOption,
    TeamIdentity,
    TeamMembership,
    validate_deal_stage_table,
    validate_deal_stage_table_change,
    validate_identity_configuration_change,
    validate_reporting_currency,
    resolve_workspace_owner_id,
    resolve_workspace_primary_team,
    resolve_workspace_team_id,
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
        duplicate = [old[0], dict(old[0])]
        duplicate[1]["Owner Name"] = "Duplicate"
        issues = validate_identity_configuration_change(
            "Owner", old, duplicate, id_field="Owner ID", workspace_id="WS-1"
        )
        self.assertTrue(any("duplicate stable ID" in issue for issue in issues))


if __name__ == "__main__":
    unittest.main()



class TestDealStageSettings(unittest.TestCase):
    def setUp(self):
        self.stages = [
            DealStage("discovery", "Discovery", 0.10, "Open", True, 1),
            DealStage("proposal", "Proposal", 0.50, "Open", True, 2),
            DealStage("closed_won", "Closed Won", 1.00, "Won", True, 3),
            DealStage("closed_lost", "Closed Lost", 0.00, "Lost", True, 4),
        ]

    def test_valid_stage_table_passes(self):
        self.assertEqual(validate_deal_stage_table(self.stages), ())

    def test_open_probability_can_be_customized(self):
        changed = [DealStage("discovery", "Initial Contact", 0.35, "Open", True, 1),
                   *self.stages[1:]]
        self.assertEqual(validate_deal_stage_table(changed), ())

    def test_probability_category_and_duplicate_fields_are_validated(self):
        rows = [
            {"Stage Key": "open", "Stage Name": "Open", "Probability": 1.2,
             "Stage Category": "Open", "Active": True, "Display Order": 1},
            {"Stage Key": "open", "Stage Name": "Open", "Probability": 0.5,
             "Stage Category": "Won", "Active": True, "Display Order": 1},
            {"Stage Key": "closed_won", "Stage Name": "Won", "Probability": 0.9,
             "Stage Category": "Won", "Active": True, "Display Order": 3},
            {"Stage Key": "closed_lost", "Stage Name": "Lost", "Probability": 0.1,
             "Stage Category": "Lost", "Active": True, "Display Order": 4},
        ]
        issues = validate_deal_stage_table(rows)
        self.assertTrue(any("0% to 100%" in issue for issue in issues))
        self.assertTrue(any("duplicate Stage Key" in issue for issue in issues))
        self.assertTrue(any("duplicate Stage Name" in issue for issue in issues))
        self.assertTrue(any("duplicate Display Order" in issue for issue in issues))
        self.assertTrue(any("100% probability" in issue for issue in issues))
        self.assertTrue(any("0% probability" in issue for issue in issues))

    def test_terminal_categories_must_remain_available_and_active(self):
        issues = validate_deal_stage_table(self.stages[:2])
        self.assertTrue(any("required terminal Stage Key 'closed_won'" in issue for issue in issues))
        self.assertTrue(any("required terminal Stage Key 'closed_lost'" in issue for issue in issues))

    def test_stage_label_and_open_probability_can_change_but_stage_cannot_be_deleted(self):
        changed = [
            DealStage("discovery", "First Meeting", 0.20, "Open", True, 1),
            *self.stages[1:],
        ]
        self.assertEqual(validate_deal_stage_table_change(self.stages, changed), ())
        issues = validate_deal_stage_table_change(self.stages, changed[:-1])
        self.assertTrue(any("cannot delete historical option key 'closed_lost'" in issue for issue in issues))

    def test_existing_stage_category_cannot_be_reclassified(self):
        changed = [self.stages[0], self.stages[1],
                   DealStage("closed_won", "Closed Won", 0, "Open", True, 3),
                   self.stages[3]]
        issues = validate_deal_stage_table_change(self.stages, changed)
        self.assertTrue(any("cannot change its historical Won category" in issue for issue in issues))

    def test_referenced_stage_cannot_be_deactivated_without_migration(self):
        changed = [
            DealStage("discovery", "Discovery", 0.10, "Open", False, 1),
            *self.stages[1:],
        ]
        issues = validate_deal_stage_table_change(
            self.stages, changed, referenced_stage_keys=("discovery",)
        )
        self.assertTrue(any("cannot be deactivated" in issue for issue in issues))


class TestReportingCurrencySettings(unittest.TestCase):
    CATALOG = {"USD": 2, "JPY": 0, "KWD": 3, "PKR": 2}

    def test_valid_iso_currency_passes(self):
        result = validate_reporting_currency(
            ReportingCurrency("PKR", "Rs", 2), currency_catalog=self.CATALOG
        )
        self.assertTrue(result.is_valid)
        self.assertEqual(result.issues, ())
        self.assertEqual(result.warnings, ())

    def test_invalid_currency_code_and_missing_symbol_are_rejected(self):
        result = validate_reporting_currency(
            ReportingCurrency("USX", "", 2), currency_catalog=self.CATALOG
        )
        self.assertFalse(result.is_valid)
        self.assertTrue(any("not present in the supplied ISO currency catalog" in issue for issue in result.issues))
        self.assertTrue(any("Currency Symbol is required" in issue for issue in result.issues))

    def test_currency_code_must_have_iso_shape(self):
        result = validate_reporting_currency(
            ReportingCurrency("US", "$", 2), currency_catalog=self.CATALOG
        )
        self.assertTrue(any("three-letter ISO 4217 code" in issue for issue in result.issues))

    def test_decimal_places_are_supported_and_override_is_visible(self):
        result = validate_reporting_currency(
            ReportingCurrency("JPY", "¥", 2), currency_catalog=self.CATALOG
        )
        self.assertTrue(result.is_valid)
        self.assertTrue(any("deliberately differs" in warning for warning in result.warnings))
        invalid = validate_reporting_currency(
            ReportingCurrency("USD", "$", 5), currency_catalog=self.CATALOG
        )
        self.assertTrue(any("from 0 to 4" in issue for issue in invalid.issues))

    def test_currency_change_with_existing_records_requires_confirmation(self):
        blocked = validate_reporting_currency(
            ReportingCurrency("PKR", "Rs", 2), currency_catalog=self.CATALOG,
            existing_currency_code="USD", existing_records_present=True,
        )
        self.assertTrue(any("requires a controlled migration" in issue for issue in blocked.issues))
        confirmed = validate_reporting_currency(
            ReportingCurrency("PKR", "Rs", 2), currency_catalog=self.CATALOG,
            existing_currency_code="USD", existing_records_present=True,
            migration_confirmed=True,
        )
        self.assertTrue(confirmed.is_valid)
        self.assertTrue(any("preserve the historical currency meaning" in warning for warning in confirmed.warnings))

    def test_currency_catalog_must_be_authoritative_input(self):
        result = validate_reporting_currency(
            ReportingCurrency("EUR", "€", 2), currency_catalog={}
        )
        self.assertTrue(any("not present in the supplied ISO currency catalog" in issue for issue in result.issues))



class TestWorkspaceScopedIdentityResolution(unittest.TestCase):
    def setUp(self):
        self.owners = [
            OwnerIdentity("WS-1", "OWN-001", "Alex Morgan", "Active", "2025-01-01"),
            OwnerIdentity("WS-2", "OWN-001", "Different Alex", "Active", "2025-01-01"),
            OwnerIdentity("WS-1", "OWN-002", "Inactive Owner", "Inactive", "2024-01-01", "2025-12-31"),
        ]
        self.teams = [
            TeamIdentity("WS-1", "TEAM-01", "North", "Active"),
            TeamIdentity("WS-2", "TEAM-01", "Other North", "Active"),
        ]
        self.memberships = [
            TeamMembership("WS-1", "OWN-001", "TEAM-01", "2025-01-01", "2026-06-30"),
            TeamMembership("WS-2", "OWN-001", "TEAM-01", "2025-01-01"),
        ]

    def test_owner_resolves_only_within_requested_workspace(self):
        self.assertEqual(resolve_workspace_owner_id(
            "WS-1", "OWN-001", self.owners, as_of=__import__("datetime").date(2026, 1, 1)
        ), ("OWN-001", None))
        self.assertEqual(resolve_workspace_owner_id(
            "WS-3", "OWN-001", self.owners, as_of=__import__("datetime").date(2026, 1, 1)
        )[0], None)

    def test_inactive_owner_cannot_be_assigned(self):
        owner_id, issue = resolve_workspace_owner_id(
            "WS-1", "OWN-002", self.owners, as_of=__import__("datetime").date(2025, 6, 1)
        )
        self.assertIsNone(owner_id)
        self.assertIn("inactive", issue)

    def test_team_resolution_is_workspace_scoped(self):
        self.assertEqual(resolve_workspace_team_id(
            "WS-1", "TEAM-01", self.teams
        ), ("TEAM-01", None))
        team_id, issue = resolve_workspace_team_id("WS-3", "TEAM-01", self.teams)
        self.assertIsNone(team_id)
        self.assertIn("does not match", issue)

    def test_primary_team_uses_workspace_and_inclusive_effective_dates(self):
        self.assertEqual(resolve_workspace_primary_team(
            "WS-1", "OWN-001", __import__("datetime").date(2026, 6, 30), self.memberships
        ), ("TEAM-01", None))
        self.assertEqual(resolve_workspace_primary_team(
            "WS-1", "OWN-001", __import__("datetime").date(2026, 7, 1), self.memberships
        ), (None, None))

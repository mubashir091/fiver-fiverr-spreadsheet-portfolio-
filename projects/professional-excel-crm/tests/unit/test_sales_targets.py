"""Acceptance-focused tests for Closed Won Sales Target calculations."""
import unittest
from datetime import date
from decimal import Decimal

from core.attribution import ClosureAttribution
from core.sales_targets import calculate_sales_target


class TestSalesTargetCalculations(unittest.TestCase):
    def setUp(self):
        self.workspace = "WS-01"
        self.stages = [
            {"Stage Key": "discovery", "Stage Name": "Discovery", "Stage Category": "Open"},
            {"Stage Key": "won", "Stage Name": "Successfully Won", "Stage Category": "Won",
             "Probability": "not-used-for-actuals"},
            {"Stage Key": "lost", "Stage Name": "Not Proceeding", "Stage Category": "Lost"},
        ]
        self.target = {
            "Target Name": "Q4 Alex target",
            "Target Scope": "Individual",
            "Period Type": "Quarterly",
            "Period Start Date": "2026-10-01",
            "Period End Date": "2026-12-31",
            "Sales Target": "1000",
            "Won Deals Target": "2",
        }
        self.deals = [
            {"Deal ID": "DEAL-0001", "Deal Stage": "Successfully Won",
             "Actual Close Date": "2026-10-01", "Deal Value": "600"},
            {"Deal ID": "DEAL-0002", "Deal Stage": "won",
             "Actual Close Date": "2026-12-31", "Deal Value": "500"},
            {"Deal ID": "DEAL-0003", "Deal Stage": "Discovery",
             "Actual Close Date": "", "Deal Value": "900"},
            {"Deal ID": "DEAL-0004", "Deal Stage": "Not Proceeding",
             "Actual Close Date": "2026-11-01", "Deal Value": "900"},
            {"Deal ID": "DEAL-0005", "Deal Stage": "Successfully Won",
             "Actual Close Date": "2026-09-30", "Deal Value": "900"},
        ]
        self.snapshots = [
            ClosureAttribution(self.workspace, "DEAL-0001", date(2026, 10, 1), "OWN-01", "TEAM-01"),
            ClosureAttribution(self.workspace, "DEAL-0002", date(2026, 12, 31), "OWN-01", "TEAM-01"),
            ClosureAttribution(self.workspace, "DEAL-0004", date(2026, 11, 1), "OWN-01", "TEAM-01"),
            ClosureAttribution(self.workspace, "DEAL-0005", date(2026, 9, 30), "OWN-01", "TEAM-01"),
        ]

    def calculate(self, target=None, deals=None, snapshots=None, **kwargs):
        return calculate_sales_target(
            target or self.target,
            self.deals if deals is None else deals,
            self.snapshots if snapshots is None else snapshots,
            workspace_id=kwargs.pop("workspace_id", self.workspace),
            target_owner_id=kwargs.pop("target_owner_id", "OWN-01"),
            stage_settings=kwargs.pop("stage_settings", self.stages),
            reporting_currency=kwargs.pop("reporting_currency", "USD"),
            today=kwargs.pop("today", date(2026, 12, 12)),
            **kwargs,
        )

    def test_individual_actuals_include_both_period_boundaries_and_trace_deals(self):
        result = self.calculate()
        self.assertEqual(result.actual_won_sales, Decimal("1100"))
        self.assertEqual(result.actual_won_deals, 2)
        self.assertEqual(result.contributing_deal_ids, ("DEAL-0001", "DEAL-0002"))
        self.assertEqual(result.sales_achievement, Decimal("1.1"))
        self.assertEqual(result.remaining_sales_target, Decimal("0"))
        self.assertEqual(result.remaining_deals_target, 0)
        self.assertEqual(result.target_status, "Achieved")

    def test_actuals_use_stage_outcome_not_probability(self):
        result = self.calculate()
        self.assertEqual(result.actual_won_sales, Decimal("1100"))
        self.assertEqual(result.issues, ())

    def test_team_target_uses_closure_time_team_id(self):
        result = self.calculate(
            target={**self.target, "Target Scope": "Team"},
            target_owner_id="TEAM-01",
        )
        self.assertEqual(result.actual_won_sales, Decimal("1100"))

    def test_individual_target_matches_stable_owner_id_not_display_name(self):
        result = self.calculate(target_owner_id="Alex Morgan")
        self.assertEqual(result.actual_won_sales, Decimal("0"))
        self.assertEqual(result.actual_won_deals, 0)

    def test_team_target_excludes_missing_team_snapshot(self):
        snapshots = [
            ClosureAttribution(self.workspace, "DEAL-0001", date(2026, 10, 1), "OWN-01", None),
            self.snapshots[1],
        ]
        result = self.calculate(
            target={**self.target, "Target Scope": "Team"},
            target_owner_id="TEAM-01", snapshots=snapshots,
        )
        self.assertEqual(result.actual_won_sales, Decimal("500"))
        self.assertTrue(any("Team ID at closure is unresolved" in item for item in result.warnings))

    def test_individual_target_can_count_owner_when_team_snapshot_is_missing(self):
        snapshots = [
            ClosureAttribution(self.workspace, "DEAL-0001", date(2026, 10, 1), "OWN-01", None),
            self.snapshots[1],
        ]
        result = self.calculate(snapshots=snapshots)
        self.assertEqual(result.actual_won_sales, Decimal("1100"))

    def test_missing_or_ambiguous_closure_snapshot_excludes_deal(self):
        result = self.calculate(snapshots=[self.snapshots[0], self.snapshots[0]])
        self.assertEqual(result.actual_won_sales, Decimal("0"))
        self.assertTrue(any("exactly one closure-attribution snapshot" in item for item in result.warnings))

    def test_workspace_isolation_excludes_other_workspace_deals_and_snapshots(self):
        deals = [dict(self.deals[0], **{"Workspace ID": "WS-02"}), self.deals[1]]
        snapshots = [
            ClosureAttribution("WS-02", "DEAL-0001", date(2026, 10, 1), "OWN-01", "TEAM-01"),
            self.snapshots[1],
        ]
        result = self.calculate(deals=deals, snapshots=snapshots)
        self.assertEqual(result.actual_won_sales, Decimal("500"))

    def test_duplicate_deal_ids_exclude_every_duplicate_row(self):
        deals = [self.deals[0], dict(self.deals[0], **{"Deal Value": "999"}), self.deals[1]]
        snapshots = self.snapshots[:2]
        result = self.calculate(deals=deals, snapshots=snapshots)
        self.assertEqual(result.actual_won_sales, Decimal("500"))
        self.assertTrue(any("duplicate Deal ID" in item for item in result.warnings))

    def test_invalid_values_and_missing_close_dates_are_flagged_and_excluded(self):
        deals = [
            {"Deal ID": "DEAL-0010", "Deal Stage": "won",
             "Actual Close Date": "2026-10-10", "Deal Value": "-1"},
            {"Deal ID": "DEAL-0011", "Deal Stage": "won",
             "Actual Close Date": "", "Deal Value": "100"},
        ]
        snapshots = [
            ClosureAttribution(self.workspace, "DEAL-0010", date(2026, 10, 10), "OWN-01", "TEAM-01"),
        ]
        result = self.calculate(deals=deals, snapshots=snapshots)
        self.assertEqual(result.actual_won_sales, Decimal("0"))
        self.assertTrue(any("non-negative" in item for item in result.warnings))
        self.assertTrue(any("Actual Close Date" in item for item in result.warnings))

    def test_unmapped_stage_is_flagged_and_excluded(self):
        deals = [dict(self.deals[0], **{"Deal Stage": "Unknown"})]
        result = self.calculate(deals=deals, snapshots=self.snapshots[:1])
        self.assertEqual(result.actual_won_sales, Decimal("0"))
        self.assertTrue(result.warnings)

    def test_same_deal_id_in_another_workspace_does_not_create_a_duplicate(self):
        other_workspace = dict(self.deals[0], **{"Workspace ID": "WS-02"})
        local_deal = dict(self.deals[0], **{"Workspace ID": "WS-01"})
        result = self.calculate(
            deals=[other_workspace, local_deal],
            snapshots=[self.snapshots[0]],
        )
        self.assertEqual(result.actual_won_sales, Decimal("600"))
        self.assertEqual(result.contributing_deal_ids, ("DEAL-0001",))

    def test_missing_owner_snapshot_warns_for_team_targets_too(self):
        snapshot = ClosureAttribution(
            self.workspace, "DEAL-0001", date(2026, 10, 1), None, None
        )
        result = self.calculate(
            target={**self.target, "Target Scope": "Team"},
            target_owner_id="TEAM-01",
            deals=[self.deals[0]],
            snapshots=[snapshot],
        )
        self.assertEqual(result.actual_won_sales, Decimal("0"))
        self.assertTrue(any("Owner ID at closure is unresolved" in item for item in result.warnings))

    def test_monthly_quarterly_annual_and_custom_periods(self):
        cases = [
            ({"Period Type": "Monthly", "Period Start Date": "2026-02-01",
              "Period End Date": "2026-02-28"}, ()),
            ({"Period Type": "Quarterly", "Period Start Date": "2026-04-01",
              "Period End Date": "2026-06-30"}, ()),
            ({"Period Type": "Annual", "Period Start Date": "2026-01-01",
              "Period End Date": "2026-12-31"}, ()),
            ({"Period Type": "Custom", "Period Start Date": "2026-02-10",
              "Period End Date": "2026-03-05"}, ()),
        ]
        for fields, expected in cases:
            with self.subTest(fields=fields):
                result = self.calculate(target={**self.target, **fields})
                self.assertEqual(result.issues, expected)

    def test_invalid_standard_period_dates_are_rejected(self):
        result = self.calculate(target={
            **self.target, "Period Type": "Monthly",
            "Period Start Date": "2026-10-02", "Period End Date": "2026-10-31",
        })
        self.assertIsNone(result.actual_won_sales)
        self.assertTrue(any("full calendar period" in item for item in result.issues))

    def test_invalid_target_amounts_and_fractional_deal_target_are_rejected(self):
        for fields in (
            {"Sales Target": "0"},
            {"Sales Target": "-1"},
            {"Sales Target": "bad"},
            {"Won Deals Target": "0"},
            {"Won Deals Target": "-2"},
            {"Won Deals Target": "1.5"},
        ):
            with self.subTest(fields=fields):
                result = self.calculate(target={**self.target, **fields})
                self.assertIsNone(result.actual_won_sales)
                self.assertTrue(result.issues)

    def test_both_goals_must_be_met_when_deal_count_target_is_supplied(self):
        target = {**self.target, "Sales Target": "1000", "Won Deals Target": "3"}
        result = self.calculate(target=target)
        self.assertEqual(result.actual_won_sales, Decimal("1100"))
        self.assertEqual(result.actual_won_deals, 2)
        self.assertEqual(result.remaining_deals_target, 1)
        self.assertEqual(result.target_status, "In Progress")

    def test_sales_only_target_does_not_require_deal_count_goal(self):
        target = {**self.target, "Won Deals Target": ""}
        result = self.calculate(target=target)
        self.assertEqual(result.target_status, "Achieved")
        self.assertIsNone(result.remaining_deals_target)

    def test_status_handles_upcoming_in_progress_achieved_and_missed(self):
        upcoming = self.calculate(today=date(2026, 9, 30))
        self.assertEqual(upcoming.target_status, "Upcoming")
        in_progress = self.calculate(target={**self.target, "Sales Target": "2000"},
                                     today=date(2026, 12, 12))
        self.assertEqual(in_progress.target_status, "In Progress")
        achieved = self.calculate(today=date(2026, 11, 1))
        self.assertEqual(achieved.target_status, "Achieved")
        missed = self.calculate(target={**self.target, "Sales Target": "2000"},
                                today=date(2027, 1, 1))
        self.assertEqual(missed.target_status, "Missed")

    def test_reporting_currency_is_required(self):
        result = self.calculate(reporting_currency="")
        self.assertIsNone(result.actual_won_sales)
        self.assertTrue(any("reporting currency" in item for item in result.issues))

    def test_customized_scope_and_period_labels_resolve_through_stable_keys(self):
        target = {**self.target, "Target Scope": "Individual Seller",
                  "Period Type": "Calendar Quarter"}
        result = self.calculate(
            target=target,
            target_scope_choices={"individual": "Individual Seller", "team": "Sales Team"},
            period_type_choices={"quarterly": "Calendar Quarter"},
        )
        self.assertEqual(result.actual_won_sales, Decimal("1100"))


if __name__ == "__main__":
    unittest.main()

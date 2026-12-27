"""Tests for Settings-backed Deal preparation and shared relationships."""
import unittest
from datetime import date
from decimal import Decimal

from core.deal_settings import prepare_deal_with_settings


class TestDealSettingsIntegration(unittest.TestCase):
    def setUp(self):
        self.workspace = "WS-01"
        self.stages = [
            {"Stage Key": "discovery", "Stage Name": "Discovery", "Probability": 0.10,
             "Stage Category": "Open", "Active": "Yes", "Display Order": 1},
            {"Stage Key": "qualified", "Stage Name": "Qualified", "Probability": 0.25,
             "Stage Category": "Open", "Active": "Yes", "Display Order": 2},
            {"Stage Key": "proposal", "Stage Name": "Proposal", "Probability": 0.50,
             "Stage Category": "Open", "Active": "Yes", "Display Order": 3},
            {"Stage Key": "negotiation", "Stage Name": "Negotiation", "Probability": 0.75,
             "Stage Category": "Open", "Active": "Yes", "Display Order": 4},
            {"Stage Key": "closed_won", "Stage Name": "Closed Won", "Probability": 1.0,
             "Stage Category": "Won", "Active": "Yes", "Display Order": 5},
            {"Stage Key": "closed_lost", "Stage Name": "Closed Lost", "Probability": 0.0,
             "Stage Category": "Lost", "Active": "Yes", "Display Order": 6},
        ]
        self.owners = [
            {"Workspace ID": self.workspace, "Owner ID": "OWN-001",
             "Owner Name": "Alex Morgan", "Active Status": "Active",
             "Start Date": "2025-01-01", "End Date": ""},
            {"Workspace ID": self.workspace, "Owner ID": "OWN-002",
             "Owner Name": "Jamie Lee", "Active Status": "Inactive",
             "Start Date": "2025-01-01", "End Date": ""},
            {"Workspace ID": "WS-OTHER", "Owner ID": "OWN-003",
             "Owner Name": "Taylor Smith", "Active Status": "Active",
             "Start Date": "2025-01-01", "End Date": ""},
        ]
        self.lost_reasons = [
            {"Option Key": "other", "Display Label": "Other", "Active": "Yes", "Display Order": 1},
            {"Option Key": "budget", "Display Label": "Budget", "Active": "Yes", "Display Order": 2},
            {"Option Key": "obsolete", "Display Label": "Obsolete", "Active": "No", "Display Order": 3},
        ]
        self.leads = [
            {"Lead ID": "LEAD-0001", "Workspace ID": self.workspace, "First Name": "Sam"},
        ]
        self.customers = [
            {"Customer ID": "CUST-0001", "Workspace ID": self.workspace, "Company": "Northwind"},
        ]
        self.existing_deals = []
        self.context = {
            "records": {
                "leads": self.leads,
                "customers": self.customers,
                "deals": self.existing_deals,
            }
        }
        self.deal = {
            "Deal ID": "DEAL-0001",
            "Deal Name": "Website renewal",
            "Deal Description": "",
            "Lead ID": "LEAD-0001",
            "Customer ID": "",
            "Date Created": "2026-12-01",
            "Deal Owner": "Alex Morgan",
            "Deal Stage": "Discovery",
            "Stage Probability": "",
            "Deal Value": 10000,
            "Weighted Forecast Value": "",
            "Expected Close Date": "2027-01-15",
            "Actual Close Date": "",
            "Lost Reason": "",
            "Next Step": "Prepare proposal",
            "Last Updated Date": "2026-12-01",
        }

    def prepare(self, record=None, **kwargs):
        options = {
            "workspace_id": self.workspace,
            "context_workspace_id": self.workspace,
            "context": self.context,
            "stages": self.stages,
            "owners": self.owners,
            "lost_reasons": self.lost_reasons,
            "today": date(2026, 12, 13),
        }
        options.update(kwargs)
        return prepare_deal_with_settings(record or self.deal, **options)

    def codes(self, result):
        return {(issue.field, issue.code) for issue in result.issues}

    def test_active_stage_probability_and_weighted_forecast_come_from_settings(self):
        result = self.prepare()
        self.assertTrue(result.is_valid, result.issues)
        self.assertEqual(result.stage_key, "discovery")
        self.assertEqual(result.stage_category, "open")
        self.assertEqual(result.stage_probability, Decimal("0.1"))
        self.assertEqual(result.weighted_forecast_value, Decimal("1000.0"))
        self.assertEqual(result.owner_id, "OWN-001")

    def test_custom_stage_label_is_accepted_and_canonical_workflow_rules_remain(self):
        stages = [dict(row) for row in self.stages]
        stages[0]["Stage Name"] = "Initial Review"
        result = self.prepare({**self.deal, "Deal Stage": "Initial Review"}, stages=stages)
        self.assertTrue(result.is_valid, result.issues)
        self.assertEqual(result.record["Deal Stage"], "Initial Review")
        self.assertEqual(result.stage_key, "discovery")

    def test_stable_stage_key_is_accepted_as_input(self):
        result = self.prepare({**self.deal, "Deal Stage": "discovery"})
        self.assertTrue(result.is_valid, result.issues)
        self.assertEqual(result.record["Deal Stage"], "Discovery")

    def test_inactive_stage_cannot_be_selected(self):
        stages = [dict(row) for row in self.stages]
        stages[0]["Active"] = "No"
        result = self.prepare(stages=stages)
        self.assertFalse(result.is_valid)
        self.assertTrue(any(issue.code == "inactive_or_unknown_stage" for issue in result.issues))

    def test_invalid_stage_settings_block_deal_preparation(self):
        stages = [dict(row) for row in self.stages]
        stages[0]["Probability"] = 1.5
        result = self.prepare(stages=stages)
        self.assertFalse(result.is_valid)
        self.assertTrue(any(issue.code == "invalid_stage_configuration" for issue in result.issues))

    def test_won_and_lost_probabilities_are_settings_controlled_semantics(self):
        won = {**self.deal, "Deal Stage": "Closed Won",
               "Expected Close Date": "", "Actual Close Date": "2026-12-12"}
        lost = {**self.deal, "Deal Stage": "Closed Lost",
                "Expected Close Date": "", "Actual Close Date": "2026-12-12",
                "Lost Reason": "Budget"}
        won_result = self.prepare(won)
        lost_result = self.prepare(lost)
        self.assertTrue(won_result.is_valid, won_result.issues)
        self.assertTrue(lost_result.is_valid, lost_result.issues)
        self.assertEqual(won_result.stage_probability, Decimal("1.0"))
        self.assertEqual(won_result.weighted_forecast_value, Decimal("10000.0"))
        self.assertEqual(lost_result.stage_probability, Decimal("0.0"))
        self.assertEqual(lost_result.weighted_forecast_value, Decimal("0.0"))

    def test_unknown_and_inactive_lost_reasons_are_blocked(self):
        invalid = self.prepare({**self.deal, "Deal Stage": "Closed Lost",
                                "Expected Close Date": "", "Actual Close Date": "2026-12-12",
                                "Lost Reason": "Made Up"})
        inactive = self.prepare({**self.deal, "Deal Stage": "Closed Lost",
                                 "Expected Close Date": "", "Actual Close Date": "2026-12-12",
                                 "Lost Reason": "Obsolete"})
        self.assertIn(("Lost Reason", "invalid_choice"), self.codes(invalid))
        self.assertIn(("Lost Reason", "invalid_choice"), self.codes(inactive))

    def test_renamed_lost_reason_is_accepted_by_stable_key_or_label(self):
        reasons = [dict(row) for row in self.lost_reasons]
        reasons[0]["Display Label"] = "Other / Not Classified"
        by_label = self.prepare({**self.deal, "Deal Stage": "Closed Lost",
                                 "Expected Close Date": "", "Actual Close Date": "2026-12-12",
                                 "Lost Reason": "Other / Not Classified"}, lost_reasons=reasons)
        by_key = self.prepare({**self.deal, "Deal Stage": "Closed Lost",
                               "Expected Close Date": "", "Actual Close Date": "2026-12-12",
                               "Lost Reason": "other"}, lost_reasons=reasons)
        self.assertTrue(by_label.is_valid, by_label.issues)
        self.assertTrue(by_key.is_valid, by_key.issues)

    def test_lead_and_customer_references_must_exist(self):
        bad_lead = self.prepare({**self.deal, "Lead ID": "LEAD-9999"})
        bad_customer = self.prepare({**self.deal, "Lead ID": "", "Customer ID": "CUST-9999"})
        self.assertIn(("Lead ID", "invalid_relationship"), self.codes(bad_lead))
        self.assertIn(("Customer ID", "invalid_relationship"), self.codes(bad_customer))

    def test_either_valid_lead_or_customer_link_is_sufficient(self):
        lead_only = self.prepare({**self.deal, "Customer ID": ""})
        customer_only = self.prepare({**self.deal, "Lead ID": "", "Customer ID": "CUST-0001"})
        both = self.prepare({**self.deal, "Customer ID": "CUST-0001"})
        self.assertTrue(lead_only.is_valid, lead_only.issues)
        self.assertTrue(customer_only.is_valid, customer_only.issues)
        self.assertTrue(both.is_valid, both.issues)

    def test_both_links_must_be_valid_when_both_are_supplied(self):
        result = self.prepare({**self.deal, "Customer ID": "CUST-9999"})
        self.assertIn(("Customer ID", "invalid_relationship"), self.codes(result))

    def test_owner_must_resolve_to_an_active_owner_in_same_workspace(self):
        unknown = self.prepare({**self.deal, "Deal Owner": "No Such Owner"})
        inactive = self.prepare({**self.deal, "Deal Owner": "Jamie Lee"})
        foreign = self.prepare({**self.deal, "Deal Owner": "Taylor Smith"})
        self.assertIn(("Deal Owner", "owner_not_resolved"), self.codes(unknown))
        self.assertIn(("Deal Owner", "owner_not_resolved"), self.codes(inactive))
        self.assertIn(("Deal Owner", "owner_not_resolved"), self.codes(foreign))

    def test_owner_may_be_unassigned_without_inventing_identity(self):
        result = self.prepare({**self.deal, "Deal Owner": ""})
        self.assertTrue(result.is_valid, result.issues)
        self.assertIsNone(result.owner_id)

    def test_record_context_is_required_and_must_match_workspace(self):
        missing = self.prepare(context=None)
        wrong_workspace = self.prepare(context_workspace_id="WS-OTHER")
        incomplete = self.prepare(context={"records": {"leads": [], "deals": []}})
        self.assertIn(("Record Context", "missing_context"), self.codes(missing))
        self.assertIn(("Record Context", "workspace_mismatch"), self.codes(wrong_workspace))
        self.assertIn(("Record Context", "incomplete_context"), self.codes(incomplete))

    def test_cross_workspace_record_snapshot_is_rejected(self):
        foreign_context = {
            "records": {
                "leads": [{"Lead ID": "LEAD-0001", "Workspace ID": "WS-OTHER"}],
                "customers": self.customers,
                "deals": [],
            }
        }
        result = self.prepare(context=foreign_context)
        self.assertIn(("Record Context", "cross_workspace_record"), self.codes(result))

    def test_invalid_relationship_context_does_not_get_silently_skipped(self):
        result = self.prepare(context={"records": {"leads": self.leads, "deals": []}})
        self.assertIn(("Record Context", "incomplete_context"), self.codes(result))

    def test_probability_and_weighted_value_are_not_calculated_from_invalid_values(self):
        bad_stage = self.prepare({**self.deal, "Deal Stage": "missing"})
        bad_value = self.prepare({**self.deal, "Deal Value": "not-a-number"})
        self.assertIsNone(bad_stage.stage_probability)
        self.assertIsNone(bad_stage.weighted_forecast_value)
        self.assertIsNone(bad_value.weighted_forecast_value)

    def test_date_before_creation_remains_a_warning_not_a_blocking_error(self):
        result = self.prepare({**self.deal, "Expected Close Date": "2026-11-01"})
        self.assertTrue(result.is_valid, result.issues)
        self.assertTrue(any(issue.code == "expected_before_created" for issue in result.warnings))

    def test_closed_lost_requires_settings_reason_catalog(self):
        deal = {**self.deal, "Deal Stage": "Closed Lost",
                "Expected Close Date": "", "Actual Close Date": "2026-12-12",
                "Lost Reason": "Other"}
        result = self.prepare(deal, lost_reasons=[])
        self.assertIn(("Lost Reason Settings", "missing_lost_reason_settings"), self.codes(result))

    def test_update_requires_existing_deal_in_same_workspace(self):
        missing = self.prepare(operation="update")
        self.assertIn(("Deal ID", "record_not_found"), self.codes(missing))

        self.context["records"]["deals"] = [dict(self.deal)]
        valid = self.prepare(operation="update")
        self.assertTrue(valid.is_valid, valid.issues)

    def test_create_cannot_reuse_an_existing_deal_id(self):
        self.context["records"]["deals"] = [dict(self.deal)]
        result = self.prepare(operation="create")
        self.assertIn(("Deal ID", "duplicate_id"), self.codes(result))

    def test_invalid_operation_is_rejected(self):
        result = self.prepare(operation="delete")
        self.assertIn(("Operation", "invalid_operation"), self.codes(result))

    def test_missing_workspace_id_blocks_resolution(self):
        result = self.prepare(workspace_id="")
        self.assertFalse(result.is_valid)
        self.assertIn(("Workspace ID", "required"), self.codes(result))


if __name__ == "__main__":
    unittest.main()

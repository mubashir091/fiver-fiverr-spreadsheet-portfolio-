"""Tests for Settings-backed Activity preparation and contact summaries."""
import unittest
from datetime import date

from core.activity_settings import (
    calculate_last_contact_date,
    prepare_activity_with_settings,
)


class TestActivitySettingsIntegration(unittest.TestCase):
    def setUp(self):
        self.workspace = "WS-01"
        self.activity_types = [
            {"Option Key": "call", "Display Label": "Call", "Active": "Yes",
             "Display Order": 1, "Counts as Contact": "Yes"},
            {"Option Key": "email", "Display Label": "Email", "Active": "Yes",
             "Display Order": 2, "Counts as Contact": "Yes"},
            {"Option Key": "meeting", "Display Label": "Meeting", "Active": "Yes",
             "Display Order": 3, "Counts as Contact": "Yes"},
            {"Option Key": "note", "Display Label": "Internal Note", "Active": "Yes",
             "Display Order": 4, "Counts as Contact": "No"},
            {"Option Key": "old", "Display Label": "Old Type", "Active": "No",
             "Display Order": 5, "Counts as Contact": "No"},
        ]
        self.statuses = [
            {"Option Key": "completed", "Display Label": "Completed", "Active": "Yes", "Display Order": 1},
            {"Option Key": "planned", "Display Label": "Planned", "Active": "Yes", "Display Order": 2},
            {"Option Key": "cancelled", "Display Label": "Cancelled", "Active": "Yes", "Display Order": 3},
        ]
        self.directions = [
            {"Option Key": "inbound", "Display Label": "Inbound", "Active": "Yes", "Display Order": 1},
            {"Option Key": "outbound", "Display Label": "Outbound", "Active": "Yes", "Display Order": 2},
            {"Option Key": "internal", "Display Label": "Internal", "Active": "Yes", "Display Order": 3},
        ]
        self.outcomes = [
            {"Option Key": "connected", "Display Label": "Connected", "Active": "Yes", "Display Order": 1},
            {"Option Key": "no_answer", "Display Label": "No Answer", "Active": "Yes", "Display Order": 2},
        ]
        self.owners = [
            {"Workspace ID": self.workspace, "Owner ID": "OWN-001", "Owner Name": "Alex Morgan",
             "Active Status": "Active", "Start Date": "2025-01-01", "End Date": ""},
            {"Workspace ID": "WS-OTHER", "Owner ID": "OWN-002", "Owner Name": "Taylor Smith",
             "Active Status": "Active", "Start Date": "2025-01-01", "End Date": ""},
        ]
        self.leads = [{"Lead ID": "LEAD-0001", "Workspace ID": self.workspace, "Customer ID": "CUST-0001"}]
        self.customers = [{"Customer ID": "CUST-0001", "Workspace ID": self.workspace, "Origin Lead ID": "LEAD-0001"}]
        self.deals = [{"Deal ID": "DEAL-0001", "Workspace ID": self.workspace,
                       "Lead ID": "LEAD-0001", "Customer ID": "CUST-0001"}]
        self.tasks = [{"Task ID": "TASK-0001", "Workspace ID": self.workspace,
                       "Task Title": "Call customer", "Lead ID": "LEAD-0001",
                       "Customer ID": "CUST-0001", "Deal ID": "DEAL-0001"}]
        self.activities = []
        self.context = {"records": {
            "leads": self.leads, "customers": self.customers, "deals": self.deals,
            "activities": self.activities, "tasks": self.tasks, "sales_targets": [],
        }}
        self.activity = {
            "Activity ID": "ACT-0001", "Activity Date": "2026-12-12", "Activity Time": "",
            "Activity Type": "Call", "Subject": "Renewal discussion", "Activity Details": "",
            "Activity Status": "Completed", "Direction": "Outbound", "Outcome": "Connected",
            "Lead ID": "LEAD-0001", "Customer ID": "CUST-0001", "Deal ID": "DEAL-0001",
            "Task ID": "TASK-0001", "Contact Person": "Sam", "Activity Owner": "Alex Morgan",
            "Duration (Minutes)": 15, "Created Date": "", "Last Updated Date": "",
        }

    def prepare(self, record=None, **kwargs):
        options = {
            "workspace_id": self.workspace, "context_workspace_id": self.workspace,
            "context": self.context, "activity_types": self.activity_types,
            "activity_statuses": self.statuses, "directions": self.directions,
            "outcomes": self.outcomes, "owners": self.owners,
            "today": date(2026, 12, 13),
        }
        options.update(kwargs)
        return prepare_activity_with_settings(record or self.activity, **options)

    def codes(self, result):
        return {(issue.field, issue.code) for issue in result.issues}

    def test_valid_activity_resolves_settings_and_fixed_dates(self):
        result = self.prepare()
        self.assertTrue(result.is_valid, result.issues)
        self.assertEqual(result.activity_type_key, "call")
        self.assertTrue(result.counts_as_contact)
        self.assertEqual(result.owner_id, "OWN-001")
        self.assertEqual(result.record["Created Date"], date(2026, 12, 13))
        self.assertEqual(result.record["Last Updated Date"], date(2026, 12, 13))

    def test_stable_type_key_and_custom_label_are_supported(self):
        changed = [dict(row) for row in self.activity_types]
        changed[0]["Display Label"] = "Phone Conversation"
        by_label = self.prepare({**self.activity, "Activity Type": "Phone Conversation"}, activity_types=changed)
        by_key = self.prepare({**self.activity, "Activity Type": "call"}, activity_types=changed)
        self.assertEqual(by_label.record["Activity Type"], "Phone Conversation")
        self.assertTrue(by_key.is_valid, by_key.issues)
        self.assertEqual(by_key.record["Activity Type"], "Phone Conversation")

    def test_inactive_or_unknown_activity_type_is_blocked(self):
        inactive = self.prepare({**self.activity, "Activity Type": "Old Type"})
        unknown = self.prepare({**self.activity, "Activity Type": "Made Up"})
        self.assertIn(("Activity Type", "unknown_activity_type"), self.codes(inactive))
        self.assertIn(("Activity Type", "unknown_activity_type"), self.codes(unknown))

    def test_invalid_contact_flag_blocks_settings(self):
        changed = [dict(row) for row in self.activity_types]
        changed[0]["Counts as Contact"] = ""
        result = self.prepare(activity_types=changed)
        self.assertIn(("Activity Types Settings", "invalid_contact_flag"), self.codes(result))

    def test_planned_cancelled_and_note_types_are_not_contact(self):
        planned = self.prepare({**self.activity, "Activity Status": "Planned"})
        cancelled = self.prepare({**self.activity, "Activity Status": "Cancelled"})
        note = self.prepare({**self.activity, "Activity Type": "Internal Note"})
        self.assertTrue(planned.is_valid, planned.issues)
        self.assertFalse(planned.counts_as_contact)
        self.assertFalse(cancelled.counts_as_contact)
        self.assertFalse(note.counts_as_contact)

    def test_missing_primary_record_link_is_blocked(self):
        result = self.prepare({**self.activity, "Lead ID": "", "Customer ID": "", "Deal ID": "", "Task ID": "TASK-0001"})
        self.assertIn(("Lead ID", "at_least_one_required"), self.codes(result))

    def test_invalid_lead_customer_and_deal_links_are_blocked(self):
        result = self.prepare({**self.activity, "Lead ID": "LEAD-9999"})
        self.assertIn(("Lead ID", "invalid_relationship"), self.codes(result))
        result = self.prepare({**self.activity, "Deal ID": "DEAL-9999"})
        self.assertIn(("Deal ID", "invalid_relationship"), self.codes(result))

    def test_task_link_requires_existing_task_and_consistent_relationships(self):
        missing = self.prepare({**self.activity, "Task ID": "TASK-9999"})
        mismatch = self.prepare({**self.activity, "Task ID": "TASK-0001", "Lead ID": "LEAD-9999"})
        self.assertIn(("Task ID", "invalid_relationship"), self.codes(missing))
        self.assertTrue(any(code == "inconsistent_relationship" for _, code in self.codes(mismatch)))

    def test_deal_link_must_agree_with_lead_and_customer(self):
        result = self.prepare({**self.activity, "Customer ID": "", "Lead ID": "LEAD-0001", "Deal ID": "DEAL-0001"})
        self.assertTrue(result.is_valid, result.issues)
        mismatch = self.prepare({**self.activity, "Customer ID": "CUST-9999"})
        self.assertIn(("Customer ID", "invalid_relationship"), self.codes(mismatch))

    def test_activity_owner_must_be_active_and_workspace_scoped(self):
        foreign = self.prepare({**self.activity, "Activity Owner": "Taylor Smith"})
        unknown = self.prepare({**self.activity, "Activity Owner": "No Such Owner"})
        self.assertIn(("Activity Owner", "owner_not_resolved"), self.codes(foreign))
        self.assertIn(("Activity Owner", "owner_not_resolved"), self.codes(unknown))

    def test_owner_is_optional(self):
        result = self.prepare({**self.activity, "Activity Owner": ""})
        self.assertTrue(result.is_valid, result.issues)
        self.assertIsNone(result.owner_id)

    def test_direction_and_outcome_are_settings_checked_when_supplied(self):
        missing = self.prepare(directions=[], outcomes=[])
        self.assertIn(("Direction Settings", "missing_direction_settings"), self.codes(missing))
        self.assertIn(("Outcome Settings", "missing_outcome_settings"), self.codes(missing))
        invalid = self.prepare({**self.activity, "Direction": "Sideways", "Outcome": "Maybe"})
        self.assertIn(("Direction", "invalid_choice"), self.codes(invalid))
        self.assertIn(("Outcome", "invalid_choice"), self.codes(invalid))

    def test_future_completed_and_past_planned_are_warnings(self):
        future = self.prepare({**self.activity, "Activity Date": "2027-01-01"})
        past = self.prepare({**self.activity, "Activity Date": "2026-12-01", "Activity Status": "Planned"})
        self.assertTrue(any(issue.code == "future_completed_activity" for issue in future.warnings))
        self.assertTrue(any(issue.code == "past_planned_activity" for issue in past.warnings))

    def test_update_requires_existing_activity_and_preserves_created_date(self):
        missing = self.prepare(operation="update")
        self.assertIn(("Activity ID", "record_not_found"), self.codes(missing))
        existing = {**self.activity, "Created Date": "2026-12-01", "Last Updated Date": "2026-12-01"}
        self.activities.append(existing)
        changed = {**existing, "Subject": "Updated subject"}
        result = self.prepare(changed, operation="update")
        self.assertTrue(result.is_valid, result.issues)
        self.assertEqual(result.record["Created Date"], "2026-12-01")
        self.assertEqual(result.record["Last Updated Date"], date(2026, 12, 13))

    def test_create_cannot_reuse_existing_activity_id(self):
        self.activities.append(dict(self.activity))
        result = self.prepare()
        self.assertIn(("Activity ID", "duplicate_id"), self.codes(result))

    def test_workspace_context_is_required_complete_and_isolated(self):
        missing = self.prepare(context=None)
        wrong = self.prepare(context_workspace_id="WS-OTHER")
        incomplete = self.prepare(context={"records": {"leads": [], "customers": []}})
        self.assertIn(("Record Context", "missing_context"), self.codes(missing))
        self.assertIn(("Record Context", "workspace_mismatch"), self.codes(wrong))
        self.assertIn(("Record Context", "incomplete_context"), self.codes(incomplete))
        foreign = {"records": {**self.context["records"], "leads": [{"Lead ID": "LEAD-0001", "Workspace ID": "WS-OTHER"}]}}
        self.assertIn(("Record Context", "cross_workspace_record"), self.codes(self.prepare(context=foreign)))

    def test_last_contact_date_uses_only_completed_configured_contact_types(self):
        activities = [
            {"Activity Date": "2026-12-01", "Activity Type": "Call", "Activity Status": "Completed", "Lead ID": "LEAD-0001"},
            {"Activity Date": "2026-12-10", "Activity Type": "Internal Note", "Activity Status": "Completed", "Lead ID": "LEAD-0001"},
            {"Activity Date": "2026-12-12", "Activity Type": "Email", "Activity Status": "Planned", "Lead ID": "LEAD-0001"},
            {"Activity Date": "2026-12-09", "Activity Type": "Email", "Activity Status": "Completed", "Customer ID": "CUST-0001"},
        ]
        self.assertEqual(calculate_last_contact_date("leads", "LEAD-0001", activities, self.activity_types),
                         date(2026, 12, 1))
        self.assertEqual(calculate_last_contact_date("customers", "CUST-0001", activities, self.activity_types),
                         date(2026, 12, 9))
        self.assertIsNone(calculate_last_contact_date("leads", "LEAD-9999", activities, self.activity_types))

    def test_invalid_activity_type_catalog_makes_contact_summary_unavailable(self):
        changed = [dict(row) for row in self.activity_types]
        changed[0]["Counts as Contact"] = ""
        self.assertIsNone(calculate_last_contact_date("leads", "LEAD-0001", [], changed))

    def test_possible_duplicate_activity_is_warning_not_rejection(self):
        self.activities.append({**self.activity, "Activity ID": "ACT-0002"})
        result = self.prepare()
        self.assertTrue(result.is_valid, result.issues)
        self.assertTrue(any(issue.code == "possible_duplicate_activity" for issue in result.warnings))


if __name__ == "__main__":
    unittest.main()

"""Regression tests for the exact Activity Settings worksheet column names."""
import unittest
from datetime import date

from core.activity_settings import prepare_activity_with_settings


class TestActivitySettingsWorksheetHeaders(unittest.TestCase):
    def test_real_settings_table_headers_are_accepted(self):
        workspace = "WS-01"
        context = {"records": {
            "leads": [{"Lead ID": "LEAD-0001", "Workspace ID": workspace}],
            "customers": [],
            "deals": [],
            "activities": [],
            "tasks": [],
            "sales_targets": [],
        }}
        record = {
            "Activity ID": "ACT-0001",
            "Activity Date": "2026-12-13",
            "Activity Time": "",
            "Activity Type": "Call",
            "Subject": "Introductory call",
            "Activity Details": "",
            "Activity Status": "Completed",
            "Direction": "Outbound",
            "Outcome": "Connected",
            "Lead ID": "LEAD-0001",
            "Customer ID": "",
            "Deal ID": "",
            "Task ID": "",
            "Contact Person": "",
            "Activity Owner": "",
            "Duration (Minutes)": 10,
            "Created Date": "",
            "Last Updated Date": "",
        }
        result = prepare_activity_with_settings(
            record,
            workspace_id=workspace,
            context_workspace_id=workspace,
            context=context,
            activity_types=[{
                "Activity Type Key": "call",
                "Display Name": "Call",
                "Counts as Last Contact?": "Yes",
                "Active": "Yes",
                "Display Order": 1,
            }],
            activity_statuses=[{
                "Option Key": "completed", "Display Label": "Completed",
                "Active": "Yes", "Display Order": 1,
            }],
            directions=[{
                "Option Key": "outbound", "Display Label": "Outbound",
                "Active": "Yes", "Display Order": 1,
            }],
            outcomes=[{
                "Option Key": "connected", "Display Label": "Connected",
                "Active": "Yes", "Display Order": 1,
            }],
            owners=[],
            today=date(2026, 12, 13),
        )
        self.assertTrue(result.is_valid, result.issues)
        self.assertEqual(result.activity_type_key, "call")
        self.assertTrue(result.counts_as_contact)


if __name__ == "__main__":
    unittest.main()

"""Settings-default alignment and fixed-value system-field workflow tests."""
import tempfile
import unittest
from datetime import date
from pathlib import Path

from config import DEFAULT_BUSINESS_SETTINGS, DEFAULT_DEAL_STAGES
from core.ids import SQLiteIDRegistry
from core.record_entry import (
    prepare_record_entry_update,
    reserve_record_entry_id,
)
from core.system_fields import prepare_system_managed_fields
from core.validation import validate_record


class TestApprovedSettingsDefaults(unittest.TestCase):
    def test_business_defaults_match_approved_settings_scope(self):
        self.assertEqual(DEFAULT_BUSINESS_SETTINGS["currency_decimal_places"], 2)
        self.assertEqual(DEFAULT_BUSINESS_SETTINGS["default_report_period"], "Current Month")
        self.assertNotIn("fiscal_year_start_month", DEFAULT_BUSINESS_SETTINGS)
        self.assertNotIn("default_country_region", DEFAULT_BUSINESS_SETTINGS)

    def test_default_deal_stages_have_stable_keys_and_semantic_categories(self):
        self.assertEqual(len(DEFAULT_DEAL_STAGES), 6)
        self.assertEqual(len({stage["key"] for stage in DEFAULT_DEAL_STAGES}), 6)
        self.assertEqual(
            {stage["category"] for stage in DEFAULT_DEAL_STAGES},
            {"Open", "Won", "Lost"},
        )
        won = next(stage for stage in DEFAULT_DEAL_STAGES if stage["category"] == "Won")
        lost = next(stage for stage in DEFAULT_DEAL_STAGES if stage["category"] == "Lost")
        self.assertEqual(won["probability"], 1.0)
        self.assertEqual(lost["probability"], 0.0)
        self.assertTrue(all(0 <= stage["probability"] <= 1 for stage in DEFAULT_DEAL_STAGES))


class TestSystemManagedDatePreparation(unittest.TestCase):
    TODAY = date(2026, 12, 12)
    YESTERDAY = date(2026, 12, 11)

    def test_target_create_ignores_user_date_and_stamps_today(self):
        record = {
            "Target ID": "TGT-0001",
            "Target Name": "Quarterly goal",
            "Last Updated Date": date(2020, 1, 1),
        }
        prepared = prepare_system_managed_fields(
            "sales_targets", record, operation="create", today=self.TODAY
        )
        self.assertEqual(prepared["Last Updated Date"], self.TODAY)

    def test_target_meaningful_update_stamps_today_and_preserves_id(self):
        existing = {
            "Target ID": "TGT-0001", "Target Name": "Q4 target",
            "Sales Target": 1000, "Last Updated Date": self.YESTERDAY,
        }
        edited = dict(existing, **{"Target Name": "Updated Q4 target",
                                   "Last Updated Date": date(2020, 1, 1)})
        prepared = prepare_record_entry_update(
            "sales_targets", edited, existing, today=self.TODAY
        )
        self.assertEqual(prepared["Target ID"], "TGT-0001")
        self.assertEqual(prepared["Last Updated Date"], self.TODAY)

    def test_target_calculated_field_only_change_does_not_stamp(self):
        existing = {
            "Target ID": "TGT-0001", "Target Name": "Q4 target",
            "Actual Won Sales": 100, "Last Updated Date": self.YESTERDAY,
        }
        edited = dict(existing, **{"Actual Won Sales": 250})
        prepared = prepare_record_entry_update(
            "sales_targets", edited, existing, today=self.TODAY
        )
        self.assertEqual(prepared["Last Updated Date"], self.YESTERDAY)

    def test_no_op_update_preserves_existing_update_date(self):
        existing = {
            "Target ID": "TGT-0001", "Target Name": "Q4 target",
            "Last Updated Date": self.YESTERDAY,
        }
        edited = dict(existing, **{"Last Updated Date": self.TODAY})
        prepared = prepare_record_entry_update(
            "sales_targets", edited, existing, today=self.TODAY
        )
        self.assertEqual(prepared["Last Updated Date"], self.YESTERDAY)

    def test_update_cannot_change_target_id(self):
        existing = {"Target ID": "TGT-0001", "Target Name": "Q4 target",
                    "Last Updated Date": self.YESTERDAY}
        edited = dict(existing, **{"Target ID": "TGT-0002"})
        with self.assertRaisesRegex(ValueError, "immutable"):
            prepare_record_entry_update(
                "sales_targets", edited, existing, today=self.TODAY
            )

    def test_activity_create_stamps_created_and_updated_dates(self):
        record = {"Activity ID": "ACT-0001", "Activity Date": self.YESTERDAY,
                  "Created Date": self.YESTERDAY, "Last Updated Date": self.YESTERDAY}
        prepared = prepare_system_managed_fields(
            "activities", record, operation="create", today=self.TODAY
        )
        self.assertEqual(prepared["Created Date"], self.TODAY)
        self.assertEqual(prepared["Last Updated Date"], self.TODAY)

    def test_activity_update_preserves_created_date_and_stamps_edit(self):
        existing = {"Activity ID": "ACT-0001", "Subject": "Call",
                    "Created Date": self.YESTERDAY, "Last Updated Date": self.YESTERDAY}
        edited = dict(existing, **{"Subject": "Follow-up call",
                                   "Created Date": self.TODAY})
        prepared = prepare_record_entry_update(
            "activities", edited, existing, today=self.TODAY
        )
        self.assertEqual(prepared["Created Date"], self.YESTERDAY)
        self.assertEqual(prepared["Last Updated Date"], self.TODAY)

    def test_task_create_open_has_no_completion_date(self):
        record = {"Task ID": "TASK-0001", "Task Status": "To Do",
                  "Created Date": self.YESTERDAY, "Last Updated Date": self.YESTERDAY,
                  "Last Completed Date": self.YESTERDAY}
        prepared = prepare_system_managed_fields(
            "tasks", record, operation="create", today=self.TODAY
        )
        self.assertEqual(prepared["Created Date"], self.TODAY)
        self.assertEqual(prepared["Last Updated Date"], self.TODAY)
        self.assertIsNone(prepared["Last Completed Date"])

    def test_task_create_completed_stamps_completion_date(self):
        record = {"Task ID": "TASK-0001", "Task Status": "Completed",
                  "Created Date": self.YESTERDAY, "Last Updated Date": self.YESTERDAY}
        prepared = prepare_system_managed_fields(
            "tasks", record, operation="create", today=self.TODAY
        )
        self.assertEqual(prepared["Last Completed Date"], self.TODAY)

    def test_task_completion_transition_stamps_date(self):
        existing = {"Task ID": "TASK-0001", "Task Status": "In Progress",
                    "Created Date": self.YESTERDAY, "Last Updated Date": self.YESTERDAY,
                    "Last Completed Date": None}
        edited = dict(existing, **{"Task Status": "Completed"})
        prepared = prepare_record_entry_update(
            "tasks", edited, existing, today=self.TODAY
        )
        self.assertEqual(prepared["Last Completed Date"], self.TODAY)
        self.assertEqual(prepared["Last Updated Date"], self.TODAY)

    def test_reopening_task_preserves_last_completion_date(self):
        completed_on = date(2026, 12, 10)
        existing = {"Task ID": "TASK-0001", "Task Status": "Completed",
                    "Created Date": self.YESTERDAY, "Last Updated Date": self.YESTERDAY,
                    "Last Completed Date": completed_on}
        edited = dict(existing, **{"Task Status": "In Progress"})
        prepared = prepare_record_entry_update(
            "tasks", edited, existing, today=self.TODAY
        )
        self.assertEqual(prepared["Last Completed Date"], completed_on)
        self.assertEqual(prepared["Last Updated Date"], self.TODAY)

    def test_recompleted_task_records_new_completion_date(self):
        existing = {"Task ID": "TASK-0001", "Task Status": "In Progress",
                    "Created Date": self.YESTERDAY, "Last Updated Date": self.YESTERDAY,
                    "Last Completed Date": date(2026, 12, 1)}
        edited = dict(existing, **{"Task Status": "Completed"})
        prepared = prepare_record_entry_update(
            "tasks", edited, existing, today=self.TODAY
        )
        self.assertEqual(prepared["Last Completed Date"], self.TODAY)

    def test_custom_completed_label_is_recognized(self):
        choices = {"Task Status": {
            "to_do": "Pending", "in_progress": "Working", "waiting": "Blocked",
            "completed": "Done", "cancelled": "Stopped",
        }}
        record = {"Task ID": "TASK-0001", "Task Status": "Done"}
        prepared = prepare_system_managed_fields(
            "tasks", record, operation="create", today=self.TODAY, choices=choices
        )
        self.assertEqual(prepared["Last Completed Date"], self.TODAY)

    def test_completed_task_requires_completion_date(self):
        task = {
            "Task ID": "TASK-0001", "Task Title": "Finish proposal",
            "Task Type": "Email", "Task Status": "Completed", "Priority": "High",
            "Created Date": "2026-12-01", "Last Updated Date": "2026-12-02",
            "Last Completed Date": "",
        }
        issues = validate_record("tasks", task)
        self.assertIn("completion_date_required", {issue.code for issue in issues})

    def test_task_completion_and_update_dates_cannot_precede_creation(self):
        task = {
            "Task ID": "TASK-0001", "Task Title": "Finish proposal",
            "Task Type": "Email", "Task Status": "Completed", "Priority": "High",
            "Created Date": "2026-12-05", "Last Updated Date": "2026-12-04",
            "Last Completed Date": "2026-12-03",
        }
        codes = {issue.code for issue in validate_record("tasks", task)}
        self.assertIn("completion_before_created", codes)
        self.assertIn("date_before_created", codes)

    def test_reserve_record_entry_id_also_prepares_system_dates(self):
        with tempfile.TemporaryDirectory() as folder:
            registry = SQLiteIDRegistry(Path(folder) / "ids.sqlite3")
            record = reserve_record_entry_id(
                "sales_targets",
                {"Target Name": "Annual Goal", "Last Updated Date": self.YESTERDAY},
                registry, today=self.TODAY,
            )
            self.assertEqual(record["Target ID"], "TGT-0001")
            self.assertEqual(record["Last Updated Date"], self.TODAY)


if __name__ == "__main__":
    unittest.main()

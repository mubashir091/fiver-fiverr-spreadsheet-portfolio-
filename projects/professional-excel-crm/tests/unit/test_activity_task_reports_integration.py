"""Tests for Activities & Engagement and Tasks & Follow-ups report integration."""
import unittest
from openpyxl import Workbook
from workbook.settings_sheet import build_settings_sheet
from workbook.activities_sheet import build_activities_sheet
from workbook.activities_settings_integration import connect_activities_sheet_to_settings
from workbook.tasks_sheet import build_tasks_sheet
from workbook.tasks_settings_integration import connect_tasks_sheet_to_settings
from workbook.reports_sheet import build_reports_sheet
from workbook.activity_task_reports_integration import connect_activity_task_reports


class TestActivityTaskReportsIntegration(unittest.TestCase):
    def setUp(self):
        self.wb = Workbook()
        self.wb.remove(self.wb.active)
        self.settings = build_settings_sheet(self.wb)
        self.activities = build_activities_sheet(self.wb, rows=10)
        self.tasks = build_tasks_sheet(self.wb, rows=10)
        connect_activities_sheet_to_settings(self.wb, activities_result=self.activities, settings_result=self.settings)
        connect_tasks_sheet_to_settings(self.wb, tasks_result=self.tasks, settings_result=self.settings)
        self.reports = build_reports_sheet(
            self.wb, detail_rows=10, report_keys=("activities_engagement", "tasks_followups")
        )
        self.connected = connect_activity_task_reports(
            self.wb, activities_result=self.activities, tasks_result=self.tasks,
            settings_result=self.settings, reports_result=self.reports,
        )
        self.ws = self.reports["worksheet"]

    def test_both_reports_connect_to_approved_registers(self):
        self.assertEqual(set(self.connected), {"activities_engagement", "tasks_followups"})
        self.assertEqual(self.activities["table_name"], "tblActivities")
        self.assertEqual(self.tasks["table_name"], "tblTasks")
        self.assertEqual(set(self.ws.tables), {
            self.reports["report_tables"]["activities_engagement"],
            self.reports["report_tables"]["tasks_followups"],
        })

    def test_activity_kpis_use_completed_only_and_settings_semantic_types(self):
        start = self.reports["section_rows"]["activities_engagement"]
        total = self.ws.cell(start+8, 1).value
        calls = self.ws.cell(start+8, 4).value
        self.assertIn("'Settings'!$B$", total)
        self.assertIn("'Activities'!", total)
        self.assertIn('"call"', calls)
        self.assertIn("'Settings'!$B$", calls)
        self.assertIn("$G$" + str(start+4), total)
        self.assertIn("$J$" + str(start+4), total)

    def test_task_kpis_preserve_no_due_date_open_tasks_and_use_status_keys(self):
        start = self.reports["section_rows"]["tasks_followups"]
        opened = self.ws.cell(start+8, 1).value
        overdue = self.ws.cell(start+8, 4).value
        today = self.ws.cell(start+8, 7).value
        self.assertIn("'Settings'!$A$", opened)
        self.assertIn("'Settings'!$B$", opened)
        self.assertIn('AND($A$', opened)
        self.assertIn("TODAY()", overdue)
        self.assertIn("TODAY()", today)
        self.assertIn("$J$" + str(start+4), opened)
        self.assertIn("$G$" + str(start+4), opened)

    def test_detail_tables_are_source_aligned_and_formula_driven(self):
        for key, end_col in (("activities_engagement", "I"), ("tasks_followups", "J")):
            start = self.reports["section_rows"][key]
            header = start + 11
            table = self.ws.tables[self.reports["report_tables"][key]]
            self.assertTrue(table.ref.startswith(f"A{header}"))
            self.assertTrue(table.ref.endswith(f"{end_col}{header+10}"))
            self.assertTrue(self.ws.cell(header+1, 1).value.startswith("=IF(AND("))
            self.assertIn("'Activities'!" if key == "activities_engagement" else "'Follow-ups & Tasks'!",
                          self.ws.cell(header+1, 1).value)

    def test_live_notes_replace_pending_scaffold_messages(self):
        for key in ("activities_engagement", "tasks_followups"):
            start = self.reports["section_rows"][key]
            note_row = start + 11 + 10 + 2
            self.assertIn("LIVE REPORT", self.ws.cell(note_row, 1).value)

    def test_task_owner_and_status_filters_default_to_all(self):
        start = self.reports["section_rows"]["tasks_followups"]
        self.assertEqual(self.ws.cell(start+4, 7).value, "All")
        self.assertEqual(self.ws.cell(start+4, 10).value, "All")

    def test_missing_settings_semantic_tables_fail_closed(self):
        settings = dict(self.settings)
        tables = dict(settings["tables"])
        tables.pop("tblTaskStatuses")
        settings["tables"] = tables
        with self.assertRaisesRegex(ValueError, "Activity Types, Activity Statuses and Task Statuses"):
            connect_activity_task_reports(
                self.wb, activities_result=self.activities, tasks_result=self.tasks,
                settings_result=settings, reports_result=self.reports,
            )


if __name__ == "__main__":
    unittest.main()

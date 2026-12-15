"""Tests for Settings-backed Follow-ups & Tasks dropdowns."""
import unittest

from openpyxl import Workbook

from workbook.settings_sheet import build_settings_sheet
from workbook.tasks_sheet import build_tasks_sheet
from workbook.tasks_settings_integration import (
    LIST_BINDINGS, connect_tasks_sheet_to_settings,
)


class TestTasksSettingsIntegration(unittest.TestCase):
    def setUp(self):
        self.workbook = Workbook()
        self.workbook.remove(self.workbook.active)
        self.settings = build_settings_sheet(self.workbook)
        self.tasks = build_tasks_sheet(self.workbook, rows=8)

    def connect(self):
        return connect_tasks_sheet_to_settings(
            self.workbook, tasks_result=self.tasks, settings_result=self.settings
        )

    def test_connects_four_settings_backed_lists(self):
        result = self.connect()
        self.assertEqual(set(result["defined_names"]), set(LIST_BINDINGS))
        self.assertEqual(set(result["settings_tables"]), {
            "tblTaskTypes", "tblTaskStatuses", "tblTaskPriorities", "tblOwners",
        })
        for name, formula in LIST_BINDINGS.items():
            self.assertEqual(self.workbook.defined_names[name].attr_text, formula)
            self.assertFalse(self.workbook.defined_names[name].attr_text.startswith("="))

    def test_register_and_quick_entry_receive_settings_dropdowns(self):
        self.connect()
        ws = self.tasks["worksheet"]
        first, last = self.tasks["first_data_row"], self.tasks["last_data_row"]
        quick = self.tasks["quick_entry_cells"]
        expected = {
            f"D{first}:D{last}", f"E{first}:E{last}", f"F{first}:F{last}",
            f"J{first}:J{last}", quick["Task Type"], quick["Task Status"],
            quick["Priority"], quick["Assigned To"],
        }
        actual = {
            str(rule.sqref) for rule in ws.data_validations.dataValidation
            if rule.type == "list" and str(rule.formula1).startswith("=")
        }
        self.assertEqual(actual, expected)
        self.assertEqual(len(actual), 8)

    def test_non_list_relationship_and_date_validations_are_preserved(self):
        ws = self.tasks["worksheet"]
        before = [(rule.type, str(rule.sqref), rule.formula1)
                  for rule in ws.data_validations.dataValidation if rule.type != "list"]
        self.connect()
        after = [(rule.type, str(rule.sqref), rule.formula1)
                 for rule in ws.data_validations.dataValidation if rule.type != "list"]
        self.assertEqual(after, before)

    def test_missing_settings_table_fails_closed(self):
        settings = dict(self.settings)
        tables = dict(settings["tables"])
        tables.pop("tblTaskTypes")
        settings["tables"] = tables
        with self.assertRaisesRegex(ValueError, "tblTaskTypes"):
            connect_tasks_sheet_to_settings(
                self.workbook, tasks_result=self.tasks, settings_result=settings
            )

    def test_requires_correct_task_register(self):
        wrong = dict(self.tasks)
        wrong["table_name"] = "tblOther"
        with self.assertRaisesRegex(ValueError, "tblTasks"):
            connect_tasks_sheet_to_settings(
                self.workbook, tasks_result=wrong, settings_result=self.settings
            )


if __name__ == "__main__":
    unittest.main()

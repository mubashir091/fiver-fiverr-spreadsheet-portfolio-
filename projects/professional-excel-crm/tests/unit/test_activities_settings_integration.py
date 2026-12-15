"""Tests for the Settings-connected Activities worksheet dropdowns."""
import unittest

from openpyxl import Workbook

from workbook.activities_sheet import build_activities_sheet
from workbook.activities_settings_integration import (
    LIST_BINDINGS,
    connect_activities_sheet_to_settings,
)
from workbook.settings_sheet import build_settings_sheet


class TestActivitiesSettingsIntegration(unittest.TestCase):
    def setUp(self):
        self.workbook = Workbook()
        self.workbook.remove(self.workbook.active)
        self.settings = build_settings_sheet(self.workbook)
        self.activities = build_activities_sheet(self.workbook, rows=8)

    def connect(self):
        return connect_activities_sheet_to_settings(
            self.workbook,
            activities_result=self.activities,
            settings_result=self.settings,
        )

    def test_connects_all_five_settings_backed_lists(self):
        result = self.connect()
        self.assertEqual(set(result["defined_names"]), set(LIST_BINDINGS))
        self.assertEqual(set(result["settings_tables"]), {
            "tblActivityTypes", "tblActivityStatuses", "tblActivityDirections",
            "tblActivityOutcomes", "tblOwners",
        })
        for name, formula in LIST_BINDINGS.items():
            self.assertEqual(self.workbook.defined_names[name].attr_text, formula)
            self.assertFalse(self.workbook.defined_names[name].attr_text.startswith("="))

    def test_register_and_quick_entry_receive_live_dropdowns(self):
        self.connect()
        ws = self.activities["worksheet"]
        first, last = self.activities["first_data_row"], self.activities["last_data_row"]
        expected = {
            f"D{first}:D{last}", f"G{first}:G{last}", f"H{first}:H{last}",
            f"I{first}:I{last}", f"O{first}:O{last}",
            self.activities["quick_entry_cells"]["Activity Type"],
            self.activities["quick_entry_cells"]["Activity Status"],
            self.activities["quick_entry_cells"]["Direction"],
            self.activities["quick_entry_cells"]["Outcome"],
            self.activities["quick_entry_cells"]["Activity Owner"],
        }
        actual = {
            str(rule.sqref) for rule in ws.data_validations.dataValidation
            if rule.type == "list" and str(rule.formula1).startswith("=")
        }
        self.assertEqual(actual, expected)
        self.assertEqual(len(actual), 10)

    def test_integration_preserves_non_list_validation_rules(self):
        ws = self.activities["worksheet"]
        before = [rule.type for rule in ws.data_validations.dataValidation if rule.type != "list"]
        self.connect()
        after = [rule.type for rule in ws.data_validations.dataValidation if rule.type != "list"]
        self.assertEqual(after, before)

    def test_missing_settings_table_fails_closed(self):
        settings = dict(self.settings)
        tables = dict(settings["tables"])
        tables.pop("tblActivityTypes")
        settings["tables"] = tables
        with self.assertRaisesRegex(ValueError, "tblActivityTypes"):
            connect_activities_sheet_to_settings(
                self.workbook, activities_result=self.activities, settings_result=settings
            )

    def test_requires_both_sheets_and_correct_activity_result(self):
        wrong = dict(self.activities)
        wrong["table_name"] = "tblOther"
        with self.assertRaisesRegex(ValueError, "tblActivities"):
            connect_activities_sheet_to_settings(
                self.workbook, activities_result=wrong, settings_result=self.settings
            )


if __name__ == "__main__":
    unittest.main()

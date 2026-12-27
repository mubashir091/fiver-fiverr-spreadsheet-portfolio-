"""Tests for the Activities worksheet layout and validation scaffold."""
import unittest

from openpyxl import Workbook
from openpyxl.utils.cell import coordinate_from_string

from workbook.activities_sheet import (
    ACTIVITY_STATUSES, HEADERS, INPUT_COLUMNS, SYSTEM_COLUMNS,
    build_activities_sheet,
)


class TestActivitiesWorksheet(unittest.TestCase):
    def setUp(self):
        self.workbook = Workbook()
        self.workbook.remove(self.workbook.active)

    def test_builds_approved_register_and_entry_panel(self):
        result = build_activities_sheet(self.workbook, rows=12)
        ws = result["worksheet"]
        self.assertEqual(ws.title, "Activities")
        self.assertEqual(tuple(ws.cell(20, col).value for col in range(1, 19)), HEADERS)
        self.assertEqual(result["table_name"], "tblActivities")
        self.assertEqual(ws.tables["tblActivities"].ref, "A20:R32")
        self.assertEqual(result["first_data_row"], 21)
        self.assertEqual(result["last_data_row"], 32)
        self.assertIn("Activity Date", result["quick_entry_cells"])
        self.assertIn("Activity Owner", result["quick_entry_cells"])
        self.assertIn("Contact ID", result["quick_entry_cells"])
        self.assertIn("Contact Name (auto)", result["quick_entry_cells"])

    def test_system_fields_are_locked_and_entry_fields_are_editable(self):
        result = build_activities_sheet(self.workbook, rows=2)
        ws = result["worksheet"]
        row = result["first_data_row"]
        for field in SYSTEM_COLUMNS:
            col = HEADERS.index(field) + 1
            self.assertTrue(ws.cell(row, col).protection.locked, field)
        for field in INPUT_COLUMNS:
            col = HEADERS.index(field) + 1
            self.assertFalse(ws.cell(row, col).protection.locked, field)

    def test_uses_required_and_relationship_validations(self):
        result = build_activities_sheet(self.workbook, rows=4)
        ws = result["worksheet"]
        validations = ws.data_validations.dataValidation
        self.assertGreaterEqual(len(validations), 12)
        duplicate_rules = [rule for rule in validations if rule.type == "custom" and "COUNTIF" in (rule.formula1 or "")]
        self.assertEqual(len(duplicate_rules), 1)
        self.assertTrue(any("COUNTIF" in rule.formula[0] for rules in ws.conditional_formatting._cf_rules.values() for rule in rules))
        self.assertTrue(any(v.type == "custom" and "OR(" in v.formula1 for v in validations))
        quick = result["quick_entry_cells"]
        quick_link_ranges = {quick[field] for field in ("Lead ID", "Customer ID", "Deal ID", "Task ID")}
        quick_link_rules = {
            str(v.sqref): v for v in validations
            if v.type == "custom" and str(v.sqref) in quick_link_ranges
        }
        self.assertEqual(set(quick_link_rules), quick_link_ranges)
        register_link_rule = next(
            v for v in validations
            if v.type == "custom" and str(v.sqref) == f"J{result['first_data_row']}:M{result['last_data_row']}"
        )
        self.assertIn("OR(", register_link_rule.formula1)
        for rule in quick_link_rules.values():
            for field in ("Lead ID", "Customer ID", "Deal ID"):
                col_letter, row_number = coordinate_from_string(quick[field])
                self.assertIn(f"${col_letter}${row_number}", rule.formula1)
            self.assertIn("OR(", rule.formula1)
        register_first = result["first_data_row"]
        for col in ("J", "K", "L"):
            self.assertIn(f"${col}{register_first}", register_link_rule.formula1)
        self.assertIn("OR(", register_link_rule.formula1)
        self.assertTrue(any(v.type == "list" and v.formula1 == '"' + ",".join(ACTIVITY_STATUSES) + '"' for v in validations))
        self.assertFalse(ws.protection.sheet)

    def test_duplicate_sheet_is_not_overwritten(self):
        build_activities_sheet(self.workbook)
        with self.assertRaises(ValueError):
            build_activities_sheet(self.workbook)

    def test_invalid_row_count_is_rejected(self):
        with self.assertRaises(ValueError):
            build_activities_sheet(self.workbook, rows=0)


if __name__ == "__main__":
    unittest.main()

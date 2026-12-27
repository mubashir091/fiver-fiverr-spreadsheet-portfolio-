"""Tests for the approved Contacts worksheet scaffold."""
import io
import unittest

from openpyxl import Workbook, load_workbook

from workbook.contacts_sheet import (
    HEADERS, INPUT_COLUMNS, REQUIRED_COLUMNS, build_contacts_sheet,
)


class TestContactsWorksheet(unittest.TestCase):
    def setUp(self):
        self.workbook = Workbook()
        self.workbook.remove(self.workbook.active)
        self.result = build_contacts_sheet(self.workbook, rows=8)
        self.ws = self.result["worksheet"]

    def test_exact_approved_columns_and_table(self):
        self.assertEqual(self.ws.max_column, 8)
        self.assertEqual(
            [self.ws.cell(self.result["header_row"], col).value for col in range(1, 9)],
            list(HEADERS),
        )
        self.assertEqual(list(self.ws.tables.keys()), ["tblContacts"])
        self.assertEqual(self.ws.tables["tblContacts"].ref, "A5:H13")
        self.assertEqual(self.ws.freeze_panes, "A6")

    def test_all_fields_are_editable_and_customer_id_is_required(self):
        self.assertEqual(INPUT_COLUMNS, HEADERS)
        self.assertEqual(REQUIRED_COLUMNS, ("Customer ID",))
        first = self.result["first_data_row"]
        for col in range(1, 9):
            self.assertFalse(self.ws.cell(first, col).protection.locked)
        self.assertFalse(self.ws.protection.sheet)
        self.assertIn("Customer ID must refer to an existing Customers record", self.ws["A3"].value)

    def test_duplicate_id_validation_and_conditional_formatting_exist(self):
        first, last = self.result["first_data_row"], self.result["last_data_row"]
        duplicate_rules = [
            rule for rule in self.ws.data_validations.dataValidation
            if rule.type == "custom" and "COUNTIF" in (rule.formula1 or "")
        ]
        self.assertEqual(len(duplicate_rules), 1)
        self.assertEqual(str(duplicate_rules[0].sqref), f"A{first}:A{last}")
        self.assertTrue(any(
            "COUNTIF" in rule.formula[0]
            for rules in self.ws.conditional_formatting._cf_rules.values()
            for rule in rules
        ))

    def test_save_reload_preserves_table_duplicate_controls_and_editability(self):
        stream = io.BytesIO()
        self.workbook.save(stream)
        stream.seek(0)
        ws = load_workbook(stream)["Contacts"]
        self.assertIn("tblContacts", ws.tables)
        self.assertEqual(ws.tables["tblContacts"].ref, "A5:H13")
        self.assertFalse(ws.protection.sheet)
        self.assertTrue(any(
            rule.type == "custom" and "COUNTIF" in (rule.formula1 or "")
            for rule in ws.data_validations.dataValidation
        ))
        self.assertEqual(len(ws.conditional_formatting), 1)
        self.assertFalse(ws["A6"].protection.locked)
        self.assertFalse(ws["B6"].protection.locked)

    def test_duplicate_sheet_and_invalid_row_count_are_rejected(self):
        with self.assertRaisesRegex(ValueError, "refusing to overwrite"):
            build_contacts_sheet(self.workbook)
        with self.assertRaisesRegex(ValueError, "rows must be at least 1"):
            build_contacts_sheet(Workbook(), rows=0)


if __name__ == "__main__":
    unittest.main()

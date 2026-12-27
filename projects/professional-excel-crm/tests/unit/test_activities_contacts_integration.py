"""Tests for Activities → Contacts relationship integration."""
import io
import unittest

from openpyxl import Workbook, load_workbook

from workbook.activities_sheet import HEADERS, build_activities_sheet
from workbook.activities_contacts_integration import (
    CONTACT_ID_OPTIONS_FORMULA,
    connect_activities_to_contacts,
)
from workbook.contacts_relationships_integration import connect_contacts_to_customers
from workbook.contacts_sheet import build_contacts_sheet
from workbook.customers_sheet import build_customers_sheet


class TestActivitiesContactsIntegration(unittest.TestCase):
    def setUp(self):
        self.workbook = Workbook()
        self.workbook.remove(self.workbook.active)
        self.customers = build_customers_sheet(self.workbook, rows=6)
        self.contacts = build_contacts_sheet(self.workbook, rows=6)
        self.activities = build_activities_sheet(self.workbook, rows=6)
        connect_contacts_to_customers(
            self.workbook,
            customers_result=self.customers,
            contacts_result=self.contacts,
        )

    def connect(self):
        return connect_activities_to_contacts(
            self.workbook,
            activities_result=self.activities,
            contacts_result=self.contacts,
        )

    def test_uses_contact_id_in_approved_eighteen_column_schema(self):
        self.assertEqual(len(HEADERS), 18)
        self.assertIn("Contact ID", HEADERS)
        self.assertNotIn("Contact Person", HEADERS)
        self.assertEqual(HEADERS[13], "Contact ID")
        self.connect()

    def test_adds_dynamic_contact_dropdown_to_register_and_quick_entry(self):
        result = self.connect()
        ws = self.activities["worksheet"]
        ranges = {
            str(rule.sqref) for rule in ws.data_validations.dataValidation
            if rule.type == "list" and rule.formula1 == "=ContactIDOptions"
        }
        self.assertEqual(ranges, set(result["validation_ranges"]))
        self.assertEqual(
            self.workbook.defined_names["ContactIDOptions"].attr_text,
            "'Contacts'!$A$" + str(self.contacts["first_data_row"]) + ":$A$" + str(self.contacts["last_data_row"]),
        )
        self.assertFalse(self.workbook.defined_names["ContactIDOptions"].attr_text.startswith("="))
        self.assertFalse(self.workbook.defined_names["ContactIDColumn"].attr_text.startswith("="))
        self.assertFalse(self.workbook.defined_names["ContactCustomerIDColumn"].attr_text.startswith("="))

    def test_automatic_name_preview_is_formula_and_locked(self):
        self.connect()
        ws = self.activities["worksheet"]
        cell = ws[self.activities["quick_entry_cells"]["Contact Name (auto)"]]
        self.assertIn("INDEX(Contacts!$C:$C", cell.value)
        self.assertIn("INDEX(Contacts!$D:$D", cell.value)
        self.assertTrue(cell.protection.locked)

    def test_contact_dropdown_is_not_overlapped_and_mismatches_are_highlighted(self):
        result = self.connect()
        ws = self.activities["worksheet"]
        list_rules = [
            rule for rule in ws.data_validations.dataValidation
            if rule.type == "list" and rule.formula1 == "=ContactIDOptions"
        ]
        self.assertEqual(
            {str(rule.sqref) for rule in list_rules},
            set(result["validation_ranges"]),
        )
        self.assertFalse(any(
            rule.type == "custom" and (
                str(rule.sqref) == result["relationship_validation_range"]
                or str(rule.sqref) == self.activities["quick_entry_cells"]["Contact ID"]
            )
            for rule in ws.data_validations.dataValidation
        ))
        self.assertIn("INDIRECT", result["mismatch_formula"])
        self.assertIn("'Contacts'!$A$", result["mismatch_formula"])
        self.assertIn("'Contacts'!$B$", result["mismatch_formula"])
        self.assertTrue(any(
            "INDIRECT" in rule.formula[0]
            for rules in ws.conditional_formatting._cf_rules.values()
            for rule in rules
        ))

    def test_duplicate_activity_id_controls_and_unprotected_sheet_remain(self):
        self.connect()
        ws = self.activities["worksheet"]
        self.assertFalse(ws.protection.sheet)
        self.assertTrue(any(
            "COUNTIF" in rule.formula[0]
            for rules in ws.conditional_formatting._cf_rules.values()
            for rule in rules
        ))

    def test_save_reload_preserves_contact_relationship_controls(self):
        self.connect()
        buffer = io.BytesIO()
        self.workbook.save(buffer)
        buffer.seek(0)
        loaded = load_workbook(buffer)
        ws = loaded["Activities"]
        self.assertIn("ContactIDOptions", loaded.defined_names)
        self.assertTrue(any(
            rule.type == "list" and rule.formula1 == "=ContactIDOptions"
            for rule in ws.data_validations.dataValidation
        ))

    def test_rejects_wrong_source_tables(self):
        wrong = dict(self.contacts)
        wrong["table_name"] = "tblOther"
        with self.assertRaisesRegex(ValueError, "tblContacts"):
            connect_activities_to_contacts(
                self.workbook,
                activities_result=self.activities,
                contacts_result=wrong,
            )


if __name__ == "__main__":
    unittest.main()

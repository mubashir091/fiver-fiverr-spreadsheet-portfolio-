"""Tests for the Contacts-to-Customers relationship dropdown."""
import io
import unittest

from openpyxl import Workbook, load_workbook

from workbook.contacts_relationships_integration import (
    CUSTOMER_ID_OPTIONS_FORMULA,
    connect_contacts_to_customers,
)
from workbook.contacts_sheet import build_contacts_sheet
from workbook.customers_sheet import build_customers_sheet


class TestContactsCustomerRelationship(unittest.TestCase):
    def setUp(self):
        self.workbook = Workbook()
        self.workbook.remove(self.workbook.active)
        self.customers = build_customers_sheet(self.workbook, rows=5)
        self.contacts = build_contacts_sheet(self.workbook, rows=5)

    def connect(self):
        return connect_contacts_to_customers(
            self.workbook,
            customers_result=self.customers,
            contacts_result=self.contacts,
        )

    def test_dynamic_customer_id_source_and_required_dropdown(self):
        result = self.connect()
        self.assertEqual(
            self.workbook.defined_names["CustomerIDOptions"].attr_text,
            CUSTOMER_ID_OPTIONS_FORMULA,
        )
        self.assertFalse(self.workbook.defined_names["CustomerIDOptions"].attr_text.startswith("="))
        rules = [
            rule for rule in self.contacts["worksheet"].data_validations.dataValidation
            if rule.type == "list" and rule.formula1 == "=CustomerIDOptions"
        ]
        self.assertEqual(len(rules), 1)
        self.assertEqual(str(rules[0].sqref), result["validation_range"])
        self.assertEqual(result["validation_range"],
                         f"B{self.contacts['first_data_row']}:B{self.contacts['last_data_row']}")
        self.assertFalse(rules[0].allow_blank)
        self.assertTrue(rules[0].showErrorMessage)
        self.assertEqual(rules[0].errorStyle, "stop")

    def test_invalid_pasted_or_deleted_customer_ids_are_highlighted(self):
        result = self.connect()
        ws = self.contacts["worksheet"]
        rules = [
            rule
            for ranges in ws.conditional_formatting._cf_rules.values()
            for rule in ranges
            if "COUNTIF(CustomerIDOptions" in rule.formula[0]
        ]
        self.assertEqual(len(rules), 1)
        self.assertEqual(rules[0].formula[0], result["invalid_link_formula"])
        self.assertIn("existing Customer ID", ws.cell(self.contacts["header_row"], 2).comment.text)

    def test_existing_duplicate_contact_id_controls_are_preserved(self):
        self.connect()
        ws = self.contacts["worksheet"]
        self.assertTrue(any(
            rule.type == "custom" and "COUNTIF" in (rule.formula1 or "")
            for rule in ws.data_validations.dataValidation
        ))
        self.assertTrue(any(
            "COUNTIF" in rule.formula[0]
            for ranges in ws.conditional_formatting._cf_rules.values()
            for rule in ranges
        ))

    def test_wrong_source_table_fails_closed(self):
        wrong = dict(self.customers)
        wrong["table_name"] = "tblOther"
        with self.assertRaisesRegex(ValueError, "tblCustomers"):
            connect_contacts_to_customers(
                self.workbook,
                customers_result=wrong,
                contacts_result=self.contacts,
            )

    def test_save_reload_preserves_dropdown_name_and_validation(self):
        self.connect()
        stream = io.BytesIO()
        self.workbook.save(stream)
        stream.seek(0)
        loaded = load_workbook(stream)
        self.assertEqual(
            loaded.defined_names["CustomerIDOptions"].attr_text,
            CUSTOMER_ID_OPTIONS_FORMULA,
        )
        ws = loaded["Contacts"]
        self.assertTrue(any(
            rule.type == "list" and rule.formula1 == "=CustomerIDOptions"
            and str(rule.sqref) == "B6:B10"
            for rule in ws.data_validations.dataValidation
        ))
        self.assertTrue(any(
            "COUNTIF(CustomerIDOptions" in rule.formula[0]
            for ranges in ws.conditional_formatting._cf_rules.values()
            for rule in ranges
        ))


if __name__ == "__main__":
    unittest.main()

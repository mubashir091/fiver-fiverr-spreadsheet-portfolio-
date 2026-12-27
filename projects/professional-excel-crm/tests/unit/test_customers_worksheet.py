"""Tests for the Customers worksheet presentation and validation scaffold."""
import io
import unittest

from openpyxl import Workbook, load_workbook

from workbook.customers_sheet import (
    CALCULATED_COLUMNS, HEADERS, INPUT_COLUMNS, REQUIRED_COLUMNS,
    SYSTEM_COLUMNS, build_customers_sheet,
)


class TestCustomersWorksheet(unittest.TestCase):
    def setUp(self):
        self.workbook = Workbook()
        self.workbook.remove(self.workbook.active)
        self.result = build_customers_sheet(self.workbook, rows=12)
        self.ws = self.result["worksheet"]

    def test_exact_approved_18_column_register_and_table(self):
        self.assertEqual(self.ws.max_column, 18)
        self.assertEqual(
            [self.ws.cell(self.result["header_row"], col).value for col in range(1, 19)],
            list(HEADERS),
        )
        self.assertEqual(list(self.ws.tables.keys()), ["tblCustomers"])
        self.assertEqual(self.ws.tables["tblCustomers"].ref, "A13:R25")
        self.assertEqual(self.ws.freeze_panes, "A14")

    def test_quick_intake_panel_is_separate_and_has_customer_identity_fields(self):
        self.assertEqual(self.ws["A1"].value, "CUSTOMER MANAGEMENT")
        self.assertEqual(self.ws["A4"].value, "QUICK CUSTOMER INTAKE")
        self.assertIn("Quick intake layout only", self.ws["A3"].value)
        self.assertEqual(self.result["quick_entry_cells"]["Customer Type"], "C6")
        self.assertEqual(self.result["quick_entry_cells"]["First Name"], "G6")
        self.assertEqual(self.result["quick_entry_cells"]["Last Name"], "K6")
        self.assertEqual(self.result["quick_entry_cells"]["Company"], "O6")
        self.assertEqual(self.result["quick_entry_cells"]["Customer Status"], "K8")
        self.assertNotIn("A5:R8", self.ws.tables["tblCustomers"].ref)
        self.assertFalse(self.ws["C6"].protection.locked)
        self.assertFalse(self.ws["K8"].protection.locked)

    def test_reusable_template_styling_and_field_groups(self):
        self.assertEqual(self.result["input_columns"], INPUT_COLUMNS)
        self.assertEqual(self.result["formula_columns"], CALCULATED_COLUMNS)
        self.assertEqual(self.result["required_columns"], REQUIRED_COLUMNS)
        self.assertEqual(self.result["system_columns"], SYSTEM_COLUMNS)
        self.assertEqual(self.ws["D14"].fill.fgColor.rgb[-6:], "FFF8E7")
        self.assertEqual(self.ws["O14"].fill.fgColor.rgb[-6:], "EEF2FF")
        self.assertEqual(self.ws["A14"].fill.fgColor.rgb[-6:], "FFF8E7")
        self.assertEqual(self.ws["A12"].value, "EDITABLE INPUT")
        self.assertEqual(self.ws["D12"].value, "CALCULATED FIELD")
        self.assertEqual(self.ws["G12"].value, "* REQUIRED FIELD")
        self.assertFalse(self.ws.sheet_view.showGridLines)
        self.assertEqual(self.ws.page_setup.orientation, "landscape")
        self.assertEqual(int(self.ws.page_setup.paperSize), int(self.ws.PAPERSIZE_A3))
        self.assertEqual(self.ws.page_setup.fitToWidth, 1)
        self.assertEqual(self.ws.row_dimensions[13].height, 34)
        self.assertEqual(self.ws.row_dimensions[14].height, 28)

    def test_inputs_are_unlocked_and_calculated_or_system_fields_are_locked(self):
        first = self.result["first_data_row"]
        index = {name: col + 1 for col, name in enumerate(HEADERS)}
        for name in INPUT_COLUMNS:
            self.assertFalse(self.ws.cell(first, index[name]).protection.locked, name)
        for name in CALCULATED_COLUMNS + SYSTEM_COLUMNS:
            self.assertTrue(self.ws.cell(first, index[name]).protection.locked, name)
        self.assertFalse(self.ws.protection.sheet)
        self.assertFalse(self.ws.protection.autoFilter)
        self.assertFalse(self.ws.protection.sort)

    def test_validation_covers_dates_types_status_and_conditional_identity(self):
        validations = self.ws.data_validations.dataValidation
        self.assertEqual(len(validations), 10)
        duplicate_rules = [rule for rule in validations if rule.type == "custom" and "COUNTIF" in (rule.formula1 or "")]
        self.assertEqual(len(duplicate_rules), 1)
        self.assertTrue(any("COUNTIF" in rule.formula[0] for rules in self.ws.conditional_formatting._cf_rules.values() for rule in rules))
        observed = {(item.type, str(item.sqref)) for item in validations}
        self.assertIn(("date", "B14:B25"), observed)
        self.assertIn(("list", "H14:H25"), observed)
        self.assertIn(("date", "L14:L25"), observed)
        self.assertIn(("list", "M14:M25"), observed)
        self.assertIn(("custom", "H14:H25"), observed)
        self.assertIn(("custom", "D14:E25"), observed)
        self.assertIn(("custom", "G14:G25"), observed)
        self.assertTrue(all(item.showErrorMessage for item in validations))
        type_rule = next(item for item in validations if str(item.sqref) == "H14:H25" and item.type == "custom")
        self.assertIn('"Business"', type_rule.formula1)
        self.assertIn('"Individual"', type_rule.formula1)

    def test_system_fields_and_derived_dates_are_not_falsely_populated(self):
        first = self.result["first_data_row"]
        for col in (1, 3, 15, 16, 18):
            self.assertIsNone(self.ws.cell(first, col).value)
        self.assertIn("not yet connected", self.ws[self.result["note_row"]][0].value)
        self.assertGreaterEqual(len(self.ws.conditional_formatting), 2)

    def test_save_reload_preserves_table_validation_protection_and_layout(self):
        stream = io.BytesIO()
        self.workbook.save(stream)
        stream.seek(0)
        loaded = load_workbook(stream)
        ws = loaded["Customers"]
        self.assertIn("tblCustomers", ws.tables)
        self.assertEqual(ws.tables["tblCustomers"].ref, "A13:R25")
        self.assertEqual(len(ws.data_validations.dataValidation), 10)
        self.assertFalse(ws.protection.sheet)
        self.assertEqual(ws.freeze_panes, "A14")
        self.assertEqual(ws["J14"].number_format, "@")
        self.assertEqual(ws["L14"].number_format, "dd-mmm-yyyy")

    def test_duplicate_sheet_and_invalid_row_count_are_rejected(self):
        with self.assertRaisesRegex(ValueError, "refusing to overwrite"):
            build_customers_sheet(self.workbook)
        with self.assertRaisesRegex(ValueError, "rows must be at least 1"):
            build_customers_sheet(Workbook(), rows=0)


if __name__ == "__main__":
    unittest.main()

"""Tests for the Sales Targets worksheet layout and validation scaffold."""
import io
import unittest

from openpyxl import Workbook, load_workbook

from workbook.sales_targets_sheet import (
    CALCULATED_COLUMNS, HEADERS, INPUT_COLUMNS, REQUIRED_COLUMNS,
    build_sales_targets_sheet,
)


class TestSalesTargetsWorksheet(unittest.TestCase):
    def setUp(self):
        self.workbook = Workbook()
        self.workbook.remove(self.workbook.active)
        self.result = build_sales_targets_sheet(self.workbook, rows=12)
        self.ws = self.result["worksheet"]

    def test_exact_approved_sixteen_column_structure(self):
        self.assertEqual(self.ws.max_column, 16)
        self.assertEqual(
            [self.ws.cell(self.result["header_row"], col).value for col in range(1, 17)],
            list(HEADERS),
        )
        self.assertEqual(list(self.ws.tables.keys()), ["tblSalesTargets"])
        self.assertEqual(self.ws.tables["tblSalesTargets"].ref, "A5:P17")

    def test_reusable_data_entry_template_is_applied(self):
        self.assertEqual(self.result["input_columns"], INPUT_COLUMNS)
        self.assertEqual(self.result["formula_columns"], CALCULATED_COLUMNS)
        self.assertEqual(self.result["required_columns"], REQUIRED_COLUMNS)
        self.assertEqual(self.ws.freeze_panes, "A6")
        self.assertEqual(self.ws["D4"].value, "SYSTEM-MANAGED FIELD")
        self.assertEqual(self.ws.page_setup.orientation, "landscape")
        self.assertEqual(int(self.ws.page_setup.paperSize), int(self.ws.PAPERSIZE_A3))
        self.assertEqual(self.ws.page_setup.fitToWidth, 1)
        self.assertFalse(self.ws.sheet_view.showGridLines)

    def test_input_and_calculated_columns_are_distinguished_and_protected(self):
        first = self.result["first_data_row"]
        for col in range(2, 10):
            self.assertFalse(self.ws.cell(first, col).protection.locked)
        for col in (10, 11, 12, 13, 14, 15, 16):
            self.assertTrue(self.ws.cell(first, col).protection.locked)
        self.assertFalse(self.ws.cell(first, 1).protection.locked)
        self.assertFalse(self.ws.protection.sheet)
        self.assertFalse(self.ws.protection.autoFilter)
        self.assertFalse(self.ws.protection.sort)

    def test_validation_covers_scope_period_dates_and_positive_targets(self):
        validations = self.ws.data_validations.dataValidation
        self.assertEqual(len(validations), 8)
        duplicate_rules = [rule for rule in validations if rule.type == "custom" and "COUNTIF" in (rule.formula1 or "")]
        self.assertEqual(len(duplicate_rules), 1)
        self.assertTrue(any("COUNTIF" in rule.formula[0] for rules in self.ws.conditional_formatting._cf_rules.values() for rule in rules))
        observed = {(item.type, str(item.sqref)) for item in validations}
        self.assertIn(("textLength", "B6:C17"), observed)
        self.assertIn(("list", "D6:D17"), observed)
        self.assertIn(("list", "E6:E17"), observed)
        self.assertIn(("date", "F6:G17"), observed)
        self.assertIn(("custom", "F6:G17"), observed)
        self.assertIn(("decimal", "H6:H17"), observed)
        self.assertIn(("whole", "I6:I17"), observed)
        self.assertTrue(all(item.showErrorMessage for item in validations))

    def test_calculated_fields_are_explicitly_deferred_not_falsely_populated(self):
        first = self.result["first_data_row"]
        for col in range(10, 16):
            self.assertIsNone(self.ws.cell(first, col).value)
        self.assertIn("trusted CRM report service", self.ws[self.result["note_row"]][0].value)
        for col in range(1, 17):
            self.assertIsNotNone(self.ws.cell(5, col).comment)

    def test_duplicate_sheet_is_not_overwritten(self):
        with self.assertRaisesRegex(ValueError, "refusing to overwrite"):
            build_sales_targets_sheet(self.workbook)

    def test_invalid_row_count_is_rejected(self):
        with self.assertRaisesRegex(ValueError, "rows must be at least 1"):
            build_sales_targets_sheet(Workbook(), rows=0)

    def test_save_reload_preserves_table_validation_protection_and_formatting(self):
        stream = io.BytesIO()
        self.workbook.save(stream)
        stream.seek(0)
        loaded = load_workbook(stream)
        ws = loaded["Sales Targets"]
        self.assertIn("tblSalesTargets", ws.tables)
        self.assertEqual(len(ws.data_validations.dataValidation), 8)
        self.assertFalse(ws.protection.sheet)
        self.assertEqual(ws["H6"].number_format, '#,##0.00;[Red](#,##0.00);-')
        self.assertEqual(ws["L6"].number_format, "0.0%")
        self.assertEqual(ws.freeze_panes, "A6")


if __name__ == "__main__":
    unittest.main()

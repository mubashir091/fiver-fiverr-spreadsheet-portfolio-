"""Tests for the Leads worksheet presentation and validation scaffold."""
import io
import unittest

from openpyxl import Workbook, load_workbook

from workbook.leads_sheet import (
    CALCULATED_COLUMNS, HEADERS, INPUT_COLUMNS, REQUIRED_COLUMNS,
    SYSTEM_COLUMNS, build_leads_sheet,
)


class TestLeadsWorksheet(unittest.TestCase):
    def setUp(self):
        self.workbook = Workbook()
        self.workbook.remove(self.workbook.active)
        self.result = build_leads_sheet(self.workbook, rows=12)
        self.ws = self.result["worksheet"]

    def test_exact_approved_21_column_register_and_table(self):
        self.assertEqual(self.ws.max_column, 21)
        self.assertEqual(
            [self.ws.cell(self.result["header_row"], col).value for col in range(1, 22)],
            list(HEADERS),
        )
        self.assertEqual(list(self.ws.tables.keys()), ["tblLeads"])
        self.assertEqual(self.ws.tables["tblLeads"].ref, "A13:U25")
        self.assertEqual(self.ws.freeze_panes, "A14")

    def test_quick_intake_panel_is_separate_from_register(self):
        self.assertEqual(self.ws["A1"].value, "LEAD MANAGEMENT")
        self.assertEqual(self.ws["A4"].value, "QUICK LEAD INTAKE")
        self.assertIn("Quick intake layout only", self.ws["A3"].value)
        self.assertEqual(self.result["quick_entry_cells"]["First Name"], "C6")
        self.assertEqual(self.result["quick_entry_cells"]["Company"], "K6")
        self.assertEqual(self.result["quick_entry_cells"]["Lead Source"], "C8")
        self.assertEqual(self.result["quick_entry_cells"]["Status"], "K8")
        self.assertEqual(self.result["quick_entry_cells"]["Estimated Value"], "S8")
        self.assertNotIn("A5:U8", self.ws.tables["tblLeads"].ref)
        self.assertFalse(self.ws["C6"].protection.locked)
        self.assertFalse(self.ws["K8"].protection.locked)

    def test_reusable_data_entry_template_styling_and_field_groups(self):
        self.assertEqual(self.result["input_columns"], INPUT_COLUMNS)
        self.assertEqual(self.result["formula_columns"], CALCULATED_COLUMNS)
        self.assertEqual(self.result["required_columns"], REQUIRED_COLUMNS)
        self.assertEqual(self.result["system_columns"], SYSTEM_COLUMNS)
        self.assertEqual(self.ws["C14"].fill.fgColor.rgb[-6:], "FFF8E7")
        self.assertEqual(self.ws["P14"].fill.fgColor.rgb[-6:], "EEF2FF")
        self.assertFalse(self.ws.sheet_view.showGridLines)
        self.assertEqual(self.ws.page_setup.orientation, "landscape")
        self.assertEqual(int(self.ws.page_setup.paperSize), int(self.ws.PAPERSIZE_A3))
        self.assertEqual(self.ws.page_setup.fitToWidth, 1)
        self.assertEqual(self.ws.row_dimensions[13].height, 34)
        self.assertEqual(self.ws.row_dimensions[14].height, 28)
        self.assertIn("A12:C12", {str(item) for item in self.ws.merged_cells.ranges})
        self.assertIn("D12:F12", {str(item) for item in self.ws.merged_cells.ranges})
        self.assertIn("G12:I12", {str(item) for item in self.ws.merged_cells.ranges})
        self.assertEqual(self.ws["A12"].value, "EDITABLE INPUT")
        self.assertEqual(self.ws["D12"].value, "CALCULATED FIELD")
        self.assertEqual(self.ws["G12"].value, "* REQUIRED FIELD")

    def test_user_inputs_are_unlocked_and_calculated_system_fields_are_locked(self):
        first = self.result["first_data_row"]
        header_to_col = {name: index + 1 for index, name in enumerate(HEADERS)}
        for name in INPUT_COLUMNS:
            self.assertFalse(self.ws.cell(first, header_to_col[name]).protection.locked, name)
        for name in CALCULATED_COLUMNS + SYSTEM_COLUMNS:
            self.assertTrue(self.ws.cell(first, header_to_col[name]).protection.locked, name)
        self.assertFalse(self.ws.protection.sheet)
        self.assertFalse(self.ws.protection.autoFilter)
        self.assertFalse(self.ws.protection.sort)

    def test_validation_covers_identity_status_dates_and_values(self):
        validations = self.ws.data_validations.dataValidation
        self.assertEqual(len(validations), 15)
        duplicate_rules = [rule for rule in validations if rule.type == "custom" and "COUNTIF" in (rule.formula1 or "")]
        self.assertEqual(len(duplicate_rules), 1)
        self.assertTrue(any("COUNTIF" in rule.formula[0] for rules in self.ws.conditional_formatting._cf_rules.values() for rule in rules))
        observed = {(item.type, str(item.sqref)) for item in validations}
        self.assertIn(("date", "B14:B25"), observed)
        self.assertIn(("list", "J14:J25"), observed)
        self.assertIn(("list", "L14:L25"), observed)
        self.assertIn(("list", "M14:M25"), observed)
        self.assertIn(("decimal", "N14:N25"), observed)
        self.assertIn(("custom", "C14:F25"), observed)
        self.assertIn(("custom", "L14:L25"), observed)
        self.assertIn(("custom", "T14:T25"), observed)
        self.assertTrue(all(item.showErrorMessage for item in validations))

    def test_dependent_dates_and_system_values_are_not_falsely_populated(self):
        first = self.result["first_data_row"]
        for col in (1, 16, 17, 18, 19, 21):
            self.assertIsNone(self.ws.cell(first, col).value)
        self.assertIn("not yet connected", self.ws[self.result["note_row"]][0].value)
        self.assertGreaterEqual(len(self.ws.conditional_formatting), 2)

    def test_save_reload_preserves_table_validations_protection_and_layout(self):
        stream = io.BytesIO()
        self.workbook.save(stream)
        stream.seek(0)
        loaded = load_workbook(stream)
        ws = loaded["Leads"]
        self.assertIn("tblLeads", ws.tables)
        self.assertEqual(ws.tables["tblLeads"].ref, "A13:U25")
        self.assertEqual(len(ws.data_validations.dataValidation), 15)
        self.assertFalse(ws.protection.sheet)
        self.assertEqual(ws.freeze_panes, "A14")
        self.assertEqual(ws["H14"].number_format, "@")
        self.assertEqual(ws["N14"].number_format, '#,##0.00;[Red](#,##0.00);-')

    def test_duplicate_sheet_and_invalid_row_count_are_rejected(self):
        with self.assertRaisesRegex(ValueError, "refusing to overwrite"):
            build_leads_sheet(self.workbook)
        with self.assertRaisesRegex(ValueError, "rows must be at least 1"):
            build_leads_sheet(Workbook(), rows=0)


if __name__ == "__main__":
    unittest.main()

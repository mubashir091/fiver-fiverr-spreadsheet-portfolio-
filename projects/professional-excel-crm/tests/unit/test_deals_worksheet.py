"""Tests for the Deals & Pipeline worksheet presentation and validation scaffold."""
import io
import unittest

from openpyxl import Workbook, load_workbook

from workbook.deals_sheet import (
    CALCULATED_COLUMNS, HEADERS, INPUT_COLUMNS, REQUIRED_COLUMNS,
    SYSTEM_COLUMNS, STAGE_OPTIONS, build_deals_sheet,
)


class TestDealsWorksheet(unittest.TestCase):
    def setUp(self):
        self.workbook = Workbook()
        self.workbook.remove(self.workbook.active)
        self.result = build_deals_sheet(self.workbook, rows=12)
        self.ws = self.result["worksheet"]

    def test_exact_approved_16_column_register_and_table(self):
        self.assertEqual(self.ws.max_column, 16)
        self.assertEqual(
            [self.ws.cell(self.result["header_row"], col).value for col in range(1, 17)],
            list(HEADERS),
        )
        self.assertEqual(list(self.ws.tables.keys()), ["tblDeals"])
        self.assertEqual(self.ws.tables["tblDeals"].ref, "A13:P25")
        self.assertEqual(self.ws.freeze_panes, "A14")

    def test_quick_intake_panel_is_separate_and_includes_both_relationships(self):
        self.assertEqual(self.ws["A1"].value, "DEALS & PIPELINE")
        self.assertEqual(self.ws["A4"].value, "QUICK DEAL INTAKE")
        self.assertIn("Quick intake layout only", self.ws["A3"].value)
        expected = {
            "Deal Name": "C6", "Lead ID": "G6", "Customer ID": "K6",
            "Deal Stage": "O6", "Deal Value": "C8",
            "Expected Close Date": "G8", "Deal Owner": "K8", "Next Step": "O8",
        }
        for field, cell in expected.items():
            self.assertEqual(self.result["quick_entry_cells"][field], cell)
            self.assertFalse(self.ws[cell].protection.locked)
        self.assertNotIn("A5:P8", self.ws.tables["tblDeals"].ref)

    def test_reusable_template_styling_and_field_groups(self):
        self.assertEqual(self.result["input_columns"], INPUT_COLUMNS)
        self.assertEqual(self.result["formula_columns"], CALCULATED_COLUMNS)
        self.assertEqual(self.result["required_columns"], REQUIRED_COLUMNS)
        self.assertEqual(self.result["system_columns"], SYSTEM_COLUMNS)
        self.assertEqual(self.ws["B14"].fill.fgColor.rgb[-6:], "FFF8E7")
        self.assertEqual(self.ws["I14"].fill.fgColor.rgb[-6:], "EEF2FF")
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

    def test_input_fields_editable_and_calculated_system_fields_locked(self):
        first = self.result["first_data_row"]
        index = {name: col + 1 for col, name in enumerate(HEADERS)}
        for name in INPUT_COLUMNS:
            self.assertFalse(self.ws.cell(first, index[name]).protection.locked, name)
        for name in CALCULATED_COLUMNS + SYSTEM_COLUMNS:
            self.assertTrue(self.ws.cell(first, index[name]).protection.locked, name)
        self.assertFalse(self.ws.protection.sheet)
        self.assertFalse(self.ws.protection.autoFilter)
        self.assertFalse(self.ws.protection.sort)

    def test_validations_cover_required_fields_relationship_and_closure_states(self):
        validations = self.ws.data_validations.dataValidation
        self.assertEqual(len(validations), 15)
        duplicate_rules = [rule for rule in validations if rule.type == "custom" and "COUNTIF" in (rule.formula1 or "")]
        self.assertEqual(len(duplicate_rules), 1)
        self.assertTrue(any("COUNTIF" in rule.formula[0] for rules in self.ws.conditional_formatting._cf_rules.values() for rule in rules))
        observed = {(item.type, str(item.sqref)) for item in validations}
        self.assertIn(("textLength", "B14:B25"), observed)
        self.assertIn(("date", "F14:F25"), observed)
        self.assertIn(("list", "H14:H25"), observed)
        self.assertIn(("decimal", "J14:J25"), observed)
        self.assertIn(("date", "L14:M25"), observed)
        self.assertIn(("list", "N14:N25"), observed)
        self.assertIn(("custom", "D14:E25"), observed)
        for col in ("H", "L", "M", "N"):
            self.assertIn(("custom", f"{col}14:{col}25"), observed)
        stage_rule = next(
            item for item in validations
            if item.type == "custom" and str(item.sqref) == "H14:H25"
        )
        self.assertIn('"Closed Won"', stage_rule.formula1)
        self.assertIn('"Closed Lost"', stage_rule.formula1)
        stage_list = next(item for item in validations if item.type == "list" and str(item.sqref) == "H14:H25")
        self.assertEqual(stage_list.formula1, '"' + ",".join(STAGE_OPTIONS) + '"')
        self.assertTrue(all(item.showErrorMessage for item in validations))

    def test_calculated_values_and_system_fields_are_not_fabricated(self):
        first = self.result["first_data_row"]
        for col in (1, 9, 11, 16):
            self.assertIsNone(self.ws.cell(first, col).value)
        self.assertIn("not yet connected", self.ws[self.result["note_row"]][0].value)
        self.assertIn("Closure-time Owner/Team attribution", self.ws[self.result["note_row"]][0].value)
        self.assertGreaterEqual(len(self.ws.conditional_formatting), 2)

    def test_save_reload_preserves_table_validations_protection_and_formats(self):
        stream = io.BytesIO()
        self.workbook.save(stream)
        stream.seek(0)
        loaded = load_workbook(stream)
        ws = loaded["Deals & Pipeline"]
        self.assertIn("tblDeals", ws.tables)
        self.assertEqual(ws.tables["tblDeals"].ref, "A13:P25")
        self.assertEqual(len(ws.data_validations.dataValidation), 15)
        self.assertFalse(ws.protection.sheet)
        self.assertEqual(ws.freeze_panes, "A14")
        self.assertEqual(ws["D14"].number_format, "@")
        self.assertEqual(ws["F14"].number_format, "dd-mmm-yyyy")
        self.assertEqual(ws["I14"].number_format, "0.0%")

    def test_duplicate_sheet_and_invalid_row_count_are_rejected(self):
        with self.assertRaisesRegex(ValueError, "refusing to overwrite"):
            build_deals_sheet(self.workbook)
        with self.assertRaisesRegex(ValueError, "rows must be at least 1"):
            build_deals_sheet(Workbook(), rows=0)


if __name__ == "__main__":
    unittest.main()

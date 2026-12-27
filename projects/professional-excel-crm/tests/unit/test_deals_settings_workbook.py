"""Tests for combined Settings and Deals worksheet integration."""
import io
import unittest

from openpyxl import Workbook, load_workbook

from workbook.deals_sheet import build_deals_sheet
from workbook.deals_settings_integration import (
    LIST_BINDINGS,
    connect_deals_sheet_to_settings,
)
from workbook.settings_sheet import build_settings_sheet


class TestDealsSettingsWorkbookIntegration(unittest.TestCase):
    def setUp(self):
        self.workbook = Workbook()
        self.workbook.remove(self.workbook.active)
        self.settings = build_settings_sheet(self.workbook)
        self.deals = build_deals_sheet(self.workbook, rows=8)
        self.result = connect_deals_sheet_to_settings(
            self.workbook, deals_result=self.deals, settings_result=self.settings,
        )
        self.ws = self.result["worksheet"]

    def test_requires_both_sheets_and_required_settings_tables(self):
        workbook = Workbook()
        with self.assertRaisesRegex(ValueError, "must both exist"):
            connect_deals_sheet_to_settings(
                workbook, deals_result=self.deals, settings_result=self.settings,
            )
        with self.assertRaisesRegex(ValueError, "missing required tables"):
            connect_deals_sheet_to_settings(
                self.workbook, deals_result=self.deals,
                settings_result={"tables": {"tblDealStages": (1, 2, 3)}},
            )

    def test_settings_tables_exist_and_defined_names_are_added(self):
        for table in ("tblDealStages", "tblOwners", "tblDealLostReasons"):
            self.assertIn(table, self.workbook["Settings"].tables)
        for name, formula in LIST_BINDINGS.items():
            self.assertIn(name, self.workbook.defined_names)
            self.assertEqual(self.workbook.defined_names[name].attr_text, formula)

    def test_stage_owner_and_lost_reason_dropdowns_reference_dynamic_settings_names(self):
        first, last = self.result["formula_rows"]
        validations = self.ws.data_validations.dataValidation
        expected = {
            (f"H{first}:H{last}", "=DealStageOptions"),
            (f"G{first}:G{last}", "=DealOwnerOptions"),
            (f"N{first}:N{last}", "=DealLostReasonOptions"),
            (self.deals["quick_entry_cells"]["Deal Stage"], "=DealStageOptions"),
            (self.deals["quick_entry_cells"]["Deal Owner"], "=DealOwnerOptions"),
        }
        observed = {(str(rule.sqref), rule.formula1) for rule in validations if rule.type == "list"}
        self.assertTrue(expected.issubset(observed))
        self.assertFalse(any(
            rule.type == "list" and str(rule.sqref) == f"H{first}:H{last}"
            and rule.formula1.startswith('"Discovery')
            for rule in validations
        ))

    def test_probability_and_weighted_forecast_formulas_are_filled_and_locked(self):
        first, last = self.result["formula_rows"]
        stage_first = self.settings["tables"]["tblDealStages"][1]
        stage_last = self.settings["tables"]["tblDealStages"][2]
        stage_names = f"Settings!$B${stage_first}:$B${stage_last}"
        stage_probabilities = f"Settings!$C${stage_first}:$C${stage_last}"
        for row in range(first, last + 1):
            self.assertEqual(
                self.ws.cell(row, 9).value,
                f'=IFERROR(INDEX({stage_probabilities},MATCH(H{row},{stage_names},0)),"")',
            )
            self.assertEqual(
                self.ws.cell(row, 11).value,
                f'=IF(OR(J{row}="",I{row}=""),"",J{row}*I{row})',
            )
            self.assertTrue(self.ws.cell(row, 9).protection.locked)
            self.assertTrue(self.ws.cell(row, 11).protection.locked)

    def test_intake_comments_and_implementation_boundary_reflect_settings_connection(self):
        self.assertIsNone(self.ws[self.deals["quick_entry_cells"]["Deal Stage"]].comment)
        self.assertIsNone(self.ws[self.deals["quick_entry_cells"]["Deal Owner"]].comment)
        self.assertIn("Settings-connected", self.ws["A3"].value)
        self.assertIn("central database", self.ws[self.deals["note_row"]][0].value)

    def test_save_reload_preserves_settings_tables_names_formulas_and_dropdowns(self):
        stream = io.BytesIO()
        self.workbook.save(stream)
        stream.seek(0)
        loaded = load_workbook(stream, data_only=False)
        ws = loaded["Deals & Pipeline"]
        self.assertIn("tblDealStages", loaded["Settings"].tables)
        self.assertIn("DealStageOptions", loaded.defined_names)
        self.assertIn("Settings!$C$", str(ws["I14"].value))
        self.assertIn("MATCH(H14,Settings!$B$", str(ws["I14"].value))
        self.assertEqual(ws["K14"].value, '=IF(OR(J14="",I14=""),"",J14*I14)')
        self.assertTrue(any(rule.formula1 == "=DealStageOptions" for rule in ws.data_validations.dataValidation))

    def test_no_existing_deals_sheet_or_settings_sheet_is_overwritten(self):
        with self.assertRaisesRegex(ValueError, "refusing to overwrite"):
            build_deals_sheet(self.workbook)
        with self.assertRaisesRegex(ValueError, "refusing to overwrite"):
            build_settings_sheet(self.workbook)


if __name__ == "__main__":
    unittest.main()

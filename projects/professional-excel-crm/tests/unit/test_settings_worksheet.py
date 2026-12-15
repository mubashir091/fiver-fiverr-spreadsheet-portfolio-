"""Tests for the first generated CRM Settings worksheet scaffold."""
import unittest

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.table import Table

from workbook.settings_sheet import build_settings_sheet


class TestSettingsWorksheetBuild(unittest.TestCase):
    def setUp(self):
        self.workbook = Workbook()
        self.result = build_settings_sheet(self.workbook)

    def test_creates_exactly_one_settings_sheet_and_ten_sections(self):
        self.assertEqual(self.workbook.sheetnames, ["Sheet", "Settings"])
        self.assertEqual(len(self.result["sections"]), 10)
        self.assertEqual(
            set(self.result["sections"]),
            {"general", "leads", "customers", "deals", "activities",
             "tasks", "owners", "targets", "ids", "customization"},
        )

    def test_navigation_links_point_to_the_correct_section(self):
        ws = self.result["worksheet"]
        for key, row in self.result["sections"].items():
            nav_row = self.result["navigation"][key]
            cell = ws.cell(nav_row, 1 if key in {"general", "customers", "activities", "owners", "ids"} else 5)
            self.assertTrue(cell.hyperlink)
            self.assertEqual(cell.hyperlink.target, f"#'Settings'!A{row}")

    def test_each_configuration_table_has_a_unique_valid_name(self):
        ws = self.result["worksheet"]
        names = list(ws.tables.keys())
        self.assertGreaterEqual(len(names), 25)
        self.assertEqual(len(names), len(set(names)))
        for name in names:
            self.assertLessEqual(len(name), 31)
            self.assertIsInstance(ws.tables[name], Table)
        self.assertIn("tblOwners", names)
        self.assertIn("tblTeamMembershipHistory", names)
        self.assertIn("tblIssuedIDRegistry", names)
        self.assertIn("tblConfigurationChangeLog", names)

    def test_defaults_match_approved_configuration_and_no_unsupported_lists(self):
        ws = self.result["worksheet"]
        source = ws.tables["tblLeadSources"]
        self.assertEqual(
            [ws.cell(r, 2).value for r in range(self.result["tables"]["tblLeadSources"][1],
                                                 self.result["tables"]["tblLeadSources"][2] + 1)],
            ["Website", "Referral", "Social Media", "Email", "Phone", "Event", "Other"],
        )
        stages = self.result["tables"]["tblDealStages"]
        self.assertEqual([ws.cell(r, 2).value for r in range(stages[1], stages[2] + 1)],
                         ["Discovery", "Qualified", "Proposal", "Negotiation", "Closed Won", "Closed Lost"])
        self.assertEqual(ws["A1"].value, "CRM SETTINGS")
        self.assertNotIn("Lead Type", [ws.cell(r, c).value for r in range(1, ws.max_row + 1)
                                        for c in range(1, ws.max_column + 1)])

    def test_client_inputs_are_unlocked_and_stable_or_system_fields_are_locked(self):
        ws = self.result["worksheet"]
        general = self.result["tables"]["tblGeneralSettings"]
        self.assertFalse(ws.cell(general[1], 3).protection.locked)
        self.assertTrue(ws.cell(general[1] + 1, 3).protection.locked)
        self.assertTrue(ws.cell(general[2], 3).protection.locked)
        lead_sources = self.result["tables"]["tblLeadSources"]
        self.assertTrue(ws.cell(lead_sources[1], 1).protection.locked)
        self.assertFalse(ws.cell(lead_sources[1], 2).protection.locked)
        owners = self.result["tables"]["tblOwners"]
        self.assertTrue(ws.cell(owners[1], 1).protection.locked)
        self.assertFalse(ws.cell(owners[1], 2).protection.locked)
        ids = self.result["tables"]["tblCRMIDReference"]
        self.assertTrue(ws.cell(ids[1], 1).protection.locked)
        membership = self.result["tables"]["tblTeamMembershipHistory"]
        self.assertTrue(ws.cell(membership[1], 1).protection.locked)
        self.assertTrue(ws.cell(membership[1], 2).protection.locked)
        self.assertFalse(ws.cell(membership[1], 3).protection.locked)
        self.assertFalse(ws.protection.sheet)

    def test_data_validations_and_print_layout_are_present(self):
        ws = self.result["worksheet"]
        self.assertGreaterEqual(len(ws.data_validations.dataValidation), 8)
        self.assertEqual(ws.page_setup.orientation, "landscape")
        self.assertEqual(ws.page_setup.fitToWidth, 1)
        self.assertEqual(ws.freeze_panes, "A11")
        self.assertEqual(ws.print_title_rows, "$1:$3")
        self.assertEqual(int(ws.page_setup.paperSize), int(ws.PAPERSIZE_A3))
        self.assertEqual([item.id for item in ws.row_breaks.brk], [45, 88, 124, 169, 201])
        self.assertGreater(ws.row_dimensions[9].height, 15)

    def test_long_table_values_wrap_and_rows_expand_for_readability(self):
        ws = self.result["worksheet"]
        general = self.result["tables"]["tblGeneralSettings"]
        description_cell = ws.cell(general[1], 4)
        self.assertTrue(description_cell.alignment.wrap_text)
        self.assertGreaterEqual(ws.row_dimensions[general[1]].height, 18)

    def test_duplicate_settings_sheet_is_not_overwritten(self):
        with self.assertRaisesRegex(ValueError, "refusing to overwrite"):
            build_settings_sheet(self.workbook)

    def test_save_and_reload_preserves_tables_validation_and_protection(self):
        import io
        stream = io.BytesIO()
        self.workbook.save(stream)
        stream.seek(0)
        loaded = load_workbook(stream)
        ws = loaded["Settings"]
        self.assertIn("tblLeadSources", ws.tables)
        self.assertIn("tblOwners", ws.tables)
        self.assertFalse(ws.protection.sheet)
        self.assertGreaterEqual(len(ws.data_validations.dataValidation), 8)


if __name__ == "__main__":
    unittest.main()

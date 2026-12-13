"""Tests for Deals & Pipeline and Won/Lost report integrations."""
import unittest
from openpyxl import Workbook
from workbook.settings_sheet import build_settings_sheet
from workbook.deals_sheet import build_deals_sheet
from workbook.deals_settings_integration import connect_deals_sheet_to_settings
from workbook.reports_sheet import build_reports_sheet
from workbook.deal_reports_integration import connect_deal_reports


class TestDealReportsIntegration(unittest.TestCase):
    def setUp(self):
        self.wb = Workbook()
        self.wb.remove(self.wb.active)
        self.settings = build_settings_sheet(self.wb)
        self.deals = build_deals_sheet(self.wb, rows=10)
        self.integration = connect_deals_sheet_to_settings(
            self.wb, deals_result=self.deals, settings_result=self.settings
        )
        self.reports = build_reports_sheet(
            self.wb, detail_rows=10, report_keys=("deals_pipeline", "won_lost_analysis")
        )
        self.connected = connect_deal_reports(
            self.wb, deals_result=self.deals, settings_result=self.settings, reports_result=self.reports
        )
        self.ws = self.reports["worksheet"]

    def test_both_reports_connect_to_approved_deal_source(self):
        self.assertEqual(self.deals["table_name"], "tblDeals")
        self.assertEqual(set(self.connected), {"deals_pipeline", "won_lost_analysis"})
        self.assertEqual(set(self.ws.tables), {
            self.reports["report_tables"]["deals_pipeline"],
            self.reports["report_tables"]["won_lost_analysis"],
        })

    def test_pipeline_kpis_use_settings_open_stage_categories(self):
        start = self.reports["section_rows"]["deals_pipeline"]
        for col in (1, 4, 7, 10):
            formula = self.ws.cell(start+8, col).value
            self.assertIn("'Settings'!$D$", formula)
            self.assertIn('"Open"', formula)
            self.assertIn("'Deals & Pipeline'!", formula)
        self.assertIn("$A$" + str(start+4), self.ws.cell(start+8, 1).value)
        self.assertIn("$G$" + str(start+4), self.ws.cell(start+8, 1).value)
        self.assertIn("$J$" + str(start+4), self.ws.cell(start+8, 1).value)

    def test_won_lost_kpis_use_semantic_categories_and_lost_reason_filter(self):
        start = self.reports["section_rows"]["won_lost_analysis"]
        won = self.ws.cell(start+8, 1).value
        lost = self.ws.cell(start+8, 4).value
        win_rate = self.ws.cell(start+8, 7).value
        self.assertIn('"Won"', won)
        self.assertIn('"Lost"', lost)
        self.assertIn("$J$" + str(start+4), lost)
        self.assertNotIn("$J$" + str(start+4), won)
        self.assertIn("IFERROR", win_rate)

    def test_detail_tables_are_formula_driven_and_source_aligned(self):
        for key, end_col in (("deals_pipeline", "I"), ("won_lost_analysis", "G")):
            start = self.reports["section_rows"][key]
            header = start + 11
            table = self.ws.tables[self.reports["report_tables"][key]]
            self.assertTrue(table.ref.startswith(f"A{header}"))
            self.assertTrue(table.ref.endswith(f"{end_col}{header+10}"))
            self.assertTrue(self.ws.cell(header+1, 1).value.startswith("=IF(AND("))
            self.assertIn("'Deals & Pipeline'!", self.ws.cell(header+1, 1).value)
        pipeline_start = self.reports["section_rows"]["deals_pipeline"]
        relationship_formula = self.ws.cell(pipeline_start+12, 3).value
        self.assertIn("AND(", relationship_formula)
        self.assertIn('""', relationship_formula)

    def test_report_notes_replace_pending_scaffold_messages(self):
        for key in ("deals_pipeline", "won_lost_analysis"):
            start = self.reports["section_rows"][key]
            note_row = start + 11 + 10 + 2
            self.assertIn("LIVE REPORT", self.ws.cell(note_row, 1).value)

    def test_settings_tables_are_required(self):
        other = Workbook()
        other.remove(other.active)
        settings = build_settings_sheet(other)
        deals = build_deals_sheet(other, rows=4)
        reports = build_reports_sheet(other, report_keys=("deals_pipeline", "won_lost_analysis"))
        with self.assertRaisesRegex(ValueError, "Deal Stages and Deal Lost Reasons"):
            connect_deal_reports(other, deals_result=deals,
                                 settings_result={"tables": {}}, reports_result=reports)


if __name__ == "__main__":
    unittest.main()

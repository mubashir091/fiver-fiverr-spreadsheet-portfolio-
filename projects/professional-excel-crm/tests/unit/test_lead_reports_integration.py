"""Integration tests for the first two live lead reports."""
import unittest
from openpyxl import Workbook

from workbook.leads_sheet import build_leads_sheet
from workbook.lead_reports_integration import connect_lead_reports
from workbook.reports_sheet import REPORT_GROUPS, build_reports_sheet


class TestLeadReportsIntegration(unittest.TestCase):
    def setUp(self):
        self.workbook = Workbook()
        self.workbook.remove(self.workbook.active)
        self.leads = build_leads_sheet(self.workbook, rows=10)
        self.reports = build_reports_sheet(
            self.workbook, detail_rows=8, report_keys=REPORT_GROUPS[0][:2]
        )
        self.connected = connect_lead_reports(
            self.workbook, leads_result=self.leads, reports_result=self.reports
        )
        self.ws = self.reports["worksheet"]

    def test_both_lead_reports_are_connected_to_leads_table(self):
        self.assertEqual(self.leads["table_name"], "tblLeads")
        self.assertEqual(set(self.connected), {
            "lead_pipeline_conversion", "lead_source_performance"
        })
        for key, details in self.connected.items():
            self.assertTrue(details["kpi_cells"])
            self.assertIn("A", details["detail_range"])

    def test_pipeline_kpis_use_all_status_cohort_and_ignore_status_filter(self):
        start = self.reports["section_rows"]["lead_pipeline_conversion"]
        total_formula = self.ws.cell(start + 8, 1).value
        conversion_formula = self.ws.cell(start + 8, 9).value
        self.assertIn("tblLeads", total_formula) if "tblLeads" in total_formula else self.assertIn("'Leads'!", total_formula)
        self.assertIn("Converted", conversion_formula)
        self.assertNotIn(f"$J${start+4}", conversion_formula)
        self.assertIn(f"$G${start+4}", conversion_formula)

    def test_source_report_kpis_respect_source_filter(self):
        start = self.reports["section_rows"]["lead_source_performance"]
        formula = self.ws.cell(start + 8, 9).value
        self.assertIn(f"$G${start+4}", formula)
        self.assertIn('"All"', formula)
        self.assertIn("Converted", formula)

    def test_detail_tables_are_formula_driven_and_match_headers(self):
        pipeline = self.reports["section_rows"]["lead_pipeline_conversion"]
        source = self.reports["section_rows"]["lead_source_performance"]
        pipeline_table = self.reports["worksheet"].tables[
            self.reports["report_tables"]["lead_pipeline_conversion"]
        ]
        source_table = self.reports["worksheet"].tables[
            self.reports["report_tables"]["lead_source_performance"]
        ]
        self.assertTrue(pipeline_table.ref.startswith("A"))
        self.assertIn(":C", pipeline_table.ref)
        self.assertIn(":E", source_table.ref)
        self.assertTrue(str(self.ws.cell(pipeline + 12, 2).value).startswith("="))
        self.assertTrue(str(self.ws.cell(source + 12, 2).value).startswith("="))
        self.assertTrue(str(self.ws.cell(source + 12, 5).value).startswith("="))


if __name__ == "__main__":
    unittest.main()

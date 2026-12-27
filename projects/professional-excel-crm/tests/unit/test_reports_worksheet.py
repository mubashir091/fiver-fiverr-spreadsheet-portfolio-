"""Tests for the nine-section CRM Reports worksheet scaffold."""
import io
import unittest

from openpyxl import Workbook, load_workbook

from workbook.reports_sheet import REPORTS, REPORT_GROUPS, build_reports_sheet


class TestReportsWorksheet(unittest.TestCase):
    def setUp(self):
        self.workbook = Workbook()
        self.workbook.remove(self.workbook.active)
        self.result = build_reports_sheet(self.workbook, detail_rows=6)
        self.ws = self.result["worksheet"]

    def test_exact_nine_approved_report_sections(self):
        expected = (
            "lead_pipeline_conversion", "lead_source_performance",
            "customer_directory", "deals_pipeline", "won_lost_analysis",
            "sales_performance", "activities_engagement",
            "tasks_followups", "sales_targets",
        )
        self.assertEqual(self.result["sections"], expected)
        self.assertEqual(len(REPORTS), 9)
        self.assertEqual(len(self.result["section_rows"]), 9)

    def test_each_section_has_its_own_filters_summary_detail_table_and_range(self):
        for report in REPORTS:
            key = report["key"]
            start = self.result["section_rows"][key]
            self.assertEqual(len(report["filters"]), 4)
            self.assertEqual(len(report["metrics"]), 5 if key in {"lead_pipeline_conversion", "lead_source_performance"} else 4)
            self.assertIn(key, self.result["section_ranges"])
            self.assertIn(key, self.result["report_tables"])
            table = self.ws.tables[self.result["report_tables"][key]]
            self.assertEqual(table.ref.split(":")[0], f"A{start + 11}")
            self.assertEqual(table.ref.split(":")[1], f"{self.ws.cell(start + 17, len(report['headers'])).column_letter}{start + 17}")
            self.assertIn("Pending source integration", self.ws.cell(start + 8, 1).value)

    def test_nine_individual_print_ranges_and_named_ranges_exist(self):
        self.assertEqual(len(self.result["print_areas"]), 9)
        for report in REPORTS:
            name = "ReportArea_" + "".join(part.title() for part in report["key"].split("_"))
            self.assertIn(name, self.workbook.defined_names)
        self.assertEqual(len(self.ws.row_breaks.brk), 8)
        self.assertEqual(self.ws.page_setup.orientation, "landscape")
        self.assertEqual(int(self.ws.page_setup.paperSize), int(self.ws.PAPERSIZE_A3))
        self.assertEqual(self.ws.page_setup.fitToWidth, 1)

    def test_navigation_links_point_to_their_own_sections(self):
        for idx, report in enumerate(REPORTS, 1):
            cell = self.ws.cell(5, idx)
            self.assertIsNotNone(cell.hyperlink)
            self.assertTrue(cell.hyperlink.target.endswith(f"A{self.result['section_rows'][report['key']]}"))

    def test_source_connection_is_not_falsely_claimed(self):
        for report in REPORTS:
            start = self.result["section_rows"][report["key"]]
            self.assertEqual(self.ws.cell(start + 8, 1).value, "Pending source integration")
            note = self.ws.cell(start + 19, 1).value
            self.assertIn("SOURCE CONNECTION PENDING", note)
            if report["key"] == "sales_performance":
                self.assertIn("immutable Owner ID and Team ID snapshots", note)
                self.assertIn("not a historical attribution source", note)
            elif report["key"] == "sales_targets":
                self.assertIn("persisted Owner ID/Team ID closure snapshots", note)
                self.assertIn("current team membership", note)
            else:
                self.assertIn("reviewed layout scaffold", note)

    def test_sales_reports_explain_historical_attribution_dependency(self):
        descriptions = {report["key"]: report["description"] for report in REPORTS}
        self.assertIn("immutable Owner ID and Team ID snapshots", descriptions["sales_performance"])
        self.assertIn("snapshots recorded at Actual Close Date", descriptions["sales_performance"])
        self.assertIn("latest persisted Owner/Team closure snapshots", descriptions["sales_targets"])
        self.assertIn("latest persisted Owner/Team closure snapshots", descriptions["sales_targets"])

    def test_save_reload_preserves_tables_ranges_and_navigation(self):
        stream = io.BytesIO()
        self.workbook.save(stream)
        stream.seek(0)
        loaded = load_workbook(stream)
        ws = loaded["Reports"]
        self.assertEqual(len(ws.tables), 9)
        self.assertEqual(len(ws.row_breaks.brk), 8)
        self.assertEqual(len(loaded.defined_names), 9)
        self.assertIsNotNone(ws["A5"].hyperlink)
        self.assertEqual(ws.page_setup.orientation, "landscape")

    def test_duplicate_sheet_and_invalid_detail_rows_are_rejected(self):
        with self.assertRaisesRegex(ValueError, "refusing to overwrite"):
            build_reports_sheet(self.workbook)
        with self.assertRaisesRegex(ValueError, "detail_rows must be at least 1"):
            build_reports_sheet(Workbook(), detail_rows=0)


    def test_part_one_lead_reports_builds_independently(self):
        self._assert_independent_group(REPORT_GROUPS[0])

    def test_part_two_deal_and_sales_reports_builds_independently(self):
        self._assert_independent_group(REPORT_GROUPS[1])

    def test_part_three_activity_task_and_target_reports_builds_independently(self):
        self._assert_independent_group(REPORT_GROUPS[2])

    def _assert_independent_group(self, group):
        workbook = Workbook()
        workbook.remove(workbook.active)
        result = build_reports_sheet(workbook, detail_rows=4, report_keys=group)
        self.assertEqual(result["sections"], group)
        self.assertEqual(len(result["print_areas"]), 3)
        self.assertEqual(len(result["report_tables"]), 3)
        self.assertEqual(len(workbook.defined_names), 3)
        self.assertEqual(len(result["worksheet"].row_breaks.brk), 2)
        for key in group:
            self.assertIn(key, result["section_ranges"])
            self.assertIn(key, result["report_tables"])


if __name__ == "__main__":
    unittest.main()

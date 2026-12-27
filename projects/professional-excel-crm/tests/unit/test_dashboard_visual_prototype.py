"""Tests for the CRM dashboard visual prototype."""
import io
import unittest
from collections import Counter

from openpyxl import load_workbook

from workbook.dashboard_prototype import SAMPLE_ROWS, build_dashboard_prototype


class TestDashboardVisualPrototype(unittest.TestCase):
    def setUp(self):
        self.workbook = build_dashboard_prototype()
        self.dashboard = self.workbook["Dashboard"]
        self.data = self.workbook["Sample Data"]

    def test_prototype_is_separate_two_sheet_demo_with_visible_sample_data(self):
        self.assertEqual(self.workbook.sheetnames, ["Dashboard", "Sample Data"])
        self.assertEqual(self.dashboard.sheet_state, "visible")
        self.assertEqual(self.data.sheet_state, "visible")
        self.assertIn("SYNTHETIC SAMPLE DATA", self.dashboard["A2"].value)
        self.assertEqual(len(self.data.tables), 1)
        self.assertIn("tblSyntheticCRMRecords", self.data.tables)

    def test_filters_are_real_dropdowns_and_have_formula_consumers(self):
        self.assertEqual(len(self.dashboard.data_validations.dataValidation), 4)
        self.assertEqual(
            [self.dashboard[cell].value for cell in ("A6", "D6", "G6", "J6")],
            ["All", "All", "All", "All"],
        )
        for cell in ("A9", "D9", "G9", "J9", "M9"):
            self.assertIn("COUNTIFS", self.dashboard[cell].value) if cell != "G9" else self.assertIn("SUMIFS", self.dashboard[cell].value)
            self.assertIn("Dashboard!", self.dashboard[cell].value)

    def test_five_kpis_have_correct_measure_types_and_formats(self):
        self.assertEqual(self.dashboard["A8"].value, "TOTAL LEADS")
        self.assertEqual(self.dashboard["D8"].value, "QUALIFIED LEADS")
        self.assertEqual(self.dashboard["G8"].value, "OPEN PIPELINE VALUE")
        self.assertEqual(self.dashboard["J8"].value, "WON DEALS")
        self.assertEqual(self.dashboard["M8"].value, "OVERDUE TASKS")
        self.assertIn("Closed Won", self.dashboard["G9"].value)
        self.assertIn("Closed Lost", self.dashboard["G9"].value)
        self.assertEqual(self.dashboard["G9"].number_format, '$#,##0')
        self.assertIn("TODAY()", self.dashboard["M9"].value)
        self.assertIn("'Sample Data'!$A$2:$A$25", self.dashboard["A9"].value)
        self.assertIn("'Sample Data'!$H$2:$H$25", self.dashboard["G9"].value)
        self.assertIn("'Sample Data'!$G$2:$G$25", self.dashboard["G9"].value)

    def test_three_real_charts_use_live_filtered_summary_tables(self):
        self.assertEqual(len(self.dashboard._charts), 3)
        self.assertEqual(self.data["O4"].value.startswith("=SUMIFS("), True)
        self.assertEqual(self.data["R4"].value.startswith("=COUNTIFS("), True)
        self.assertIn("Dashboard!$A$6", self.data["U4"].value)
        self.assertIn("Dashboard!$J$6", self.data["U4"].value)
        self.assertEqual(self.dashboard._charts[0].anchor, "A16")
        self.assertEqual(self.dashboard._charts[1].anchor, "H16")
        self.assertEqual(self.dashboard._charts[2].anchor, "A34")

    def test_monthly_sample_pattern_is_not_a_flatline(self):
        counts = Counter(record[0].month for record in SAMPLE_ROWS)
        self.assertEqual([counts[month] for month in range(1, 13)],
                         [3, 1, 3, 1, 2, 3, 1, 3, 1, 2, 3, 1])

    def test_insights_are_formula_driven_and_data_is_labeled_synthetic(self):
        self.assertTrue(self.dashboard["C52"].value.startswith("=IFERROR("))
        self.assertIn("M9", self.dashboard["C53"].value)
        self.assertIn("G9", self.dashboard["C54"].value)
        self.assertIn("LIVE FILTERED CHART SOURCES", self.data["M1"].value)

    def test_save_reload_preserves_formulas_charts_filters_and_tables(self):
        stream = io.BytesIO()
        self.workbook.save(stream)
        stream.seek(0)
        loaded = load_workbook(stream)
        self.assertEqual(len(loaded["Dashboard"]._charts), 3)
        self.assertEqual(len(loaded["Dashboard"].data_validations.dataValidation), 4)
        self.assertEqual(len(loaded["Sample Data"].tables), 1)
        self.assertIn("SUMIFS", loaded["Dashboard"]["G9"].value)
        self.assertTrue(loaded.calculation.fullCalcOnLoad)


if __name__ == "__main__":
    unittest.main()

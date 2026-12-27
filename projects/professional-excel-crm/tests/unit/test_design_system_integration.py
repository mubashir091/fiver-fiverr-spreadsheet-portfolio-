"""Focused integration tests for the shared portfolio design system in CRM."""
import unittest

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation

from template.design_system import (
    PALETTE,
    add_table,
    apply_workbook_theme,
    configure_print_layout,
    dashboard_layout,
    dashboard_filter_band,
    dashboard_chart_panel,
    dashboard_insight_panel,
    data_entry_layout,
    form_layout,
    report_layout,
    style_chart,
    style_formula_cell,
    style_input_cell,
)


class TestCRMDesignSystemIntegration(unittest.TestCase):
    def setUp(self):
        self.workbook = Workbook()
        self.dashboard = self.workbook.active
        self.dashboard.title = "Dashboard"

    def test_dashboard_layout_creates_kpi_and_chart_sections(self):
        result = dashboard_layout(
            self.dashboard, "CRM OVERVIEW", "Workspace summary", 8,
            ["Open Leads", "Pipeline Value", "Overdue Tasks"],
        )
        self.assertEqual(len(result["kpis"]), 3)
        self.assertEqual(self.dashboard["A1"].value, "CRM OVERVIEW")
        self.assertEqual(self.dashboard["A8"].value, "PERFORMANCE")
        self.assertEqual(self.dashboard["A1"].fill.fgColor.rgb[-6:], PALETTE["navy"])

    def test_data_entry_report_and_form_layouts_are_available(self):
        data = self.workbook.create_sheet("Leads")
        data_result = data_entry_layout(
            data, "LEAD REGISTER", "Enter new leads below",
            ["Lead ID", "Lead Name", "Status"], instructions="Yellow cells are editable.",
        )
        self.assertEqual(data_result["header_row"], 5)
        self.assertEqual(data["A5"].value, "Lead ID")

        report = self.workbook.create_sheet("Reports")
        report_result = report_layout(
            report, "CRM REPORT", "Period summary", 6,
            ["Lead Summary", "Pipeline Summary"],
        )
        self.assertEqual(report_result["summary_range"], "A5:F6")
        self.assertEqual(report_result["sections"]["Pipeline Summary"], 12)

        form = self.workbook.create_sheet("Form")
        form_result = form_layout(form, "NEW LEAD", "Guided entry", ["Name", "Email"])
        self.assertEqual(form_result["first_field_row"], 5)
        self.assertIn("B5:F5", {str(item) for item in form.merged_cells.ranges})

    def test_theme_preserves_formulas_validations_charts_tables_and_freeze_panes(self):
        self.dashboard.append(["Month", "Leads"])
        self.dashboard.append(["Jan", 12])
        self.dashboard["C2"] = "=SUM(B2:B10)"
        self.dashboard.freeze_panes = "A5"
        add_table(self.dashboard, "DashboardSource", "A1:B2")

        validation = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0")
        self.dashboard.add_data_validation(validation)
        validation.add("B2:B20")

        chart = BarChart()
        chart.add_data(Reference(self.dashboard, min_col=2, min_row=1, max_row=2), titles_from_data=True)
        self.dashboard.add_chart(chart, "E2")

        apply_workbook_theme(self.workbook, dashboard_sheets=("Dashboard",))

        self.assertEqual(self.dashboard["C2"].value, "=SUM(B2:B10)")
        self.assertEqual(len(self.dashboard.data_validations.dataValidation), 1)
        self.assertEqual(len(self.dashboard._charts), 1)
        self.assertEqual(len(self.dashboard.tables), 1)
        self.assertEqual(self.dashboard.freeze_panes, "A5")
        self.assertEqual(self.dashboard.sheet_properties.tabColor.rgb[-6:], PALETTE["teal"])

    def test_input_and_formula_styles_do_not_change_values(self):
        self.dashboard["A1"] = "Editable"
        self.dashboard["B1"] = "=1+1"
        style_input_cell(self.dashboard["A1"])
        style_formula_cell(self.dashboard["B1"])
        self.assertEqual(self.dashboard["A1"].value, "Editable")
        self.assertEqual(self.dashboard["B1"].value, "=1+1")

    def test_chart_and_print_helpers_apply_shared_defaults(self):
        self.dashboard.append(["Month", "Won Deals"])
        self.dashboard.append(["Jan", 4])
        chart = BarChart()
        chart.add_data(Reference(self.dashboard, min_col=2, min_row=1, max_row=2), titles_from_data=True)
        style_chart(chart, title="Won Deals")
        self.assertEqual(chart.series[0].graphicalProperties.solidFill.srgbClr, "17365D")
        configure_print_layout(self.dashboard, orientation="landscape", repeat_rows="1:1")
        self.assertEqual(self.dashboard.page_setup.orientation, "landscape")
        self.assertEqual(self.dashboard.print_title_rows, "$1:$1")

    def test_filter_band_creates_real_dropdowns_and_returns_link_cells(self):
        result = dashboard_filter_band(
            self.dashboard,
            {"Period": ["This Month", "Last Month"], "Owner": ["Mubashir", "Alex"]},
            start_row=4,
            end_col=5,
        )
        self.assertEqual(result["filters"]["Period"]["cell"], "A6")
        self.assertEqual(result["filters"]["Owner"]["cell"], "D6")
        self.assertEqual(self.dashboard["A6"].value, "All")
        self.assertEqual(len(self.dashboard.data_validations.dataValidation), 2)
        self.assertIn("All", result["filters"]["Period"]["options"])

    def test_chart_panel_returns_a_clear_anchor_and_styles_chart_area(self):
        result = dashboard_chart_panel(
            self.dashboard, "LEAD TREND", 10, 1, 22, 6,
            note="Monthly leads created and qualified",
        )
        self.assertEqual(result["chart_anchor"], "A12")
        self.assertEqual(self.dashboard["A10"].value, "LEAD TREND")
        self.assertEqual(self.dashboard["A12"].fill.fgColor.rgb[-6:], PALETTE["canvas"])
        self.assertEqual(self.dashboard["A12"].border.left.style, "thin")
        self.assertIsNone(self.dashboard["B12"].border.left.style)
        self.assertEqual(self.dashboard["F12"].border.right.style, "thin")

    def test_insight_panel_creates_labeled_actions(self):
        result = dashboard_insight_panel(
            self.dashboard, "INSIGHTS & ACTIONS", 25, 1, 8,
            [("Follow-up risk", "Review leads without a next activity."),
             ("Pipeline focus", "Prioritize deals in proposal and negotiation.")],
        )
        self.assertEqual(result["items"]["Follow-up risk"], 26)
        self.assertEqual(result["last_row"], 27)
        self.assertEqual(self.dashboard["A25"].value, "INSIGHTS & ACTIONS")

    def test_dashboard_filter_band_rejects_invalid_or_oversized_lists(self):
        with self.assertRaisesRegex(ValueError, "unique"):
            dashboard_filter_band(self.dashboard, {"Owner": ["Alex", "Alex"]})
        with self.assertRaisesRegex(ValueError, "255-character"):
            dashboard_filter_band(self.dashboard, {"Long": ["X" * 260]})


if __name__ == "__main__":
    unittest.main()

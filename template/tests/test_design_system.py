import unittest
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation
from design_system import (
    PALETTE, add_table, apply_workbook_theme, dashboard_layout,
    data_entry_layout, form_layout, kpi_card, report_layout, section_heading,
    style_formula_cell, style_header, style_input_cell, style_status,
    style_title, title_block,
)


class DesignSystemTests(unittest.TestCase):
    def setUp(self):
        self.wb = Workbook()
        self.ws = self.wb.active
        self.ws.title = "Dashboard"

    def test_title_block_is_repeatable_and_keeps_expected_values(self):
        title_block(self.ws, "SALES OVERVIEW", "Monthly performance", 6)
        title_block(self.ws, "SALES OVERVIEW", "Monthly performance", 6)
        self.assertEqual(self.ws["A1"].value, "SALES OVERVIEW")
        self.assertIn("A1:F1", {str(r) for r in self.ws.merged_cells.ranges})

    def test_style_helpers_do_not_change_cell_values(self):
        self.ws["A1"] = "Input"
        self.ws["B1"] = "=1+1"
        style_input_cell(self.ws["A1"])
        style_formula_cell(self.ws["B1"])
        style_header(self.ws["A1"])
        style_title(self.ws["B1"])
        self.assertEqual(self.ws["A1"].value, "Input")
        self.assertEqual(self.ws["B1"].value, "=1+1")

    def test_status_styles_are_semantic(self):
        self.ws["A1"] = "Overdue"
        style_status(self.ws["A1"], "overdue")
        self.assertEqual(self.ws["A1"].fill.fgColor.rgb[-6:], PALETTE["danger"])

    def test_section_and_table(self):
        self.ws["A1"] = "ID"
        self.ws["B1"] = "Name"
        self.ws.append([1, "Example"])
        section_heading(self.ws, 4, 1, 3, "DETAILS")
        table = add_table(self.ws, "Records", "A1:B2")
        self.assertEqual(table.ref, "A1:B2")
        self.assertEqual(self.ws["A4"].value, "DETAILS")

    def test_kpi_keeps_formula_and_number_format(self):
        _, value = kpi_card(self.ws, "A1:B1", "A2:B2", "Revenue", "=SUM(B5:B20)",
                            number_format='"$"#,##0.00')
        self.assertEqual(value.value, "=SUM(B5:B20)")
        self.assertEqual(value.number_format, '"$"#,##0.00')

    def test_four_family_layout_scaffolds(self):
        dash = dashboard_layout(self.ws, "Overview", "Sample", 8,
                                ["Revenue", "Orders", "Average"])
        self.assertEqual(len(dash["kpis"]), 3)
        self.assertEqual(dash["chart_section_row"], 8)

        data = self.wb.create_sheet("Data")
        result = data_entry_layout(data, "Register", "Sample", ["ID", "Name"],
                                   instructions="Yellow cells are editable.")
        self.assertEqual(result["first_data_row"], 6)
        self.assertEqual(data["A5"].value, "ID")

        report = self.wb.create_sheet("Report")
        result = report_layout(report, "Report", "Sample", 6,
                               ["Summary", "Details"])
        self.assertEqual(result["summary_range"], "A5:F6")
        self.assertEqual(result["sections"]["Details"], 12)

        form = self.wb.create_sheet("Form")
        result = form_layout(form, "Request", "Sample",
                             ["Name", "Date", "Amount"])
        self.assertEqual(result["field_rows"]["Amount"], 7)
        self.assertIn("B5:F5", {str(r) for r in form.merged_cells.ranges})

    def test_global_theme_preserves_logic_and_freeze_panes(self):
        self.ws["A1"] = "Value"
        self.ws["A2"] = 12
        self.ws["B2"] = "=A2*2"
        self.ws.freeze_panes = "A5"
        dv = DataValidation(type="whole", operator="greaterThan", formula1="0")
        self.ws.add_data_validation(dv)
        dv.add("A2:A10")
        chart = BarChart()
        chart.add_data(Reference(self.ws, min_col=1, min_row=1, max_row=2))
        self.ws.add_chart(chart, "D2")
        apply_workbook_theme(self.wb, dashboard_sheets=("Dashboard",))
        self.assertEqual(self.ws["A2"].value, 12)
        self.assertEqual(self.ws["B2"].value, "=A2*2")
        self.assertEqual(len(self.ws.data_validations.dataValidation), 1)
        self.assertEqual(len(self.ws._charts), 1)
        self.assertEqual(self.ws.freeze_panes, "A5")
        self.assertEqual(self.ws.sheet_properties.tabColor.rgb[-6:], PALETTE["teal"])


if __name__ == "__main__":
    unittest.main()

import unittest
import tempfile
import pandas as pd
from openpyxl import load_workbook
from excel_template import create_excel_file
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation
from design_system import (
    PALETTE, add_table, apply_workbook_theme, configure_print_layout,
    dashboard_layout,
    data_entry_layout, form_layout, kpi_card, report_layout, section_heading,
    style_chart, style_formula_cell, style_header, style_input_cell, style_status,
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

    def test_dashboard_layout_validates_non_default_first_column(self):
        result = dashboard_layout(self.ws, "Overview", "Sample", 10,
                                  ["One", "Two"], first_kpi_col=4)
        self.assertEqual(result["kpis"][0]["label_range"], "D4:E4")
        with self.assertRaises(ValueError):
            dashboard_layout(self.ws, "Overview", "Sample", 7,
                             ["One", "Two"], first_kpi_col=4)

    def test_form_rejects_input_overlapping_label(self):
        with self.assertRaises(ValueError):
            form_layout(self.ws, "Request", "Sample", ["Name"],
                        end_column=6, input_start_col=1)

    def test_layout_scaffolds_can_be_called_twice(self):
        data = self.wb.create_sheet("Data")
        data_entry_layout(data, "Register", "Sample", ["ID", "Name"],
                          instructions="Editable fields")
        data_entry_layout(data, "Register", "Sample", ["ID", "Name"],
                          instructions="Editable fields")
        report = self.wb.create_sheet("Report")
        report_layout(report, "Report", "Sample", 6, ["Summary", "Details"])
        report_layout(report, "Report", "Sample", 6, ["Summary", "Details"])
        form = self.wb.create_sheet("Form")
        form_layout(form, "Request", "Sample", ["Name", "Date"])
        form_layout(form, "Request", "Sample", ["Name", "Date"])

    def test_chart_helper_applies_shared_series_colours(self):
        self.ws.append(["Month", "Sales"])
        self.ws.append(["Jan", 10])
        chart = BarChart()
        chart.add_data(Reference(self.ws, min_col=2, min_row=1, max_row=2),
                       titles_from_data=True)
        style_chart(chart, title="Monthly Sales")
        self.assertEqual(chart.title.tx.rich.p[0].r[0].t, "Monthly Sales")
        self.assertEqual(
            chart.title.tx.rich.p[0].defRPr.solidFill.srgbClr,
            PALETTE["navy"],
        )
        self.assertEqual(chart.title.tx.rich.p[0].defRPr.latin.typeface, "Aptos Display")
        self.assertEqual(
            chart.series[0].graphicalProperties.solidFill.srgbClr,
            "17365D",
        )
        self.assertEqual(chart.width, 18)
        self.assertEqual(chart.legend.position, "b")

    
    def test_chart_helper_handles_line_chart_markers_and_missing_line_style(self):
        from openpyxl.chart import LineChart
        self.ws.append(["Month", "Sales"])
        self.ws.append(["Jan", 10])
        chart = LineChart()
        chart.add_data(Reference(self.ws, min_col=2, min_row=1, max_row=2),
                       titles_from_data=True)
        chart.series[0].graphicalProperties.line = None
        chart.series[0].marker.graphicalProperties = None
        style_chart(chart, title="Line Trend", series_colors=("0F766E",))
        self.assertEqual(chart.series[0].graphicalProperties.line.solidFill.srgbClr,
                         "0F766E")
        self.assertEqual(chart.series[0].marker.graphicalProperties.solidFill.srgbClr,
                         "0F766E")

    def test_print_layout_sets_landscape_area_and_repeated_headers(self):
        self.ws.append(["ID", "Name"])
        self.ws.append([1, "Example"])
        configure_print_layout(self.ws, orientation="landscape",
                               repeat_rows="1:1")
        self.assertEqual(self.ws.page_setup.orientation, "landscape")
        self.assertEqual(self.ws.print_area, "'Dashboard'!$A$1:$B$2")
        self.assertEqual(self.ws.print_title_rows, "$1:$1")


    def test_customer_data_sheets_repeat_print_headers(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            output_path = f"{temp_dir}/customer_print_test.xlsx"
            raw_data = pd.DataFrame([{
                "Name": "Example Customer",
                "Email": "example@example.com",
                "City": "Lahore",
                "Date": "2026-01-01",
                "Phone": "03001234567",
            }])
            validation_report = pd.DataFrame([{
                "Row Number": 2,
                "Customer Name": "Example Customer",
                "Email": "example@example.com",
                "Phone": "03001234567",
                "City": "Lahore",
                "Issues": "Review example",
            }])
            create_excel_file(
                raw_data,
                output_path,
                raw_data=raw_data,
                validation_report=validation_report,
                summary={"Original records": 1, "Final records": 1},
            )
            workbook = load_workbook(output_path)
            try:
                for sheet_name in ("Raw Data", "Cleaned Data", "Validation Report"):
                    self.assertEqual(workbook[sheet_name].print_title_rows, "$1:$1")
                self.assertEqual(workbook["Raw Data"].freeze_panes, "A2")
                self.assertEqual(workbook["Cleaned Data"].freeze_panes, "A2")
                self.assertEqual(len(workbook["Raw Data"].tables), 1)
                self.assertEqual(workbook["Cleaned Data"]["A2"].value, "Example Customer")
                self.assertEqual(workbook["Summary"]["A3"].value, "Original records")
            finally:
                workbook.close()


if __name__ == "__main__":
    unittest.main()

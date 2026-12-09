import unittest

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation

from design_system import (
    PALETTE, add_table, apply_workbook_theme, kpi_card,
    section_heading, style_header, style_title, title_block,
)


class DesignSystemTests(unittest.TestCase):
    def setUp(self):
        self.wb = Workbook()
        self.ws = self.wb.active
        self.ws.title = "Dashboard"

    def test_title_block_creates_consistent_header(self):
        title, subtitle = title_block(
            self.ws, "SALES OVERVIEW", "Monthly business performance", 6
        )
        self.assertEqual(title.value, "SALES OVERVIEW")
        self.assertEqual(subtitle.value, "Monthly business performance")
        self.assertIn("A1:F1", {str(r) for r in self.ws.merged_cells.ranges})
        self.assertEqual(title.fill.fgColor.rgb[-6:], PALETTE["navy"])

    def test_header_and_section_keep_existing_values(self):
        self.ws["A4"] = "Order ID"
        style_header(self.ws["A4"])
        section_heading(self.ws, 6, 1, 3, "PERFORMANCE")
        self.assertEqual(self.ws["A4"].value, "Order ID")
        self.assertEqual(self.ws["A6"].value, "PERFORMANCE")

    def test_kpi_card_keeps_formula(self):
        _, value = kpi_card(
            self.ws, "A1:B1", "A2:B2", "Revenue", "=SUM(B5:B20)",
            number_format='"$"#,##0.00'
        )
        self.assertEqual(value.value, "=SUM(B5:B20)")
        self.assertEqual(value.number_format, '"$"#,##0.00')

    def test_table_creation_and_style(self):
        self.ws.append(["ID", "Name"])
        self.ws.append([1, "A"])
        table = add_table(self.ws, "People", "A1:B2")
        self.assertEqual(table.ref, "A1:B2")
        self.assertIn("People", self.ws.tables)

    def test_global_theme_preserves_workbook_features(self):
        self.ws["A1"] = "Value"
        self.ws["A2"] = 12
        self.ws["B2"] = "=A2*2"
        dv = DataValidation(type="whole", operator="greaterThan", formula1="0")
        self.ws.add_data_validation(dv)
        dv.add("A2:A10")
        chart = BarChart()
        chart.add_data(Reference(self.ws, min_col=1, min_row=1, max_row=2))
        self.ws.add_chart(chart, "D2")
        apply_workbook_theme(
            self.wb, dashboard_sheets=("Dashboard",)
        )
        self.assertEqual(self.ws["A2"].value, 12)
        self.assertEqual(self.ws["B2"].value, "=A2*2")
        self.assertEqual(len(self.ws.data_validations.dataValidation), 1)
        self.assertEqual(len(self.ws._charts), 1)
        self.assertEqual(self.ws.sheet_properties.tabColor.rgb[-6:], PALETTE["teal"])

    def test_theme_does_not_remove_existing_freeze_panes(self):
        self.ws.freeze_panes = "A5"
        apply_workbook_theme(self.wb)
        self.assertEqual(self.ws.freeze_panes, "A5")


if __name__ == "__main__":
    unittest.main()

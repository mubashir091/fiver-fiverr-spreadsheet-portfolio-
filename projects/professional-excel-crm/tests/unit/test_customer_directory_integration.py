"""Tests for the Customer Directory report integration."""
import unittest
from openpyxl import Workbook
from workbook.customers_sheet import build_customers_sheet
from workbook.reports_sheet import build_reports_sheet
from workbook.customer_directory_integration import connect_customer_directory

class TestCustomerDirectoryIntegration(unittest.TestCase):
    def setUp(self):
        self.wb = Workbook()
        self.wb.remove(self.wb.active)
        self.customers = build_customers_sheet(self.wb, rows=12)
        self.reports = build_reports_sheet(self.wb, detail_rows=12, report_keys=("customer_directory",))
        self.result = connect_customer_directory(self.wb, customers_result=self.customers, reports_result=self.reports)
        self.ws = self.reports["worksheet"]
        self.start = self.reports["section_rows"]["customer_directory"]

    def test_kpis_are_formula_driven_and_use_all_four_filters(self):
        for col in (1, 4, 7, 10):
            formula = self.ws.cell(self.start + 8, col).value
            self.assertTrue(formula.startswith("=COUNTIFS("))
            self.assertIn("'Customers'!", formula)
            self.assertIn("$D$" + str(self.start+4), formula)
            self.assertIn("$G$" + str(self.start+4), formula)
            self.assertIn("$J$" + str(self.start+4), formula)
        self.assertIn("$A$" + str(self.start+4), self.ws.cell(self.start+8, 1).value)

    def test_detail_table_extracts_matching_rows_and_eight_approved_fields(self):
        table = self.ws.tables[self.reports["report_tables"]["customer_directory"]]
        self.assertEqual(table.ref.split(":")[0], f"A{self.start+11}")
        self.assertTrue(table.ref.endswith(f"H{self.start+23}"))
        for col in range(1, 9):
            self.assertTrue(str(self.ws.cell(self.start+12, col).value).startswith("=IF(AND("))
        self.assertTrue(self.ws.cell(self.start+12, 1).value.startswith("=IF(AND("))
        self.assertIn("'Customers'!$A$14", self.ws.cell(self.start+12, 1).value)
        self.assertIn("'Customers'!", self.ws.cell(self.start+12, 1).value)

    def test_report_filters_have_validations_and_full_width_labels(self):
        self.assertIn("J10:N10", {str(r) for r in self.ws.merged_cells.ranges})
        self.assertEqual(self.ws["J10"].value, "Customer Since From")
        self.assertGreaterEqual(len(self.ws.data_validations.dataValidation), 3)

    def test_live_note_replaces_pending_scaffold_warning(self):
        note_row = self.start + 25
        self.assertIn("LIVE REPORT", self.ws.cell(note_row, 1).value)
        self.assertNotIn("SOURCE CONNECTION PENDING", self.ws.cell(note_row, 1).value)

    def test_report_is_connected_to_approved_source_table(self):
        self.assertEqual(self.result["source_table"], "tblCustomers")
        self.assertEqual(self.customers["table_name"], "tblCustomers")
        self.assertEqual(len(self.ws.tables), 1)

    def test_missing_source_or_report_section_is_rejected(self):
        with self.assertRaisesRegex(ValueError, "approved tblCustomers"):
            connect_customer_directory(self.wb, customers_result={"table_name": "wrong"}, reports_result=self.reports)
        other = Workbook()
        other.remove(other.active)
        customer_result = build_customers_sheet(other, rows=4)
        report_result = build_reports_sheet(other, report_keys=("sales_targets",))
        with self.assertRaisesRegex(ValueError, "Customer Directory section"):
            connect_customer_directory(other, customers_result=customer_result, reports_result=report_result)

if __name__ == "__main__":
    unittest.main()

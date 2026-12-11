from pathlib import Path
import unittest
from openpyxl import load_workbook

BASE = Path(__file__).resolve().parent
BOOK = BASE / "output" / "business_finance_manager.xlsx"


class SampleReconciliationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        if not BOOK.exists():
            raise FileNotFoundError("Generate the Finance Manager workbook before running sample reconciliation tests.")
        cls.wb = load_workbook(BOOK, data_only=False)

    def test_journal_sample_entries_are_balanced(self):
        ws = self.wb["Journal"]
        debit = sum(ws.cell(r, 5).value or 0 for r in range(5, 505) if isinstance(ws.cell(r, 5).value, (int, float)))
        credit = sum(ws.cell(r, 6).value or 0 for r in range(5, 505) if isinstance(ws.cell(r, 6).value, (int, float)))
        self.assertAlmostEqual(debit, 32243.3333333)
        self.assertAlmostEqual(credit, 32243.3333333)

    def test_receivable_register_matches_journal_invoice_and_receipt(self):
        row = list(self.wb["Receivables"].iter_rows(min_row=3, max_row=3, values_only=True))[0]
        self.assertEqual(row[0], "AR-001")
        self.assertEqual(row[5], 3200)
        self.assertEqual(row[6], 3200)
        self.assertEqual(row[9].day, 20)

    def test_payable_register_matches_inventory_purchase_and_payment(self):
        row = list(self.wb["Payables"].iter_rows(min_row=3, max_row=3, values_only=True))[0]
        self.assertEqual(row[0], "AP-001")
        self.assertEqual(row[5], 1420)
        self.assertEqual(row[6], 1420)
        self.assertEqual(row[9].day, 2)

    def test_cash_register_has_all_non_payroll_sample_cash_movements(self):
        ws = self.wb["Transactions"]
        records = [tuple(ws.iter_rows(min_row=r, max_row=r, values_only=True))[0] for r in range(3, 8)]
        refs = {row[6]: row for row in records}
        self.assertEqual(set(refs), {"TX001", "TX002", "TX003", "TX004", "TX005"})
        self.assertEqual(refs["TX002"][0].day, 20)
        self.assertEqual(refs["TX004"][2], "Inventory")
        self.assertEqual(refs["TX004"][4], 1420)
        self.assertEqual(refs["TX005"][4], 1800)

    def test_inventory_sample_movements_start_at_first_input_row(self):
        ws = self.wb["Inventory"]
        records = [
            tuple(ws.iter_rows(min_row=row, max_row=row, values_only=True))[0]
            for row in range(5, 10)
        ]
        self.assertEqual(
            [(row[1], row[2], row[3], row[4], row[5]) for row in records],
            [
                ("SKU-001", "Widget", "Purchase", 100, 8),
                ("SKU-002", "Cable", "Purchase", 40, 3),
                ("SKU-001", "Widget", "Purchase", 50, 10),
                ("SKU-001", "Widget", "Sale", 20, 0),
                ("SKU-002", "Cable", "Sale", 10, 0),
            ],
        )

    def test_payroll_flows_into_pnl_budget_dashboard_and_cash_flow(self):
        pl = self.wb["Profit & Loss"]
        budget = self.wb["Monthly Budget"]
        dashboard = self.wb["Dashboard"]
        cash = self.wb["Cash Flow"]
        self.assertIn("Payroll!$I$3:$I$204", pl["C3"].value)
        self.assertIn("Payroll!$I$3:$I$204", budget["D12"].value)
        self.assertIn("Payroll!$I$3:$I$204", dashboard["D7"].value)
        self.assertIn("Payroll!$H$3:$H$204", cash["D3"].value)
        self.assertIn("Payroll!$A$3:$A$204", dashboard["D10"].value)
        self.assertIn("Tax!$A$5:$A$16", dashboard["G10"].value)

    def test_pdf_payroll_and_tax_kpis_follow_dashboard_period(self):
        exporter = (BASE / "export_report.py").read_text(encoding="utf-8")
        self.assertIn("net_pay=sum(payroll_net_by_month.values())", exporter)
        self.assertIn("tax_period=date(year,month_index,1)", exporter)
        self.assertIn("if start_date and tax_period<start_date or end_date and tax_period>end_date: continue", exporter)

    def test_tax_base_defaults_to_monthly_transaction_income(self):
        tax = self.wb["Tax"]
        self.assertIn("Transactions!$E$3:$E$1004", tax["B5"].value)
        self.assertIn("Transactions!$E$3:$E$1004", tax["B6"].value)

    def test_reconciliation_sheet_covers_all_core_registers(self):
        ws = self.wb["Reconciliation"]
        self.assertIn("Cash Flow", ws["B6"].value)
        self.assertIn("Accounts Receivable", ws["C8"].value)
        self.assertIn("Accounts Payable", ws["C9"].value)
        self.assertIn("Payroll Expense", ws["C10"].value)
        self.assertIn("Inventory", ws["C11"].value)
        self.assertIn("Cost of Goods Sold", ws["C12"].value)
        self.assertIn("Tax Payable", ws["C14"].value)
        self.assertIn("COUNTIF(E5:E14", ws["B16"].value)
        self.assertEqual(ws["A16"].value, "Failed Checks")

    def test_journal_is_not_auto_posted_from_registers(self):
        ws = self.wb["Journal"]
        self.assertEqual(ws["A5"].value.date(), __import__("datetime").date(2026, 1, 3))
        self.assertFalse(any(isinstance(ws.cell(r, 5).value, str) and "Payroll!" in ws.cell(r, 5).value for r in range(5, 505)))


if __name__ == "__main__":
    unittest.main(verbosity=2)

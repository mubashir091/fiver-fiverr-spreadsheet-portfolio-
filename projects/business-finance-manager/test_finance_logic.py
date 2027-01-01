import unittest
from datetime import date, datetime
from finance_logic import (
    summarize_transactions, summarize_inventory_cogs, value_inventory, validate_currency_code,
    validate_inventory, validate_transaction_rows, validate_payment_rows,
    calculate_tax_balance
)

class FinanceLogicTests(unittest.TestCase):
    def test_normalize_report_date_handles_excel_datetime_values(self):
        from finance_logic import normalize_report_date
        self.assertEqual(normalize_report_date(datetime(2026, 12, 31, 23, 59)), date(2026, 12, 31))
        self.assertEqual(normalize_report_date(date(2026, 12, 31)), date(2026, 12, 31))
        self.assertIsNone(normalize_report_date(None))

    def test_year_filter(self):
        rows=[(date(2026,1,1),"Income","Sales","a",100),(date(2025,1,1),"Income","Sales","b",900)]
        self.assertEqual(summarize_transactions(rows,2026)[0],{"income":100.0,"expenses":0.0})
    def test_inclusive_date_and_category_filter(self):
        rows=[(date(2026,2,1),"Income","Sales","a",40),(date(2026,2,28),"Expense","Rent","b",10),(date(2026,3,1),"Income","Sales","c",90)]
        self.assertEqual(summarize_transactions(rows,2026,date(2026,2,1),date(2026,2,28),"Sales")[0],{"income":40.0,"expenses":0.0})
    def test_inventory_cogs_is_summarized_by_date_and_category(self):
        rows=[
            (date(2025,12,1),"C","Other","Purchase",10,4),
            (date(2026,1,1),"A","Widget","Purchase",10,10),
            (date(2026,1,2),"A","Widget","Sale",2,0),
            (date(2026,2,1),"B","Cable","Purchase",10,5),
            (date(2026,2,2),"B","Cable","Sale",3,0),
            (date(2026,3,1),"C","Other","Sale",2,0),
            (date(2027,1,1),"D","Future","Purchase",5,2),
        ]
        total,monthly=summarize_inventory_cogs(rows,2026,date(2026,1,1),date(2026,12,31),"All")
        self.assertEqual(total,43.0)
        self.assertEqual(monthly[1],20.0)
        self.assertEqual(monthly[2],15.0)
        self.assertEqual(monthly[3],8.0)
        self.assertEqual(summarize_inventory_cogs(rows,2026,category="Sales")[0],43.0)
        self.assertEqual(summarize_inventory_cogs(rows,2026,category="Rent")[0],0.0)
        self.assertEqual(summarize_inventory_cogs(rows,2026,category="Product Revenue",sales_category="Product Revenue")[0],43.0)
        self.assertEqual(summarize_inventory_cogs(rows,2026,category="Sales",sales_category="Product Revenue")[0],0.0)

    def test_inventory_purchase_cash_expense_is_not_double_counted(self):
        rows=[
            (date(2026,1,1),"Expense","Inventory","Stock purchase",500),
            (date(2026,1,2),"Expense","Rent","Office rent",100),
        ]
        totals,monthly=summarize_transactions(rows,2026)
        self.assertEqual(totals["expenses"],100.0)
        self.assertEqual(monthly[1][1],100.0)

    def test_custom_inventory_purchase_category_is_not_double_counted(self):
        rows=[
            (date(2026,1,1),"Expense","Stock Purchases","Stock purchase",500),
            (date(2026,1,2),"Expense","Rent","Office rent",100),
        ]
        totals,monthly=summarize_transactions(rows,2026,inventory_category="Stock Purchases")
        self.assertEqual(totals["expenses"],100.0)
        self.assertEqual(monthly[1][1],100.0)

    def test_multiple_skus_have_independent_costs(self):
        rows=[(date(2026,1,1),"A","A","Purchase",10,2),(date(2026,1,1),"B","B","Purchase",10,10),(date(2026,1,2),"A","A","Sale",5,0),(date(2026,1,3),"A","A","Purchase",5,4),(date(2026,1,4),"B","B","Sale",2,0)]
        x=value_inventory(rows)
        self.assertEqual(x["A"],{"qty":10.0,"value":30.0,"cogs":10.0})
        self.assertEqual(x["B"],{"qty":8.0,"value":80.0,"cogs":20.0})
    def test_weighted_average(self):
        rows=[(date(2026,1,1),"A","A","Purchase",10,2),(date(2026,1,2),"A","A","Purchase",10,4),(date(2026,1,3),"A","A","Sale",5,0)]
        x=value_inventory(rows)["A"]
        self.assertAlmostEqual(x["cogs"],15); self.assertAlmostEqual(x["value"],45)
    def test_overselling_is_not_hidden(self):
        rows=[(date(2026,1,1),"A","A","Purchase",4,5),(date(2026,1,2),"A","A","Sale",7,0)]
        self.assertEqual(value_inventory(rows)["A"]["qty"],-3)
        self.assertTrue(any("Overselling" in x["issue"] for x in validate_inventory(rows)))
    def test_purchase_after_oversell_values_only_stock_above_zero(self):
        rows=[
            (date(2026,1,1),"A","A","Purchase",4,5),
            (date(2026,1,2),"A","A","Sale",7,0),
            (date(2026,1,3),"A","A","Purchase",5,10),
        ]
        result=value_inventory(rows)["A"]
        self.assertEqual(result["qty"],2)
        self.assertEqual(result["value"],20)
        self.assertEqual(result["cogs"],20)

    def test_inventory_valuation_ignores_invalid_movement_dates(self):
        rows=[(None,"A","A","Purchase",5,10)]
        self.assertEqual(value_inventory(rows),{})

    def test_missing_or_whitespace_sku_is_reported(self):
        rows=[(date(2026,1,1),"   ","Widget","Purchase",5,10)]
        self.assertTrue(any(x["issue"]=="Missing SKU" for x in validate_inventory(rows)))
        self.assertEqual(value_inventory(rows),{})

    def test_invalid_purchase_cost_does_not_create_available_stock(self):
        rows=[
            (date(2026,1,1),"A","Widget","Purchase",5,-2),
            (date(2026,1,2),"A","Widget","Sale",1,0),
        ]
        issues=validate_inventory(rows)
        self.assertTrue(any("unit cost" in x["issue"] for x in issues))
        self.assertTrue(any("Overselling" in x["issue"] for x in issues))
        self.assertEqual(value_inventory(rows)["A"]["qty"],-1)

    def test_invalid_movement_is_not_valued(self):
        rows=[(date(2026,1,1),"A","Widget","Adjustment",5,10)]
        self.assertTrue(any("Movement must be" in x["issue"] for x in validate_inventory(rows)))
        self.assertEqual(value_inventory(rows),{})

    def test_invalid_dashboard_date_type_raises_clear_error(self):
        with self.assertRaisesRegex(ValueError,"valid date"):
            summarize_transactions([],2026,"not-a-date",date(2026,12,31))

    def test_formula_only_blank_ar_ap_rows_are_ignored(self):
        blank_row=(None,None,None,None,None,None,None,"=IF(A5=\"\",\"\",F5-G5)","=IF(A5=\"\",\"\",\"Open\")",None)
        self.assertEqual(validate_payment_rows([blank_row]),[])

    def test_invalid_inventory_cost_and_quantity(self):
        rows=[(date(2026,1,1),"A","A","Purchase",3,-2),(date(2026,1,2),"B","B","Sale",0,0)]
        issues=validate_inventory(rows)
        self.assertTrue(any("unit cost" in x["issue"] for x in issues))
        self.assertTrue(any("positive number" in x["issue"] for x in issues))
    def test_out_of_order_inventory_is_flagged(self):
        rows=[(date(2026,2,1),"A","A","Purchase",5,2),(date(2026,1,1),"A","A","Purchase",5,4)]
        self.assertTrue(any("Out-of-order" in x["issue"] for x in validate_inventory(rows)))

    def test_multiple_rows_before_latest_inventory_date_are_flagged(self):
        rows=[
            (date(2026,2,1),"A","A","Purchase",5,2),
            (date(2026,1,1),"A","A","Purchase",5,4),
            (date(2026,1,15),"A","A","Purchase",5,3),
        ]
        issues=[x for x in validate_inventory(rows) if "Out-of-order" in x["issue"]]
        self.assertEqual([x["row"] for x in issues],[6,7])
    def test_reversed_dashboard_dates_raise_error(self):
        with self.assertRaises(ValueError):
            summarize_transactions([],2026,date(2026,12,31),date(2026,1,1))
    def test_transaction_validation(self):
        rows=[(None,"Income","Sales","bad",10),(date(2026,1,1),"Expense","Rent","bad",-2)]
        self.assertEqual(len(validate_transaction_rows(rows)),2)
    def test_overpayment_is_flagged(self):
        rows=[("INV-1","Client",date(2026,1,1),date(2026,1,5),"Work",100,120)]
        self.assertTrue(any("Overpayment" in x["issue"] for x in validate_payment_rows(rows)))

    def test_payment_dates_are_validated(self):
        rows=[("INV-1","Client",None,None,"Work",100,20,None,None,None)]
        issues=validate_payment_rows(rows)
        self.assertTrue(any(x["issue"]=="Missing or invalid issue date" for x in issues))
        self.assertTrue(any(x["issue"]=="Missing or invalid due date" for x in issues))
        self.assertTrue(any(x["issue"]=="Missing or invalid last payment date" for x in issues))

    def test_due_date_cannot_precede_issue_date(self):
        rows=[("INV-1","Client",date(2026,1,10),date(2026,1,5),"Work",100,0)]
        self.assertTrue(any(x["issue"]=="Due date is before issue date" for x in validate_payment_rows(rows)))

    def test_last_payment_date_cannot_precede_issue_date(self):
        rows=[("INV-1","Client",date(2026,1,10),date(2026,1,20),"Work",100,20,None,None,date(2026,1,5))]
        self.assertTrue(any(x["issue"]=="Last payment date is before issue date" for x in validate_payment_rows(rows)))

    def test_last_payment_date_required_when_payment_recorded(self):
        rows=[("INV-1","Client",date(2026,1,1),date(2026,1,5),"Work",100,20)]
        self.assertTrue(any("last payment date" in x["issue"] for x in validate_payment_rows(rows)))

    def test_valid_receivable_or_payable_dates_pass(self):
        rows=[("INV-1","Client",date(2026,1,1),date(2026,1,5),"Work",100,20,None,None,date(2026,1,3))]
        self.assertEqual(validate_payment_rows(rows),[])

    def test_whitespace_invoice_reference_is_flagged(self):
        rows=[("   ","Client",date(2026,1,1),date(2026,1,5),"Work",100,0)]
        self.assertTrue(any("Missing invoice reference" in x["issue"] for x in validate_payment_rows(rows)))
    def test_alternate_reporting_year_and_datetime_rows(self):
        rows=[(date(2027,1,1),"Income","Sales","client A",125),(datetime(2027,2,1),"Expense","Rent","client A",25),(date(2026,12,31),"Income","Sales","prior year",500)]
        totals,monthly=summarize_transactions(rows,2027)
        self.assertEqual(totals,{"income":125.0,"expenses":25.0})
        self.assertEqual(monthly[2],[0.0,25.0])
    def test_all_category_includes_multiple_client_categories(self):
        rows=[(date(2026,4,1),"Income","Consulting","a",100),(date(2026,4,2),"Expense","Software","b",20)]
        self.assertEqual(summarize_transactions(rows,2026,category="All")[0],{"income":100.0,"expenses":20.0})
    def test_excel_datetime_filter_bounds(self):
        rows=[(datetime(2026,5,1),"Income","Services","inside",60),(datetime(2026,5,31),"Expense","Rent","inside",15),(datetime(2026,6,1),"Income","Services","outside",90)]
        totals,_=summarize_transactions(rows,2026,datetime(2026,5,1),datetime(2026,5,31),"All")
        self.assertEqual(totals,{"income":60.0,"expenses":15.0})
    def test_tax_balance_resolves_settings_linked_rate(self):
        rows = [
            (date(2026, 1, 1), 1000, "=Settings!$B$5", 100, 50, 75, 25, 25),
            (date(2026, 2, 1), 500, 0.20, 100, 20, 80, 30, 50),
        ]
        self.assertAlmostEqual(calculate_tax_balance(rows, 0.10), 75.0)

    def test_tax_balance_ignores_invalid_rate_and_negative_deductions(self):
        rows = [
            (date(2026, 1, 1), 1000, "=Settings!$B$5", 100, -50, 75, -25, 25),
            (date(2026, 2, 1), 500, "not-a-rate", 100, 20, 80, 30, 50),
        ]
        self.assertAlmostEqual(calculate_tax_balance(rows, 0.10), 100.0)

    def test_currency_code_is_normalized_and_validated(self):
        self.assertEqual(validate_currency_code("pkr"),"PKR")
        self.assertEqual(validate_currency_code("USD"),"USD")
        for value in ("US","USDD","1PK","",None):
            with self.subTest(value=value):
                with self.assertRaises(ValueError): validate_currency_code(value)
    def test_empty_or_invalid_rows_are_ignored(self):
        rows=[(None,"Income","Sales","missing date",100),(date(2026,1,1),"Income","Sales","bad amount","100")]
        self.assertEqual(summarize_transactions(rows,2026)[0],{"income":0.0,"expenses":0.0})

if __name__=="__main__": unittest.main(verbosity=2)

import unittest
from datetime import date
from finance_logic import summarize_transactions, value_inventory, validate_currency_code
class FinanceLogicTests(unittest.TestCase):
 def test_year_filter(self):
  rows=[(date(2026,1,1),"Income","Sales","a",100),(date(2025,1,1),"Income","Sales","b",900)]
  self.assertEqual(summarize_transactions(rows,2026)[0],{"income":100.0,"expenses":0.0})
 def test_inclusive_date_and_category_filter(self):
  rows=[(date(2026,2,1),"Income","Sales","a",40),(date(2026,2,28),"Expense","Rent","b",10),(date(2026,3,1),"Income","Sales","c",90)]
  self.assertEqual(summarize_transactions(rows,2026,date(2026,2,1),date(2026,2,28),"Sales")[0],{"income":40.0,"expenses":0.0})
 def test_multiple_skus_have_independent_costs(self):
  rows=[(date(2026,1,1),"A","A","Purchase",10,2),(date(2026,1,1),"B","B","Purchase",10,10),(date(2026,1,2),"A","A","Sale",5,0),(date(2026,1,3),"A","A","Purchase",5,4),(date(2026,1,4),"B","B","Sale",2,0)]
  x=value_inventory(rows)
  self.assertEqual(x["A"],{"qty":10.0,"value":30.0,"cogs":10.0}); self.assertEqual(x["B"],{"qty":8.0,"value":80.0,"cogs":20.0})
 def test_weighted_average(self):
  rows=[(date(2026,1,1),"A","A","Purchase",10,2),(date(2026,1,2),"A","A","Purchase",10,4),(date(2026,1,3),"A","A","Sale",5,0)]
  x=value_inventory(rows)["A"]; self.assertAlmostEqual(x["cogs"],15); self.assertAlmostEqual(x["value"],45)
 def test_alternate_reporting_year_and_datetime_rows(self):
  from datetime import datetime
  rows=[(date(2027,1,1),"Income","Sales","client A",125),(datetime(2027,2,1),"Expense","Rent","client A",25),(date(2026,12,31),"Income","Sales","prior year",500)]
  totals,monthly=summarize_transactions(rows,2027)
  self.assertEqual(totals,{"income":125.0,"expenses":25.0})
  self.assertEqual(monthly[2],[0.0,25.0])
 def test_all_category_includes_multiple_client_categories(self):
  rows=[(date(2026,4,1),"Income","Consulting","a",100),(date(2026,4,2),"Expense","Software","b",20)]
  totals,_=summarize_transactions(rows,2026,category="All")
  self.assertEqual(totals,{"income":100.0,"expenses":20.0})
 def test_excel_datetime_filter_bounds(self):
  from datetime import datetime
  rows=[(datetime(2026,5,1),"Income","Services","inside",60),(datetime(2026,5,31),"Expense","Rent","inside",15),(datetime(2026,6,1),"Income","Services","outside",90)]
  totals,_=summarize_transactions(rows,2026,datetime(2026,5,1),datetime(2026,5,31),"All")
  self.assertEqual(totals,{"income":60.0,"expenses":15.0})
 def test_currency_code_is_normalized_and_validated(self):
  self.assertEqual(validate_currency_code("pkr"), "PKR")
  self.assertEqual(validate_currency_code("USD"), "USD")
  for value in ("US", "USDD", "1PK", "", None):
   with self.subTest(value=value):
    with self.assertRaises(ValueError): validate_currency_code(value)
 def test_empty_or_invalid_rows_are_ignored(self):
  rows=[(None,"Income","Sales","missing date",100),(date(2026,1,1),"Income","Sales","bad amount","100")]
  self.assertEqual(summarize_transactions(rows,2026)[0],{"income":0.0,"expenses":0.0})
if __name__=="__main__": unittest.main(verbosity=2)

import sys
import unittest
from pathlib import Path
from datetime import date

import pandas as pd
from openpyxl import load_workbook

PROJECT_DIR = Path(__file__).resolve().parent
ROOT_DIR = PROJECT_DIR.parent.parent
sys.path.insert(0, str(PROJECT_DIR))
sys.path.insert(0, str(ROOT_DIR / 'template'))

from generate import build_summaries
from sales_logic import (
    count_distinct_orders,
    build_distinct_order_formula,
    build_dynamic_chart_range,
    parse_finite_number,
)


class SalesOrderCountTests(unittest.TestCase):
    def setUp(self):
        self.rows = [
            {'Order_ID':'O-100','Order_Date':date(2026,1,5),'Product':'A','Category':'X','Sales_Rep':'Sam','Region':'East','Revenue':100.0,'Profit':30.0,'Quantity':1,'Month':'Jan 2026'},
            {'Order_ID':'O-100','Order_Date':date(2026,1,5),'Product':'B','Category':'Y','Sales_Rep':'Sam','Region':'East','Revenue':200.0,'Profit':60.0,'Quantity':2,'Month':'Jan 2026'},
            {'Order_ID':'O-101','Order_Date':date(2026,1,6),'Product':'A','Category':'X','Sales_Rep':'Lee','Region':'West','Revenue':50.0,'Profit':15.0,'Quantity':1,'Month':'Jan 2026'},
        ]

    def test_multiple_lines_for_one_order_count_once(self):
        self.assertEqual(count_distinct_orders(self.rows), 2)

    def test_product_groups_count_orders_once_per_product(self):
        self.assertEqual(count_distinct_orders(self.rows, group_field='Product', group_value='A'), 2)
        self.assertEqual(count_distinct_orders(self.rows, group_field='Product', group_value='B'), 1)

    def test_v1_product_category_rep_and_region_summaries_are_distinct(self):
        frame = pd.DataFrame(self.rows)
        monthly, products, categories, reps, regions = build_summaries(frame)
        self.assertEqual(int(monthly.loc[0, 'Orders']), 2)
        self.assertEqual(int(products.loc[products['Product'] == 'A', 'Orders'].iloc[0]), 2)
        self.assertEqual(int(products.loc[products['Product'] == 'B', 'Orders'].iloc[0]), 1)
        self.assertEqual(int(categories.loc[categories['Category'] == 'X', 'Orders'].iloc[0]), 2)
        self.assertEqual(int(categories.loc[categories['Category'] == 'Y', 'Orders'].iloc[0]), 1)
        self.assertEqual(int(reps.loc[reps['Sales_Rep'] == 'Sam', 'Orders'].iloc[0]), 1)
        self.assertEqual(int(regions.loc[regions['Region'] == 'East', 'Orders'].iloc[0]), 1)

    def test_formula_uses_dynamic_distinct_count_pattern(self):
        formula = build_distinct_order_formula('OrderRange', [('DateRange', '">="&Dashboard!$B$4')], ['DateRange>=Dashboard!$B$4'])
        self.assertIn('SUMPRODUCT', formula)
        self.assertIn('COUNTIFS', formula)
        self.assertIn('IFERROR(1/COUNTIFS', formula)

    def test_finite_numeric_parser_rejects_nan_and_infinity(self):
        for value in ("nan", "NaN", "inf", "-inf", "Infinity"):
            with self.subTest(value=value):
                with self.assertRaisesRegex(ValueError, "Non-finite"):
                    parse_finite_number(value, "Unit_Price", 7)

    def test_finite_numeric_parser_accepts_valid_numbers(self):
        self.assertEqual(parse_finite_number("12.50", "Unit_Price", 7), 12.5)
        self.assertEqual(parse_finite_number("0", "Quantity", 8), 0.0)

    def test_dynamic_chart_range_helper_uses_last_populated_category(self):
        formula = build_dynamic_chart_range("Monthly Trends", "B", "A")
        self.assertEqual(
            formula,
            "'Monthly Trends'!$B$2:INDEX('Monthly Trends'!$B:$B,"
            "MAX(2,COUNTA('Monthly Trends'!$A:$A)))",
        )
        product_formula = build_dynamic_chart_range("Product Analysis", "A", "A")
        self.assertIn("COUNTA('Product Analysis'!$A:$A)", product_formula)
        with self.assertRaises(ValueError):
            build_dynamic_chart_range("Monthly Trends", "B2", "A")

    def test_v2_charts_use_dynamic_named_ranges(self):
        workbook_path = PROJECT_DIR / 'output' / 'sales_performance_dashboard_v2.xlsx'
        workbook = load_workbook(workbook_path, data_only=False)
        dashboard = workbook['Dashboard']

        self.assertEqual(len(dashboard._charts), 2)
        expected_names = {
            'SalesMonthlyCategories',
            'SalesMonthlyRevenue',
            'SalesMonthlyProfit',
            'SalesProductCategories',
            'SalesProductRevenue',
        }
        self.assertTrue(expected_names.issubset(set(workbook.defined_names)))

        expected_ranges = {
            'SalesMonthlyCategories': "'Monthly Trends'!$A$2:INDEX('Monthly Trends'!$A:$A,MAX(2,COUNTA('Monthly Trends'!$A:$A)))",
            'SalesMonthlyRevenue': "'Monthly Trends'!$B$2:INDEX('Monthly Trends'!$B:$B,MAX(2,COUNTA('Monthly Trends'!$A:$A)))",
            'SalesMonthlyProfit': "'Monthly Trends'!$C$2:INDEX('Monthly Trends'!$C:$C,MAX(2,COUNTA('Monthly Trends'!$A:$A)))",
            'SalesProductCategories': "'Product Analysis'!$A$2:INDEX('Product Analysis'!$A:$A,MAX(2,COUNTA('Product Analysis'!$A:$A)))",
            'SalesProductRevenue': "'Product Analysis'!$B$2:INDEX('Product Analysis'!$B:$B,MAX(2,COUNTA('Product Analysis'!$A:$A)))",
        }
        for name, expected_formula in expected_ranges.items():
            self.assertEqual(workbook.defined_names[name].attr_text, expected_formula, name)

        self.assertTrue(workbook.calculation.fullCalcOnLoad)
        self.assertTrue(workbook.calculation.forceFullCalc)
        self.assertEqual(workbook.calculation.calcMode, 'auto')

        monthly_chart, product_chart = dashboard._charts
        self.assertEqual(len(monthly_chart.series), 2)
        self.assertEqual(monthly_chart.series[0].val.numRef.f, 'SalesMonthlyRevenue')
        self.assertEqual(monthly_chart.series[1].val.numRef.f, 'SalesMonthlyProfit')
        for series in monthly_chart.series:
            self.assertEqual(series.cat.numRef.f, 'SalesMonthlyCategories')

        self.assertEqual(len(product_chart.series), 1)
        self.assertEqual(product_chart.series[0].val.numRef.f, 'SalesProductRevenue')
        self.assertEqual(product_chart.series[0].cat.strRef.f, 'SalesProductCategories')
        workbook.close()

    def test_v2_workbook_uses_distinct_order_formulas_in_every_order_metric(self):
        workbook_path = PROJECT_DIR / 'output' / 'sales_performance_dashboard_v2.xlsx'
        workbook = load_workbook(workbook_path, data_only=False)
        formula_cells = [
            ('Dashboard', 'E9'),
            ('Monthly Trends', 'D2'),
            ('Product Analysis', 'E2'),
            ('Region Analysis', 'D2'),
            ('Rep Analysis', 'D2'),
        ]
        for sheet_name, cell_ref in formula_cells:
            formula = workbook[sheet_name][cell_ref].value
            self.assertIsInstance(formula, str)
            self.assertIn('SUMPRODUCT', formula, f'{sheet_name}!{cell_ref}')
            self.assertIn('COUNTIFS', formula, f'{sheet_name}!{cell_ref}')
        self.assertIn('EDATE', workbook['Monthly Trends']['D2'].value)
        workbook.close()


if __name__ == '__main__':
    unittest.main()

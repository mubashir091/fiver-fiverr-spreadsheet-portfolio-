import sys
import unittest
import shutil
import subprocess
import tempfile
from pathlib import Path
from datetime import date, timedelta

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

    def test_v2_charts_use_dynamic_product_ranges_and_fit_page(self):
        workbook_path = PROJECT_DIR / 'output' / 'sales_performance_dashboard_v2.xlsx'
        workbook = load_workbook(workbook_path, data_only=False)
        dashboard = workbook['Dashboard']

        self.assertEqual(len(dashboard._charts), 2)
        monthly_chart, product_chart = dashboard._charts
        monthly_last = workbook['Monthly Trends'].max_row
        monthly_category_ref = "'Monthly Trends'!$A$2:$A$" + str(monthly_last)

        self.assertEqual(len(monthly_chart.series), 2)
        self.assertEqual(
            monthly_chart.series[0].val.numRef.f,
            "'Monthly Trends'!$B$2:$B$" + str(monthly_last),
        )
        self.assertEqual(
            monthly_chart.series[1].val.numRef.f,
            "'Monthly Trends'!$C$2:$C$" + str(monthly_last),
        )
        for series in monthly_chart.series:
            category_ref = series.cat.strRef.f if series.cat.strRef else series.cat.numRef.f
            self.assertEqual(category_ref, monthly_category_ref)

        self.assertEqual(len(product_chart.series), 1)
        self.assertEqual(
            product_chart.x_axis.title.tx.rich.p[0].r[0].t,
            "Product",
        )
        self.assertEqual(
            product_chart.y_axis.title.tx.rich.p[0].r[0].t,
            "Revenue",
        )
        for chart in (monthly_chart, product_chart):
            self.assertAlmostEqual(chart.anchor.ext.cx / 360000, 13.2, places=2)
            self.assertAlmostEqual(chart.anchor.ext.cy / 360000, 8, places=2)
        self.assertEqual(
            product_chart.series[0].val.numRef.f,
            "'Chart Data'!$B$2:$B$11",
        )
        self.assertEqual(
            product_chart.series[0].cat.strRef.f,
            "'Chart Data'!$A$2:$A$11",
        )
        self.assertEqual(workbook["Chart Data"].sheet_state, "visible")
        self.assertTrue(product_chart.visible_cells_only)
        self.assertEqual(monthly_chart.x_axis.axPos, "b")
        self.assertEqual(monthly_chart.y_axis.axPos, "l")
        self.assertEqual(product_chart.x_axis.axPos, "l")
        self.assertEqual(product_chart.y_axis.axPos, "b")
        self.assertEqual(workbook["Dashboard"].max_row, 34)
        self.assertTrue(workbook["Product Analysis"].column_dimensions["F"].hidden)
        self.assertIn("RANK", workbook["Product Analysis"]["F2"].value)
        self.assertIn("OR(", workbook["Product Analysis"]["F2"].value)
        self.assertIn("INDEX", workbook["Chart Data"]["A2"].value)

        self.assertEqual(dashboard.page_setup.orientation, "landscape")
        self.assertEqual(dashboard.page_setup.fitToWidth, 1)
        self.assertEqual(dashboard.page_setup.fitToHeight, 1)
        self.assertTrue(dashboard.sheet_properties.pageSetUpPr.fitToPage)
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


    def test_v2_has_prepared_rows_and_editable_category_slots(self):
        workbook_path = PROJECT_DIR / 'output' / 'sales_performance_dashboard_v2.xlsx'
        workbook = load_workbook(workbook_path, data_only=False)
        data = workbook['Sales Data']
        self.assertEqual(data['K2001'].value, '=IF(COUNTA(A2001:J2001)=0,"",H2001*I2001)')
        self.assertEqual(data['L2001'].value, '=IF(COUNTA(A2001:J2001)=0,"",H2001*J2001)')
        self.assertEqual(data.tables['SalesTable'].ref, 'A1:O2001')
        self.assertEqual(workbook['Lists'].sheet_state, 'visible')
        self.assertEqual(workbook['Product Analysis'].max_row, 51)
        self.assertEqual(workbook['Region Analysis'].max_row, 51)
        self.assertEqual(workbook['Rep Analysis'].max_row, 51)
        self.assertIn('Lists!A3', workbook['Product Analysis']['A2'].value)
        self.assertIn('Lists!B3', workbook['Region Analysis']['A2'].value)
        self.assertIn('Lists!C3', workbook['Rep Analysis']['A2'].value)
        product_chart = workbook['Dashboard']._charts[1]
        self.assertEqual(product_chart.series[0].val.numRef.f, "'Chart Data'!$B$2:$B$11")
        self.assertEqual(product_chart.series[0].cat.strRef.f, "'Chart Data'!$A$2:$A$11")
        self.assertEqual(workbook["Chart Data"].sheet_state, "visible")
        workbook.close()

    def test_v2_generated_formula_results_are_cached(self):
        workbook_path = PROJECT_DIR / 'output' / 'sales_performance_dashboard_v2.xlsx'
        workbook = load_workbook(workbook_path, data_only=True, read_only=True)
        required = {
            'Dashboard': ['A9', 'C9', 'E9', 'G9', 'A13', 'C13', 'E13'],
            'Monthly Trends': ['B2', 'C2'],
            'Product Analysis': ['B2', 'C2'],
        }
        for sheet_name, cells in required.items():
            for cell_ref in cells:
                with self.subTest(sheet=sheet_name, cell=cell_ref):
                    self.assertIsNotNone(workbook[sheet_name][cell_ref].value)
        workbook.close()


    def test_v2_new_row_and_new_categories_update_dashboard_and_chart(self):
        source = PROJECT_DIR / 'output' / 'sales_performance_dashboard_v2.xlsx'
        baseline_book = load_workbook(source, data_only=True, read_only=True)
        baseline = {
            cell: baseline_book['Dashboard'][cell].value
            for cell in ('A9', 'C9', 'E9', 'G9')
        }
        baseline_book.close()

        with tempfile.TemporaryDirectory(prefix='sales-v2-dynamic-') as temp_dir:
            test_file = Path(temp_dir) / source.name
            shutil.copy2(source, test_file)
            workbook = load_workbook(test_file, data_only=False)
            data = workbook['Sales Data']
            new_row = next(
                row for row in range(2, 2002)
                if data.cell(row, 1).value in (None, '')
            )
            end_date = workbook['Dashboard']['D4'].value
            new_date = end_date - timedelta(days=2)
            new_values = [
                'QA-NEW-ORDER', new_date, 'QA Test Customer',
                'QA New Product', 'QA New Category', 'QA New Region',
                'QA New Rep', 2, 100, 40
            ]
            for column, value in enumerate(new_values, start=1):
                data.cell(new_row, column).value = value

            lists = workbook['Lists']
            for column, category in [
                (1, 'QA New Product'),
                (2, 'QA New Region'),
                (3, 'QA New Rep'),
            ]:
                target_row = next(
                    row for row in range(2, 53)
                    if lists.cell(row, column).value in (None, '')
                )
                lists.cell(target_row, column).value = category
            workbook.save(test_file)
            workbook.close()

            subprocess.run(
                [
                    sys.executable,
                    str(ROOT_DIR / 'scripts' / 'recalculate_xlsx.py'),
                    str(test_file),
                ],
                cwd=ROOT_DIR,
                check=True,
                capture_output=True,
                text=True,
                timeout=240,
            )

            result = load_workbook(test_file, data_only=True, read_only=True)
            dashboard = result['Dashboard']
            self.assertAlmostEqual(dashboard['A9'].value, baseline['A9'] + 200)
            self.assertAlmostEqual(dashboard['C9'].value, baseline['C9'] + 120)
            self.assertEqual(dashboard['E9'].value, baseline['E9'] + 1)
            self.assertAlmostEqual(dashboard['G9'].value, baseline['G9'] + 2)

            for sheet_name, category, expected in [
                ('Product Analysis', 'QA New Product', [200, 120, 2, 1]),
                ('Region Analysis', 'QA New Region', [200, 120, 1, 2]),
                ('Rep Analysis', 'QA New Rep', [200, 120, 1, 2]),
            ]:
                sheet = result[sheet_name]
                category_row = next(
                    row for row in range(2, 52)
                    if sheet.cell(row, 1).value == category
                )
                actual = [sheet.cell(category_row, col).value for col in range(2, 6)]
                self.assertEqual(actual, expected, sheet_name)
            chart_products = [
                result["Chart Data"].cell(row, 1).value
                for row in range(2, 12)
            ]
            self.assertIn("QA New Product", chart_products)
            qa_chart_row = chart_products.index("QA New Product") + 2
            self.assertAlmostEqual(
                result["Chart Data"].cell(qa_chart_row, 2).value,
                200.0,
            )
            result.close()

            chart_book = load_workbook(test_file, data_only=False)
            product_chart = chart_book['Dashboard']._charts[1]
            self.assertEqual(
                product_chart.series[0].val.numRef.f,
                "'Chart Data'!$B$2:$B$11",
            )
            self.assertEqual(
                product_chart.series[0].cat.strRef.f,
                "'Chart Data'!$A$2:$A$11",
            )
            self.assertEqual(chart_book["Chart Data"].sheet_state, "visible")
            chart_book.close()


    def test_v2_sales_data_print_layout_and_input_calculated_distinction(self):
        workbook_path = PROJECT_DIR / 'output' / 'sales_performance_dashboard_v2.xlsx'
        workbook = load_workbook(workbook_path, data_only=False)
        data = workbook['Sales Data']
        self.assertEqual(str(data.print_area), "'Sales Data'!$A$1:$O$13")
        self.assertEqual(data.page_setup.orientation, 'landscape')
        self.assertEqual(data.page_setup.fitToWidth, 1)
        self.assertEqual(data.page_setup.fitToHeight, 0)
        self.assertTrue(data.sheet_properties.pageSetUpPr.fitToPage)
        self.assertEqual(data.print_title_rows, '$1:$1')
        self.assertEqual(data['A2'].fill.fgColor.rgb[-6:], 'F3F7FC')
        self.assertEqual(data['J2001'].fill.fgColor.rgb[-6:], 'F3F7FC')
        self.assertEqual(data['K2'].fill.fgColor.rgb[-6:], 'F1F7EE')
        self.assertEqual(data['O2001'].fill.fgColor.rgb[-6:], 'F1F7EE')
        self.assertEqual(data['A1'].fill.fgColor.rgb[-6:], '4472C4')
        self.assertEqual(data['K1'].fill.fgColor.rgb[-6:], '548235')
        self.assertEqual(data.tables['SalesTable'].ref, 'A1:O2001')
        dashboard = workbook['Dashboard']
        self.assertEqual(dashboard['A6'].value, 'Sales Rep')
        workbook.close()


    def test_v2_analysis_and_instructions_have_compact_print_layouts(self):
        workbook_path = PROJECT_DIR / 'output' / 'sales_performance_dashboard_v2.xlsx'
        workbook = load_workbook(workbook_path, data_only=False)

        expected = {
            'Monthly Trends': f"'Monthly Trends'!$A$1:$E${workbook['Monthly Trends'].max_row}",
            'Product Analysis': "'Product Analysis'!$A$1:$E$7",
            'Region Analysis': "'Region Analysis'!$A$1:$E$5",
            'Rep Analysis': "'Rep Analysis'!$A$1:$E$4",
        }
        # Print areas include populated dimensions, not all 50 prepared slots.
        for sheet_name, print_area in expected.items():
            sheet = workbook[sheet_name]
            self.assertEqual(str(sheet.print_area), print_area)
            self.assertEqual(sheet.page_setup.orientation, 'landscape')
            self.assertEqual(sheet.page_setup.fitToWidth, 1)
            self.assertEqual(sheet.page_setup.fitToHeight, 0)
            self.assertTrue(sheet.sheet_properties.pageSetUpPr.fitToPage)
            self.assertEqual(sheet.print_title_rows, '$1:$1')

        instructions = workbook['Instructions']
        self.assertEqual(str(instructions.print_area), "'Instructions'!$A$1:$B$14")
        self.assertEqual(instructions.page_setup.orientation, 'landscape')
        self.assertEqual(instructions.page_setup.fitToWidth, 1)
        self.assertEqual(instructions.page_setup.fitToHeight, 1)
        self.assertTrue(instructions.sheet_properties.pageSetUpPr.fitToPage)
        # Prepared analysis capacity remains available for future categories.
        self.assertEqual(workbook['Product Analysis'].max_row, 51)
        self.assertEqual(workbook['Region Analysis'].max_row, 51)
        self.assertEqual(workbook['Rep Analysis'].max_row, 51)
        workbook.close()


if __name__ == '__main__':
    unittest.main()

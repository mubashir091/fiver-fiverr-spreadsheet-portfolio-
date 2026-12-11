import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

import create_workbook as generator


class EcommerceWorkbookTests(unittest.TestCase):
    def test_sample_products_load_and_skus_are_unique(self):
        products = generator.load_products()
        self.assertGreater(len(products), 0)
        skus = [item["SKU"].casefold() for item in products]
        self.assertEqual(len(skus), len(set(skus)))

    def _write_csv(self, folder, rows):
        path = Path(folder) / "products.csv"
        with path.open("w", encoding="utf-8", newline="") as file:
            file.write(
                "SKU,Product Name,Category,Unit Price,Units in Stock,Reorder Level,Supplier\n"
            )
            for row in rows:
                file.write(",".join(row) + "\n")
        return path

    def test_duplicate_sku_is_rejected_case_insensitively(self):
        with tempfile.TemporaryDirectory() as folder:
            path = self._write_csv(folder, [
                ["SKU-1", "Item A", "Office", "10", "5", "2", "Supplier"],
                ["sku-1", "Item B", "Office", "12", "4", "2", "Supplier"],
            ])
            with patch.object(generator, "CSV_FILE", path):
                with self.assertRaisesRegex(ValueError, "Duplicate SKU"):
                    generator.load_products()

    def test_non_finite_price_is_rejected(self):
        with tempfile.TemporaryDirectory() as folder:
            path = self._write_csv(folder, [
                ["SKU-1", "Item A", "Office", "inf", "5", "2", "Supplier"],
            ])
            with patch.object(generator, "CSV_FILE", path):
                with self.assertRaises(ValueError):
                    generator.load_products()

    def test_workbook_has_formulas_validations_and_dashboard_chart(self):
        products = generator.load_products()
        workbook = Workbook()
        last_row = generator.build_catalogue(workbook, products)
        generator.build_inventory(workbook, last_row)
        generator.build_dashboard(workbook, products, last_row)
        generator.build_instructions(workbook)

        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "inventory.xlsx"
            workbook.save(path)
            workbook.close()

            check = load_workbook(path, data_only=False)
            self.assertEqual(
                check.sheetnames,
                ["Dashboard", "Product Catalogue", "Inventory Tracker", "Instructions"],
            )
            self.assertTrue(check["Dashboard"]["A5"].value.startswith("="))
            self.assertTrue(check["Inventory Tracker"]["F5"].value.startswith("="))
            self.assertEqual(len(check["Dashboard"]._charts), 1)
            self.assertGreaterEqual(
                len(check["Product Catalogue"].data_validations.dataValidation), 2
            )
            self.assertEqual(check["Product Catalogue"].freeze_panes, "A5")
            self.assertEqual(check["Dashboard"].print_area, ["'Dashboard'!$A$1:$H$33"])
            self.assertEqual(check["Dashboard"].page_setup.orientation, "landscape")
            self.assertEqual(check["Dashboard"].page_setup.fitToWidth, 1)
            self.assertEqual(check["Dashboard"].page_setup.fitToHeight, 1)
            self.assertEqual(check["Dashboard"]._charts[0].anchor._from.row, 16)
            for sheet_name in ("Product Catalogue", "Inventory Tracker"):
                sheet = check[sheet_name]
                self.assertEqual(sheet.page_setup.orientation, "landscape")
                self.assertEqual(sheet.page_setup.fitToWidth, 1)
                self.assertEqual(sheet.page_setup.fitToHeight, 0)
                self.assertEqual(sheet.print_title_rows, "$1:$4")
            self.assertEqual(check["Instructions"].print_area, ["'Instructions'!$A$1:$B$11"])
            self.assertEqual(check["Instructions"].page_setup.fitToHeight, 1)
            check.close()


if __name__ == "__main__":
    unittest.main(verbosity=2)

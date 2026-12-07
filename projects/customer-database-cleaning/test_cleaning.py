import sys
import unittest
from pathlib import Path

import pandas as pd

PROJECT_DIR = Path(__file__).resolve().parent
ROOT_DIR = PROJECT_DIR.parent.parent
sys.path.insert(0, str(PROJECT_DIR))
sys.path.insert(0, str(ROOT_DIR / "template"))

from generate import parse_date, is_ambiguous_numeric_date, clean_customer_data


class CustomerDateParsingTests(unittest.TestCase):
    def test_iso_date_is_parsed(self):
        self.assertEqual(str(parse_date("2026-12-05").date()), "2026-12-05")

    def test_unambiguous_day_first_date_is_parsed(self):
        self.assertEqual(str(parse_date("25/01/2026").date()), "2026-01-25")

    def test_unambiguous_month_first_date_is_parsed(self):
        self.assertEqual(str(parse_date("01/25/2026").date()), "2026-01-25")

    def test_ambiguous_slash_date_is_flagged_not_guessed(self):
        self.assertTrue(is_ambiguous_numeric_date("05/01/2026"))
        self.assertTrue(pd.isna(parse_date("05/01/2026")))

    def test_explicit_day_first_convention_is_supported(self):
        self.assertEqual(str(parse_date("05/01/2026", day_first=True).date()), "2026-01-05")

    def test_explicit_month_first_convention_is_supported(self):
        self.assertEqual(str(parse_date("05/01/2026", day_first=False).date()), "2026-05-01")

    def test_ambiguous_date_is_reported_separately_by_cleaner(self):
        data = pd.DataFrame([{
            "Name": "Alex Smith",
            "Email": "alex@example.com",
            "City": "Lahore",
            "Date": "05/01/2026",
            "Phone": "03001234567",
        }])
        cleaned, report, summary = clean_customer_data(data)
        self.assertTrue(pd.isna(cleaned.loc[0, "Date"]))
        self.assertEqual(summary["Ambiguous dates"], 1)
        self.assertEqual(summary["Invalid dates"], 0)
        self.assertIn("Ambiguous Date", report.loc[0, "Issues"])

    def test_distinct_ambiguous_dates_are_not_removed_as_duplicates(self):
        data = pd.DataFrame([
            {"Name": "Alex Smith", "Email": "alex@example.com", "City": "Lahore",
             "Date": "05/01/2026", "Phone": "03001234567"},
            {"Name": "Alex Smith", "Email": "alex@example.com", "City": "Lahore",
             "Date": "06/01/2026", "Phone": "03001234567"},
        ])
        cleaned, _report, summary = clean_customer_data(data)
        self.assertEqual(len(cleaned), 2)
        self.assertEqual(summary["Exact duplicate records removed"], 0)
        self.assertEqual(summary["Ambiguous dates"], 2)

    def test_missing_phone_is_included_in_summary(self):
        data = pd.DataFrame([{
            "Name": "Alex Smith", "Email": "alex@example.com", "City": "Lahore",
            "Date": "2026-01-05", "Phone": ""
        }])
        _cleaned, report, summary = clean_customer_data(data)
        self.assertEqual(summary["Missing phones"], 1)
        self.assertIn("Missing Phone", report.loc[0, "Issues"])

    def test_configured_day_first_convention_resolves_ambiguous_date(self):
        data = pd.DataFrame([{
            "Name": "Alex Smith",
            "Email": "alex@example.com",
            "City": "Lahore",
            "Date": "05/01/2026",
            "Phone": "03001234567",
        }])
        cleaned, report, summary = clean_customer_data(data, day_first=True)
        self.assertEqual(str(cleaned.loc[0, "Date"].date()), "2026-01-05")
        self.assertEqual(summary["Ambiguous dates"], 0)
        self.assertEqual(summary["Invalid dates"], 0)
        self.assertFalse(report["Issues"].str.contains("Ambiguous Date").any())


if __name__ == "__main__":
    unittest.main()

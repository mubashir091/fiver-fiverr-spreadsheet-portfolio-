import sys
import unittest
from pathlib import Path

import pandas as pd

PROJECT_DIR = Path(__file__).resolve().parent
ROOT_DIR = PROJECT_DIR.parent.parent
sys.path.insert(0, str(PROJECT_DIR))
sys.path.insert(0, str(ROOT_DIR / "template"))

from generate import parse_date, is_ambiguous_numeric_date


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


if __name__ == "__main__":
    unittest.main()

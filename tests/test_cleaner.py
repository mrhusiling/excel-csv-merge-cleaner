import tempfile
import unittest
from pathlib import Path

from clean_spreadsheets import clean_directory, parse_usd, title_case, to_iso_date


class TestExcelCleaner(unittest.TestCase):
    def test_title_case_preserves_masked_asterisks(self) -> None:
        self.assertEqual(title_case("  jo** D** "), "Jo** D**")
        self.assertEqual(title_case("ma*** GA****"), "Ma*** Ga****")

    def test_date_and_currency_normalization(self) -> None:
        self.assertEqual(to_iso_date("12/3/26"), "2026-03-12")
        self.assertEqual(to_iso_date("Mar 18, 2026"), "2026-03-18")
        self.assertEqual(parse_usd("USD 1,450.00"), 1450.0)

    def test_clean_directory_sample_data(self) -> None:
        sample_dir = Path(__file__).resolve().parent.parent / "sample_data"
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "cleaned_master.csv"
            summary = clean_directory(sample_dir, out)
            self.assertEqual(summary["clean_rows"], 5)
            self.assertEqual(summary["corrupt_dropped"], 2)
            self.assertEqual(summary["dupes_removed"], 1)
            self.assertTrue(out.exists())
            self.assertTrue(out.with_suffix(".xlsx").exists())


if __name__ == "__main__":
    unittest.main()

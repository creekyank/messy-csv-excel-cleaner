import csv
import tempfile
import unittest
from pathlib import Path

from cleaner import clean_dataset, normalize_currency, normalize_date


class TestMessyCsvExcelCleaner(unittest.TestCase):
    def test_date_normalization(self):
        self.assertEqual(normalize_date("2026/5/1")[0], "2026-05-01")
        self.assertEqual(normalize_date("May 3, 2026")[0], "2026-05-03")
        self.assertEqual(normalize_date("2026年05月04日")[0], "2026-05-04")

    def test_currency_normalization(self):
        self.assertEqual(normalize_currency("$1,250.50")[:2], ("1250.50", "USD"))
        self.assertEqual(normalize_currency("HK$ 3200")[:2], ("3200.00", "HKD"))
        self.assertEqual(normalize_currency("€450.00")[:2], ("450.00", "EUR"))
        self.assertEqual(normalize_currency("89.90 USD")[:2], ("89.90", "USD"))

    def test_end_to_end_sample_dataset(self):
        sample = Path(__file__).resolve().parent / "sample_data" / "messy_orders.csv"
        with tempfile.TemporaryDirectory() as td:
            out_dir = Path(td)
            stats = clean_dataset(sample, out_dir, dedup_keys=["order_id"])
            self.assertEqual(stats.total_rows_raw, 8)
            self.assertEqual(stats.empty_rows_dropped, 1)
            self.assertEqual(stats.duplicate_rows_removed, 2)
            self.assertEqual(stats.clean_rows_output, 5)
            self.assertEqual(stats.invalid_emails, 1)
            self.assertGreaterEqual(stats.dates_normalized, 4)
            self.assertGreaterEqual(stats.currencies_normalized, 5)

            cleaned_csv = out_dir / "cleaned.csv"
            dup_csv = out_dir / "duplicates_removed.csv"
            report_html = out_dir / "audit_report.html"
            self.assertTrue(cleaned_csv.exists())
            self.assertTrue(dup_csv.exists())
            self.assertTrue(report_html.exists())

            with cleaned_csv.open("r", encoding="utf-8-sig") as f:
                rows = list(csv.DictReader(f))
            self.assertEqual(len(rows), 5)
            self.assertEqual(rows[0]["order_date"], "2026-05-01")
            self.assertEqual(rows[0]["amount"], "1250.50")
            self.assertEqual(rows[0]["amount_currency"], "USD")
            self.assertEqual(rows[0]["email"], "alice.j@example.com")
            self.assertIn("Data Cleaning &amp; Quality Audit Report", report_html.read_text(encoding="utf-8"))


if __name__ == "__main__":
    unittest.main()

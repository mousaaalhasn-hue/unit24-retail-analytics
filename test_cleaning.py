import json
import sqlite3
import tempfile
import unittest
from pathlib import Path

import pandas as pd

from src.retail_analysis import clean_data, load_sqlite, load_workbook, run_analytics


class CleaningTests(unittest.TestCase):
    def setUp(self):
        self.frame = pd.DataFrame({
            "Invoice": ["1001", "1002", "C1003", "1004", "1004", "1005"],
            "StockCode": ["A", "B", "A", "C", "C", "D"],
            "Description": ["Item A", "Item B", "Item A", "Item C", "Item C", "Item D"],
            "Quantity": [2, 1, -1, 1, 1, -2],
            "InvoiceDate": ["2011-01-01", "2011-01-02", "2011-01-03", "bad-date", "bad-date", "2011-01-04"],
            "Price": [10, 5, 10, 2, 2, 3],
            "Customer ID": [1, 2, 1, 3, 3, 4],
            "Country": ["UK", "France", "UK", "UK", "UK", "France"],
        })

    def test_sales_exclude_cancel_and_invalid_date(self):
        sales, cancellations, audit = clean_data(self.frame)
        self.assertEqual(len(sales), 2)
        self.assertEqual(len(cancellations), 1)
        self.assertTrue((sales["Quantity"] > 0).all())
        self.assertEqual(audit["negative_quantity_return_or_adjustment_lines"], 1)

    def test_duplicate_audit(self):
        _, _, audit = clean_data(self.frame)
        self.assertEqual(audit["exact_duplicates_removed"], 1)

    def test_invalid_numeric_is_excluded(self):
        f = self.frame.copy()
        f["Price"] = f["Price"].astype(object)
        f.loc[0, "Price"] = "not-a-price"
        sales, _, _ = clean_data(f)
        self.assertFalse((sales["Price"].astype(str) == "not-a-price").any())

    def test_missing_file_fails_clearly(self):
        with self.assertRaises(FileNotFoundError):
            load_workbook(Path("this_file_does_not_exist.xlsx"))

    def test_unsupported_extension_fails_clearly(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "data.csv"
            path.write_text("x")
            with self.assertRaises(ValueError):
                load_workbook(path)

    def test_revenue_is_quantity_times_price(self):
        sales, _, _ = clean_data(self.frame)
        self.assertAlmostEqual(float(sales["Revenue"].sum()), 25.0)

    def test_sqlite_load_and_group_query(self):
        sales, _, _ = clean_data(self.frame)
        with tempfile.TemporaryDirectory() as tmp:
            db = Path(tmp) / "retail.sqlite"
            load_sqlite(sales, db)

            con = sqlite3.connect(db)
            try:
                count = con.execute(
                    "SELECT COUNT(*) FROM sales"
                ).fetchone()[0]

                revenue = con.execute(
                    "SELECT SUM(Revenue) FROM sales"
                ).fetchone()[0]
            finally:
                con.close()

            self.assertEqual(count, 2)
            self.assertAlmostEqual(revenue, 25.0)

    def test_rfm_handles_single_identified_customer(self):
        one = pd.DataFrame({
            "Invoice": ["7001"], "StockCode": ["A"], "Description": ["Item A"],
            "Quantity": [1], "InvoiceDate": ["2011-01-01"], "Price": [10],
            "Customer ID": [1], "Country": ["United Kingdom"]
        })
        sales, cancellations, _ = clean_data(one)
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "outputs"
            db = Path(tmp) / "retail.sqlite"
            load_sqlite(sales, db)
            run_analytics(sales, cancellations, db, out)
            rfm = pd.read_csv(out / "rfm.csv")
            self.assertEqual(len(rfm), 1)
            self.assertEqual(int(rfm.loc[0, "R"]), 3)
            self.assertEqual(int(rfm.loc[0, "F"]), 3)
            self.assertEqual(int(rfm.loc[0, "M"]), 3)

    def test_full_analytics_writes_machine_readable_outputs(self):
        sales, cancellations, _ = clean_data(self.frame)
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "outputs"
            db = Path(tmp) / "retail.sqlite"
            load_sqlite(sales, db)
            result = run_analytics(sales, cancellations, db, out)
            self.assertEqual(result["summary"]["sales_rows"], 2)
            self.assertTrue((out / "summary.json").exists())
            self.assertTrue((out / "hypothesis_test.json").exists())
            summary = json.loads((out / "summary.json").read_text())
            self.assertEqual(summary["unique_invoices"], 2)


if __name__ == "__main__":
    unittest.main(verbosity=2)

"""Automated unit tests verifying data cleaning, deduplication, and report generation."""

from pathlib import Path
import tempfile
import unittest

import openpyxl
import pandas as pd

from generate_sample_data import create_dirty_sales_dataset
from automate_pipeline import preprocess_sales_data, run_pipeline


class TestAutomationPipeline(unittest.TestCase):
    def test_preprocessing_cleans_duplicates_missing_and_formats(self) -> None:
        raw = pd.DataFrame(
            [
                {
                    "order_id": "ORD-1",
                    "order_date": "15/01/2026",
                    "customer_name": "  alice smith ",
                    "region": "north",
                    "category": " ELEC ",
                    "product": "Laptop",
                    "quantity": "2",
                    "unit_price": "$1,000.00",
                    "total_amount": "9999",
                    "payment_method": "cc",
                    "status": "DONE",
                },
                {
                    "order_id": "ORD-1",
                    "order_date": "2026-01-15",
                    "customer_name": "N/A",
                    "region": "",
                    "category": "Electronics",
                    "product": "Laptop",
                    "quantity": "2",
                    "unit_price": "1000",
                    "total_amount": "2000",
                    "payment_method": "Credit Card",
                    "status": "Completed",
                },
                {
                    "order_id": "ORD-2",
                    "order_date": "Jan 20, 2026",
                    "customer_name": "",
                    "region": "S",
                    "category": "null",
                    "product": "Laptop",
                    "quantity": "-3",
                    "unit_price": "N/A",
                    "total_amount": "",
                    "payment_method": "upi",
                    "status": "pending",
                },
                {
                    "order_id": "ORD-3",
                    "order_date": "invalid_date",
                    "customer_name": "Bob",
                    "region": "East",
                    "category": "Furniture",
                    "product": "Chair",
                    "quantity": "1",
                    "unit_price": "200",
                    "total_amount": "200",
                    "payment_method": "cash",
                    "status": "Completed",
                },
            ]
        )

        clean, audit = preprocess_sales_data(raw)

        self.assertEqual(audit.id_duplicates_removed, 1)
        self.assertEqual(audit.invalid_dates_dropped, 1)
        self.assertEqual(audit.invalid_quantities_fixed, 1)
        self.assertEqual(audit.clean_missing_cells, 0)
        self.assertEqual(len(clean), 2)
        self.assertEqual(clean.loc[0, "region"], "North")
        self.assertEqual(clean.loc[0, "category"], "Electronics")
        self.assertEqual(clean.loc[0, "total_amount"], 2000.0)
        self.assertEqual(clean.loc[1, "customer_name"], "Guest Customer")
        self.assertEqual(clean.loc[1, "category"], "Electronics")
        self.assertEqual(clean.loc[1, "unit_price"], 1000.0)
        self.assertEqual(clean.loc[1, "quantity"], 2)

    def test_end_to_end_outputs_created(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            raw_csv = tmp_path / "raw.csv"
            out_dir = tmp_path / "out"

            create_dirty_sales_dataset(raw_csv, seed=7)
            run_pipeline(raw_csv, out_dir)

            self.assertTrue((out_dir / "cleaned_sales_data.csv").exists())
            self.assertTrue((out_dir / "executive_summary.md").exists())
            excel_file = out_dir / "automated_sales_report.xlsx"
            self.assertTrue(excel_file.exists())

            wb = openpyxl.load_workbook(excel_file)
            self.assertEqual(
                wb.sheetnames,
                ["Executive Summary", "KPI Breakdown", "Cleaned Data", "Data Quality Audit"],
            )
            self.assertEqual(len(list((out_dir / "charts").glob("*.png"))), 4)

    def test_missing_input_raises_clear_error(self) -> None:
        from automate_pipeline import load_dataset
        with self.assertRaises(FileNotFoundError):
            load_dataset(Path("nonexistent_file.csv"))


if __name__ == "__main__":
    unittest.main()

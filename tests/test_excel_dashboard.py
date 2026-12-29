"""Automated tests for Healthcare Excel Dashboard data hygiene, PivotTables, Slicers, and preview."""

import json
import os
import unittest
import zipfile

import pandas as pd

ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RAW_CSV = os.path.join(ROOT_DIR, "data", "raw", "healthcare_dataset.csv")
CLEAN_CSV = os.path.join(ROOT_DIR, "data", "processed", "cleaned_healthcare_patients.csv")
XLSX_PATH = os.path.join(ROOT_DIR, "Healthcare_Patient_Blood_Group_Dashboard.xlsx")
PREVIEW_PNG = os.path.join(ROOT_DIR, "assets", "excel_dashboard_preview.png")


class TestExcelHealthcareDashboard(unittest.TestCase):
    def test_cleaned_healthcare_data_and_eda_summary(self):
        self.assertTrue(os.path.isfile(RAW_CSV))
        self.assertTrue(os.path.isfile(CLEAN_CSV))

        raw_df = pd.read_csv(RAW_CSV)
        clean_df = pd.read_csv(CLEAN_CSV)

        self.assertEqual(len(raw_df), 55500)
        self.assertEqual(len(clean_df), 54966)
        self.assertGreaterEqual((clean_df["Billing Amount"] >= 0).all(), True)
        self.assertGreaterEqual((clean_df["Stay_Days"] >= 1).all(), True)
        self.assertEqual(clean_df["Blood Type"].nunique(), 8)
        self.assertEqual(clean_df["Department"].nunique(), 6)

        with open(os.path.join(ROOT_DIR, "data", "processed", "eda_summary.json"), encoding="utf-8") as fh:
            summary = json.load(fh)
        self.assertEqual(summary["cleaned_rows"], 54966)
        self.assertAlmostEqual(summary["avg_age"], 51.54, places=2)
        self.assertAlmostEqual(summary["avg_stay_days"], 15.5, places=2)

    def test_excel_workbook_contains_pivots_charts_and_slicers(self):
        self.assertTrue(os.path.isfile(XLSX_PATH))
        self.assertTrue(os.path.isfile(PREVIEW_PNG))
        self.assertGreater(os.path.getsize(PREVIEW_PNG), 50000)

        with zipfile.ZipFile(XLSX_PATH, "r") as zf:
            names = zf.namelist()
            self.assertIn("xl/workbook.xml", names)
            pivots = [n for n in names if n.startswith("xl/pivotTables/pivotTable")]
            charts = [n for n in names if n.startswith("xl/charts/chart")]
            slicers = [n for n in names if n.startswith("xl/slicers/slicer")]
            slicer_caches = [n for n in names if n.startswith("xl/slicerCaches/slicerCache")]
            self.assertEqual(len(pivots), 7)
            self.assertEqual(len(charts), 6)
            self.assertEqual(len(slicers), 1)
            self.assertEqual(len(slicer_caches), 3)


if __name__ == "__main__":
    unittest.main()

import csv
import subprocess
import sqlite3
import sys
import unittest
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

BASE = Path(__file__).resolve().parent
CSV_PATH = BASE / "sales_data.csv"
WORKBOOK_PATH = BASE / "Sales_Performance_Analysis_Dashboard.xlsx"

REQUIRED_COLUMNS = {
    "Order_Date", "Order_ID", "Region", "State", "Sales_Channel",
    "Category", "Product", "Units_Sold", "Unit_Price", "Unit_Cost",
    "Payment_Mode",
}


class SalesDatasetTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        with CSV_PATH.open(newline="", encoding="utf-8") as handle:
            reader = csv.DictReader(handle)
            cls.columns = set(reader.fieldnames or [])
            cls.rows = list(reader)

    def test_required_columns_exist(self):
        self.assertTrue(REQUIRED_COLUMNS.issubset(self.columns))

    def test_dataset_has_expected_record_count(self):
        self.assertEqual(len(self.rows), 144)

    def test_order_ids_are_unique(self):
        ids = [row["Order_ID"] for row in self.rows]
        self.assertEqual(len(ids), len(set(ids)))

    def test_dates_and_numeric_values_are_valid(self):
        for row in self.rows:
            datetime.strptime(row["Order_Date"], "%Y-%m-%d")
            self.assertGreater(int(row["Units_Sold"]), 0)
            self.assertGreater(float(row["Unit_Price"]), 0)
            self.assertGreater(float(row["Unit_Cost"]), 0)

    def test_cost_does_not_exceed_price_in_sample(self):
        for row in self.rows:
            self.assertLessEqual(float(row["Unit_Cost"]), float(row["Unit_Price"]))

    def test_categories_and_regions_are_consistent(self):
        self.assertEqual(
            {row["Category"] for row in self.rows},
            {"Electronics", "Furniture", "Office Supplies", "Accessories"},
        )
        self.assertEqual(
            {row["Region"] for row in self.rows},
            {"North", "South", "East", "West"},
        )

    def test_sample_dates_are_in_2025(self):
        for row in self.rows:
            self.assertEqual(datetime.strptime(row["Order_Date"], "%Y-%m-%d").year, 2025)


class DashboardWorkbookTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        subprocess.run(
            [sys.executable, str(BASE / "generate_dashboard.py")],
            cwd=BASE,
            check=True,
            capture_output=True,
            text=True,
        )
        cls.workbook = load_workbook(WORKBOOK_PATH, data_only=False)

    def test_workbook_is_generated(self):
        self.assertTrue(WORKBOOK_PATH.exists())
        self.assertGreater(WORKBOOK_PATH.stat().st_size, 10_000)

    def test_expected_sheets_exist(self):
        self.assertEqual(
            set(self.workbook.sheetnames),
            {"Dashboard", "Sales Data", "Analysis"},
        )

    def test_sales_data_table_and_formulas_exist(self):
        sheet = self.workbook["Sales Data"]
        self.assertEqual(sheet.max_row, 145)
        self.assertIn("SalesTable", sheet.tables)
        self.assertTrue(str(sheet["K2"].value).startswith("="))
        self.assertTrue(str(sheet["M2"].value).startswith("="))
        self.assertTrue(str(sheet["N2"].value).startswith("="))

    def test_dashboard_has_kpis_and_charts(self):
        sheet = self.workbook["Dashboard"]
        self.assertIn("SALES PERFORMANCE DASHBOARD", sheet["A1"].value)
        self.assertGreaterEqual(len(sheet._charts), 3)
        self.assertTrue(str(sheet["A5"].value).startswith("="))

    def test_analysis_contains_month_region_and_category_summaries(self):
        sheet = self.workbook["Analysis"]
        self.assertEqual(sheet["A2"].value, '=TEXT(DATE(2025,1,1),"mmm")')
        self.assertEqual(sheet["F2"].value, "North")
        self.assertEqual(sheet["J2"].value, "Electronics")



class SqlAnalysisTests(unittest.TestCase):
    def test_sql_script_executes_against_source_dataset(self):
        connection = sqlite3.connect(":memory:")
        try:
            connection.execute("""
                CREATE TABLE sales_data (
                    Order_Date TEXT, Order_ID TEXT, Region TEXT, State TEXT,
                    Sales_Channel TEXT, Category TEXT, Product TEXT,
                    Units_Sold INTEGER, Unit_Price REAL, Unit_Cost REAL,
                    Payment_Mode TEXT
                )
            """)
            with CSV_PATH.open(newline="", encoding="utf-8") as handle:
                reader = csv.DictReader(handle)
                connection.executemany(
                    """
                    INSERT INTO sales_data VALUES (
                        :Order_Date, :Order_ID, :Region, :State, :Sales_Channel,
                        :Category, :Product, :Units_Sold, :Unit_Price,
                        :Unit_Cost, :Payment_Mode
                    )
                    """,
                    list(reader),
                )
            script = (BASE / "sql" / "sales_analysis.sql").read_text(encoding="utf-8")
            connection.executescript(script)
            result = connection.execute("""
                SELECT COUNT(*), SUM(Units_Sold),
                       SUM(Units_Sold * Unit_Price),
                       SUM(Units_Sold * (Unit_Price - Unit_Cost))
                FROM sales_data
            """).fetchone()
            self.assertEqual(result[0], 144)
            self.assertEqual(result[1], 1224)
            self.assertAlmostEqual(result[2], 2906826.0, places=2)
            self.assertAlmostEqual(result[3], 1245783.0, places=2)
        finally:
            connection.close()


if __name__ == "__main__":
    unittest.main(verbosity=2)

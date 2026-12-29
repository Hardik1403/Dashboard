"""End-to-end tests for universal_dashboard.py across completely different Excel & CSV domains."""

from __future__ import annotations

import random
import sys
import tempfile
import unittest
from datetime import date, timedelta
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd
import xlwings as xw

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import make_dashboard as base
import universal_dashboard as ud

EXCEL_ERRORS = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!"}


def _make_sales_workbook(path: Path, n: int = 120) -> pd.DataFrame:
    """Sales workbook WITH a leading title banner row (header starts on row 3!)."""
    rng = random.Random(7)
    regions = ["North", "South", "East", "West"]
    cats = ["Laptops", "Phones", "Accessories", "Tablets", "Monitors"]
    channels = ["Online", "Retail", "Partner"]
    segments = ["Consumer", "Corporate", "SMB"]
    start_dt = date(2026, 1, 1)

    records = []
    for i in range(n):
        dt = start_dt + timedelta(days=rng.randint(0, 179))
        cat = rng.choice(cats)
        units = rng.randint(1, 8)
        price = {"Laptops": 950, "Phones": 680, "Accessories": 45, "Tablets": 420, "Monitors": 310}[cat]
        rev = units * price
        profit = round(rev * rng.uniform(0.12, 0.34), 2)
        records.append({
            "Order_ID": f"ORD-{1000+i}",
            "Order Date": dt,
            "Region": rng.choice(regions),
            "Category": cat,
            "Channel": rng.choice(channels),
            "Segment": rng.choice(segments),
            "Units": units,
            "Revenue": rev,
            "Profit": profit,
        })
    # Add 4 exact duplicates
    records.extend(records[:4])
    df = pd.DataFrame(records)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Q1_Q2_Sales"
    ws["A1"] = "ACME Global Retail — First Half Sales Report"
    ws.append([])  # blank row 2
    ws.append(list(df.columns))  # header row 3!
    for r in df.itertuples(index=False, name=None):
        ws.append(list(r))
    wb.save(path)
    wb.close()
    return df


def _make_grades_csv(path: Path, n: int = 80) -> pd.DataFrame:
    rng = random.Random(99)
    subjects = ["Math", "Physics", "History", "English", "Biology"]
    terms = ["Spring", "Fall"]
    campuses = ["Main", "North", "West"]
    rows = [
        {
            "Student_ID": f"S{i:04d}",
            "Subject": rng.choice(subjects),
            "Term": rng.choice(terms),
            "Campus": rng.choice(campuses),
            "Score": round(rng.uniform(52, 99), 1),
            "Attendance_Pct": round(rng.uniform(0.65, 1.0), 2),
            "Passed": 1 if rng.random() < 0.85 else 0,
        }
        for i in range(n)
    ]
    df = pd.DataFrame(rows)
    df.to_csv(path, index=False)
    return df


def _scan_errors(xw_wb: Any, sheets: list[str]) -> list[tuple[str, str, Any]]:
    errs: list[tuple[str, str, Any]] = []
    for sname in sheets:
        ws = xw_wb.sheets[sname]
        vals = ws.used_range.value
        if vals is None:
            continue
        if not isinstance(vals, list):
            vals = [[vals]]
        elif vals and not isinstance(vals[0], list):
            vals = [vals]
        for r_i, row in enumerate(vals, start=ws.used_range.row):
            for c_i, v in enumerate(row, start=ws.used_range.column):
                if isinstance(v, str) and v.strip() in EXCEL_ERRORS:
                    errs.append((sname, f"R{r_i}C{c_i}", v))
    return errs


class TestUniversalDashboard(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.excel_ok = base.is_excel_available()

    def test_sales_workbook_with_leading_title_row_and_slicers(self) -> None:
        if not self.excel_ok:
            self.skipTest("Excel required for slicer test.")

        with tempfile.TemporaryDirectory() as td:
            inp = Path(td) / "global_sales.xlsx"
            out1 = Path(td) / "sales_out1.xlsx"
            out2 = Path(td) / "sales_out2.xlsx"
            df = _make_sales_workbook(inp)

            # Should auto-detect header row 3 (skipping title banner on row 1!)
            profile = ud.profile_sheet(inp)
            self.assertEqual(profile.header_row, 3)
            self.assertEqual(profile.sheet_name, "Q1_Q2_Sales")
            self.assertIn("Order Date", profile.dates)
            self.assertIn("Revenue", profile.measures)
            self.assertIn("Order_ID", profile.ignored)
            self.assertFalse(profile.is_hr_attrition)

            plan = ud.default_plan(profile, title="Global Sales H1 2026", filter_mode="slicers", theme_name="Emerald Slate")
            eng1 = ud.generate_universal_dashboard(inp, out1, profile, plan)
            self.assertEqual(eng1, "xlwings (slicers)")

            # Re-run on already-generated workbook (idempotency!)
            eng2 = ud.generate_universal_dashboard(out1, out2, profile, plan)
            self.assertEqual(eng2, "xlwings (slicers)")

            app = xw.App(visible=False, add_book=False)
            app.display_alerts = False
            try:
                wb = app.books.open(str(out2.resolve()))
                try:
                    self.assertEqual(wb.sheets[0].name, "Dashboard")
                    self.assertEqual(wb.sheets["Dashboard"].range("B2").value, "Global Sales H1 2026")
                    self.assertGreaterEqual(wb.api.SlicerCaches.Count, 3)
                    app.calculate()
                    self.assertEqual(_scan_errors(wb, ["Dashboard", "Dash_Calc", "Dash_Data"]), [])
                    calc = wb.sheets["Dash_Calc"]
                    self.assertEqual(int(calc.range("B8").value), len(df))

                    # Click a real slicer (Region = "North") and verify formulas update to exact pandas sum!
                    for idx in range(1, wb.api.SlicerCaches.Count + 1):
                        sc = wb.api.SlicerCaches(idx)
                        if "region" in str(sc.Name).lower():
                            for i in range(1, sc.SlicerItems.Count + 1):
                                if str(sc.SlicerItems(i).Name) == "North":
                                    sc.SlicerItems(i).Selected = True
                                    break
                            for i in range(1, sc.SlicerItems.Count + 1):
                                if str(sc.SlicerItems(i).Name) != "North":
                                    sc.SlicerItems(i).Selected = False
                    app.calculate()
                    self.assertEqual(_scan_errors(wb, ["Dashboard", "Dash_Calc", "Dash_Data"]), [])
                    north_df = df[df["Region"] == "North"]
                    self.assertEqual(int(calc.range("B8").value), len(north_df))
                finally:
                    wb.close()
            finally:
                app.quit()

    def test_csv_grades_portable_dropdowns(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            inp = Path(td) / "exam_scores.csv"
            out = Path(td) / "exam_scores_dash.xlsx"
            df = _make_grades_csv(inp)

            profile = ud.profile_sheet(inp)
            self.assertIn("Subject", profile.categories)
            self.assertIn("Score", profile.measures)
            self.assertIn("Passed", profile.flags)

            plan = ud.default_plan(profile, title="Fall Exam Results", filter_mode="dropdowns", theme_name="Sunset Coral")
            eng = ud.generate_universal_dashboard(inp, out, profile, plan)
            self.assertEqual(eng, "openpyxl (dropdowns)")
            self.assertTrue(out.exists())

            wb = openpyxl.load_workbook(out, read_only=True)
            try:
                self.assertEqual(wb.sheetnames, ["Dashboard", "Dash_Calc", "Dash_Data", "Data"])
                self.assertEqual(wb["Dashboard"]["B2"].value, "Fall Exam Results")
            finally:
                wb.close()

            if self.excel_ok:
                app = xw.App(visible=False, add_book=False)
                app.display_alerts = False
                try:
                    wbx = app.books.open(str(out.resolve()))
                    try:
                        app.calculate()
                        self.assertEqual(_scan_errors(wbx, ["Dashboard", "Dash_Calc", "Dash_Data"]), [])
                        self.assertEqual(int(wbx.sheets["Dash_Calc"].range("B8").value), len(df))
                    finally:
                        wbx.close()
                finally:
                    app.quit()


if __name__ == "__main__":
    unittest.main(verbosity=2)

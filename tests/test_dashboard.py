"""Automated end-to-end tests for the HR Attrition Excel Dashboard automation."""

from __future__ import annotations

import hashlib
import shutil
import tempfile
import threading
import time
import unittest
import zipfile
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd
from openpyxl.chart import BarChart, Reference
from openpyxl.drawing.image import Image as XLImage
from PIL import Image as PILImage

import sys

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import make_dashboard as md

EXCEL_ERRORS = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!"}


def _sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _create_synthetic_workbook(
    path: Path,
    include_leavers_sheet: bool = False,
    use_header_variants: bool = False,
    missing_col: str | None = None,
    add_original_chart: bool = False,
    add_original_image: bool = False,
) -> pd.DataFrame:
    """Create a rich, realistic synthetic HR dataset workbook with repeats & all 4 leaver types."""
    rows: list[dict[str, Any]] = [
        # Underused leavers (proj=2, eval<=0.60)
        {"satisfaction_level": 0.38, "last_evaluation": 0.53, "number_project": 2, "average_montly_hours": 157, "time_spend_company": 3, "Work_accident": 0, "left": 1, "promotion_last_5years": 0, "sales": "sales", "salary": "low"},
        {"satisfaction_level": 0.41, "last_evaluation": 0.50, "number_project": 2, "average_montly_hours": 140, "time_spend_company": 3, "Work_accident": 0, "left": 1, "promotion_last_5years": 0, "sales": "sales", "salary": "low"},
        # Exact duplicate of row 1
        {"satisfaction_level": 0.38, "last_evaluation": 0.53, "number_project": 2, "average_montly_hours": 157, "time_spend_company": 3, "Work_accident": 0, "left": 1, "promotion_last_5years": 0, "sales": "sales", "salary": "low"},
        {"satisfaction_level": 0.44, "last_evaluation": 0.58, "number_project": 2, "average_montly_hours": 128, "time_spend_company": 3, "Work_accident": 0, "left": 1, "promotion_last_5years": 0, "sales": "hr", "salary": "medium"},
        # Burned out leavers (proj>=6, sat<=0.20)
        {"satisfaction_level": 0.11, "last_evaluation": 0.88, "number_project": 7, "average_montly_hours": 272, "time_spend_company": 4, "Work_accident": 0, "left": 1, "promotion_last_5years": 0, "sales": "technical", "salary": "medium"},
        {"satisfaction_level": 0.09, "last_evaluation": 0.92, "number_project": 6, "average_montly_hours": 295, "time_spend_company": 5, "Work_accident": 0, "left": 1, "promotion_last_5years": 0, "sales": "technical", "salary": "low"},
        # Exact duplicate of burned out row
        {"satisfaction_level": 0.11, "last_evaluation": 0.88, "number_project": 7, "average_montly_hours": 272, "time_spend_company": 4, "Work_accident": 0, "left": 1, "promotion_last_5years": 0, "sales": "technical", "salary": "medium"},
        # Satisfied high performer leavers (sat>=0.70, eval>=0.80)
        {"satisfaction_level": 0.80, "last_evaluation": 0.86, "number_project": 5, "average_montly_hours": 262, "time_spend_company": 6, "Work_accident": 0, "left": 1, "promotion_last_5years": 0, "sales": "sales", "salary": "medium"},
        {"satisfaction_level": 0.72, "last_evaluation": 0.99, "number_project": 4, "average_montly_hours": 240, "time_spend_company": 5, "Work_accident": 0, "left": 1, "promotion_last_5years": 0, "sales": "accounting", "salary": "low"},
        # Other leaver
        {"satisfaction_level": 0.55, "last_evaluation": 0.65, "number_project": 3, "average_montly_hours": 180, "time_spend_company": 4, "Work_accident": 1, "left": 1, "promotion_last_5years": 1, "sales": "support", "salary": "high"},
        {"satisfaction_level": 0.30, "last_evaluation": 0.75, "number_project": 4, "average_montly_hours": 210, "time_spend_company": 5, "Work_accident": 0, "left": 1, "promotion_last_5years": 0, "sales": "hr", "salary": "low"},
        # Stayers across departments, salaries, projects, years, promotions
        {"satisfaction_level": 0.75, "last_evaluation": 0.82, "number_project": 3, "average_montly_hours": 175, "time_spend_company": 2, "Work_accident": 0, "left": 0, "promotion_last_5years": 0, "sales": "sales", "salary": "medium"},
        {"satisfaction_level": 0.68, "last_evaluation": 0.71, "number_project": 4, "average_montly_hours": 200, "time_spend_company": 3, "Work_accident": 1, "left": 0, "promotion_last_5years": 1, "sales": "sales", "salary": "high"},
        {"satisfaction_level": 0.82, "last_evaluation": 0.88, "number_project": 4, "average_montly_hours": 215, "time_spend_company": 3, "Work_accident": 0, "left": 0, "promotion_last_5years": 0, "sales": "technical", "salary": "high"},
        {"satisfaction_level": 0.61, "last_evaluation": 0.66, "number_project": 3, "average_montly_hours": 162, "time_spend_company": 2, "Work_accident": 0, "left": 0, "promotion_last_5years": 0, "sales": "support", "salary": "medium"},
        {"satisfaction_level": 0.59, "last_evaluation": 0.55, "number_project": 2, "average_montly_hours": 148, "time_spend_company": 3, "Work_accident": 0, "left": 0, "promotion_last_5years": 0, "sales": "hr", "salary": "low"},
        {"satisfaction_level": 0.18, "last_evaluation": 0.77, "number_project": 6, "average_montly_hours": 255, "time_spend_company": 4, "Work_accident": 0, "left": 0, "promotion_last_5years": 0, "sales": "accounting", "salary": "medium"},
        {"satisfaction_level": 0.90, "last_evaluation": 0.91, "number_project": 5, "average_montly_hours": 225, "time_spend_company": 4, "Work_accident": 1, "left": 0, "promotion_last_5years": 1, "sales": "management", "salary": "high"},
        {"satisfaction_level": 0.77, "last_evaluation": 0.65, "number_project": 3, "average_montly_hours": 190, "time_spend_company": 2, "Work_accident": 0, "left": 0, "promotion_last_5years": 0, "sales": "IT", "salary": "medium"},
        {"satisfaction_level": 0.49, "last_evaluation": 0.62, "number_project": 4, "average_montly_hours": 135, "time_spend_company": 6, "Work_accident": 0, "left": 0, "promotion_last_5years": 0, "sales": "product_mng", "salary": "low"},
        {"satisfaction_level": 0.85, "last_evaluation": 0.70, "number_project": 3, "average_montly_hours": 170, "time_spend_company": 3, "Work_accident": 0, "left": 0, "promotion_last_5years": 0, "sales": "marketing", "salary": "medium"},
        {"satisfaction_level": 0.66, "last_evaluation": 0.74, "number_project": 4, "average_montly_hours": 205, "time_spend_company": 3, "Work_accident": 0, "left": 0, "promotion_last_5years": 0, "sales": "RandD", "salary": "high"},
        # Exact duplicate of a stayer row
        {"satisfaction_level": 0.75, "last_evaluation": 0.82, "number_project": 3, "average_montly_hours": 175, "time_spend_company": 2, "Work_accident": 0, "left": 0, "promotion_last_5years": 0, "sales": "sales", "salary": "medium"},
        {"satisfaction_level": 0.64, "last_evaluation": 0.79, "number_project": 5, "average_montly_hours": 245, "time_spend_company": 7, "Work_accident": 0, "left": 0, "promotion_last_5years": 0, "sales": "technical", "salary": "low"},
    ]

    df = pd.DataFrame(rows)
    if missing_col:
        df = df.drop(columns=[missing_col])

    wb = openpyxl.Workbook()
    if include_leavers_sheet:
        ws_small = wb.active
        ws_small.title = "Leavers Only"
        leaver_df = df[df["left"] == 1] if "left" in df.columns else df.head(5)
        ws_small.append(list(leaver_df.columns))
        for rec in leaver_df.itertuples(index=False):
            ws_small.append(list(rec))
        ws_main = wb.create_sheet("Employee Raw")
    else:
        ws_main = wb.active
        ws_main.title = "Sheet1"

    headers = list(df.columns)
    if use_header_variants:
        rename = {
            "average_montly_hours": "Average Monthly Hours",
            "sales": "Department",
            "Work_accident": "work accident",
            "time_spend_company": "Years At Company",
        }
        headers = [rename.get(h, h.replace("_", " ").title()) for h in headers]

    ws_main.append(headers)
    for rec in df.itertuples(index=False):
        ws_main.append(list(rec))

    if add_original_chart or add_original_image:
        ws_extra = wb.create_sheet("Existing Summary")
        ws_extra.append(["Metric", "Value"])
        ws_extra.append(["Headcount", len(df)])
        ws_extra.append(["Leavers", int(df["left"].sum()) if "left" in df.columns else 0])
        if add_original_chart:
            ch = BarChart()
            ch.title = "Original Chart"
            ch.add_data(Reference(ws_extra, min_col=2, min_row=1, max_row=3), titles_from_data=True)
            ch.set_categories(Reference(ws_extra, min_col=1, min_row=2, max_row=3))
            ws_extra.add_chart(ch, "D2")
        if add_original_image:
            img_path = path.with_suffix(".tmp.png")
            PILImage.new("RGB", (80, 40), color=(27, 73, 101)).save(img_path)
            ws_extra.add_image(XLImage(str(img_path)), "D18")

    wb.save(path)
    wb.close()
    tmp_png = path.with_suffix(".tmp.png")
    if tmp_png.exists():
        tmp_png.unlink()
    return df


def _pandas_metrics(df: pd.DataFrame, dept: str = "All", salary: str = "All", years: Any = "All", drop_repeats: bool = False) -> dict[str, Any]:
    """Independent pandas calculation mirroring dashboard formulas."""
    work = df.copy()
    work = work.rename(columns={"average_montly_hours": "average_monthly_hours", "sales": "department", "Work_accident": "work_accident"})
    work["repeated"] = work.duplicated(keep="first").astype(int)

    def classify(r: pd.Series) -> str:
        if r["number_project"] == 2 and r["last_evaluation"] <= 0.60:
            return "Underused"
        if r["number_project"] >= 6 and r["satisfaction_level"] <= 0.20:
            return "Burned out"
        if r["satisfaction_level"] >= 0.70 and r["last_evaluation"] >= 0.80:
            return "Satisfied high performer"
        return "Other"

    work["leaver_type"] = work.apply(classify, axis=1)

    flt = work.copy()
    if dept != "All":
        flt = flt[flt["department"] == dept]
    if salary != "All":
        flt = flt[flt["salary"] == salary]
    if years != "All":
        flt = flt[flt["time_spend_company"] == years]
    if drop_repeats:
        flt = flt[flt["repeated"] == 0]

    total = len(flt)
    leavers = int(flt["left"].sum()) if total else 0
    lv_df = flt[flt["left"] == 1]
    st_df = flt[flt["left"] == 0]
    return {
        "total": total,
        "leavers": leavers,
        "rate": (leavers / total) if total else 0.0,
        "sat_leavers": float(lv_df["satisfaction_level"].mean()) if len(lv_df) else None,
        "sat_stayers": float(st_df["satisfaction_level"].mean()) if len(st_df) else None,
        "hrs_leavers": float(lv_df["average_monthly_hours"].mean()) if len(lv_df) else None,
        "hrs_stayers": float(st_df["average_monthly_hours"].mean()) if len(st_df) else None,
        "repeated_all": int(work["repeated"].sum()),
        "rate_all": float(work["left"].mean()),
        "rate_no_rep": float(work[work["repeated"] == 0]["left"].mean()),
        "by_project": flt.groupby("number_project")["left"].mean().to_dict() if total else {},
        "by_salary": flt.groupby("salary")["left"].mean().to_dict() if total else {},
        "leavers_by_type": lv_df["leaver_type"].value_counts().to_dict() if len(lv_df) else {},
        "df_filtered": flt,
    }


def _scan_workbook_errors(xw_wb: Any, sheet_names: list[str]) -> list[tuple[str, str, Any]]:
    """Return any Excel formula error cells found across the specified sheets."""
    found: list[tuple[str, str, Any]] = []
    for sname in sheet_names:
        ws = xw_wb.sheets[sname]
        used = ws.used_range
        vals = used.value
        if vals is None:
            continue
        if not isinstance(vals, list):
            vals = [[vals]]
        elif vals and not isinstance(vals[0], list):
            vals = [vals]
        for r_i, row in enumerate(vals, start=used.row):
            for c_i, v in enumerate(row, start=used.column):
                if isinstance(v, str) and v.strip() in EXCEL_ERRORS:
                    found.append((sname, f"R{r_i}C{c_i}", v))
    return found


class TestHRDashboard(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.config = md.load_config(ROOT / "config.yaml")
        cls.dropdown_config = dict(cls.config, filter_mode="dropdowns")
        cls.excel_ok = md.is_excel_available()

    def test_missing_column_stops_with_clear_message(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            inp = Path(td) / "missing_salary.xlsx"
            out = Path(td) / "out.xlsx"
            _create_synthetic_workbook(inp, missing_col="salary")
            with self.assertRaises(md.MissingColumnError) as ctx:
                md.process_workbook(inp, out, self.dropdown_config)
            self.assertIn("salary", str(ctx.exception).lower())
            self.assertFalse(out.exists())

    def test_multi_sheet_and_header_variants_and_immutability(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            inp = Path(td) / "variants.xlsx"
            out = Path(td) / "variants_out.xlsx"
            _create_synthetic_workbook(inp, include_leavers_sheet=True, use_header_variants=True)
            before_hash = _sha256(inp)

            engine = md.process_workbook(inp, out, self.dropdown_config)
            self.assertEqual(engine, "openpyxl")
            self.assertEqual(_sha256(inp), before_hash, "Input file must never be modified!")

            wb = openpyxl.load_workbook(out, read_only=False)
            try:
                self.assertEqual(wb.sheetnames[:3], ["Dashboard", "Dash_Calc", "Dash_Data"])
                self.assertEqual(wb.sheetnames[3:], ["Leavers Only", "Employee Raw"])
                # Should have selected 'Employee Raw' (24 rows), NOT 'Leavers Only' (11 rows)
                data_ws = wb["Dash_Data"]
                data_rows = sum(1 for _ in data_ws.iter_rows(min_row=2, values_only=True))
                self.assertEqual(data_rows, 24)
                dash_ws = wb["Dashboard"]
                self.assertFalse(dash_ws.views.sheetView[0].showGridLines)
            finally:
                wb.close()

    def test_recalculation_filters_and_pandas_reconciliation_in_excel(self) -> None:
        if not self.excel_ok:
            self.skipTest("Microsoft Excel/xlwings not available for recalculation test.")

        import xlwings as xw

        with tempfile.TemporaryDirectory() as td:
            inp = Path(td) / "sample.xlsx"
            out = Path(td) / "sample_out.xlsx"
            df = _create_synthetic_workbook(inp)
            md.process_workbook(inp, out, self.dropdown_config)

            app = xw.App(visible=False, add_book=False)
            app.display_alerts = False
            try:
                wb = app.books.open(str(out.resolve()))
                try:
                    calc = wb.sheets["Dash_Calc"]
                    dash = wb.sheets["Dashboard"]

                    combos = [
                        ("All", "All", "All", "Count every row"),
                        ("All", "All", "All", "Leave out repeats"),
                        ("sales", "All", "All", "Count every row"),
                        ("All", "low", 3, "Count every row"),
                        ("technical", "medium", 4, "Leave out repeats"),
                        ("marketing", "low", 7, "Leave out repeats"),  # empty group!
                    ]
                    for dept, sal, yrs, rep_mode in combos:
                        with self.subTest(dept=dept, sal=sal, yrs=yrs, rep_mode=rep_mode):
                            dash.range("B6").value = dept
                            dash.range("F6").value = sal
                            dash.range("J6").value = yrs
                            dash.range("N6").value = rep_mode
                            app.calculate()

                            errs = _scan_workbook_errors(wb, ["Dashboard", "Dash_Calc", "Dash_Data"])
                            self.assertEqual(errs, [], f"Formula errors found: {errs}")

                            expected = _pandas_metrics(df, dept, sal, yrs, drop_repeats=(rep_mode == "Leave out repeats"))
                            self.assertEqual(int(calc.range("B16").value), expected["total"])
                            self.assertEqual(int(calc.range("B17").value), expected["leavers"])
                            self.assertAlmostEqual(float(calc.range("B19").value), expected["rate"], places=6)

                            if expected["sat_leavers"] is not None:
                                self.assertAlmostEqual(float(calc.range("B20").value), expected["sat_leavers"], places=6)
                            else:
                                self.assertIn(calc.range("B20").value, ("", None))
                            if expected["sat_stayers"] is not None:
                                self.assertAlmostEqual(float(calc.range("B21").value), expected["sat_stayers"], places=6)

                            if expected["hrs_leavers"] is not None:
                                self.assertAlmostEqual(float(calc.range("B22").value), expected["hrs_leavers"], places=6)

                            # Verify subtitle formula text
                            sub_text = str(dash.range("B3").value)
                            if expected["total"] == 0:
                                self.assertIn("No employees match", sub_text)
                            else:
                                self.assertIn(f"{expected['leavers']:,} of {expected['total']:,}", sub_text)

                    # Verify repeated-rows data quality summary on unfiltered data
                    exp_all = _pandas_metrics(df)
                    self.assertEqual(int(calc.range("B28").value), exp_all["repeated_all"])
                    self.assertAlmostEqual(float(calc.range("B30").value), exp_all["rate_all"], places=6)
                    self.assertAlmostEqual(float(calc.range("B31").value), exp_all["rate_no_rep"], places=6)

                    # Verify Department bar chart table is sorted highest-first
                    dash.range("B6").value = "All"
                    dash.range("F6").value = "All"
                    dash.range("J6").value = "All"
                    dash.range("N6").value = "Count every row"
                    app.calculate()
                    # Find sorted dept table ("Rank" header in col I; stored ascending bottom-to-top so Rank #1 renders at TOP)
                    col_i = calc.range("I1:I100").value
                    rank_hdr_row = col_i.index("Rank") + 1
                    rates = calc.range(f"M{rank_hdr_row+1}:M{rank_hdr_row+len(df['sales'].unique())}").value
                    self.assertEqual(rates, sorted(rates), "Departments must be stored ascending so Rank #1 sits at top of bar chart!")
                finally:
                    wb.close()
            finally:
                app.quit()

    def test_idempotency_running_twice(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            inp = Path(td) / "source.xlsx"
            out1 = Path(td) / "run1.xlsx"
            out2 = Path(td) / "run2.xlsx"
            _create_synthetic_workbook(inp)

            eng1 = md.process_workbook(inp, out1, self.dropdown_config)
            eng2 = md.process_workbook(out1, out2, self.dropdown_config)
            self.assertEqual(eng1, "openpyxl")
            # Re-running on our own generated workbook must NOT falsely flag our own charts!
            self.assertEqual(eng2, "openpyxl")

            wb = openpyxl.load_workbook(out2, read_only=True)
            try:
                self.assertEqual(wb.sheetnames, ["Dashboard", "Dash_Calc", "Dash_Data", "Sheet1"])
            finally:
                wb.close()

    def test_protected_objects_detection_and_xlwings_fallback(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            inp = Path(td) / "with_chart_img.xlsx"
            out = Path(td) / "with_chart_img_out.xlsx"
            _create_synthetic_workbook(inp, add_original_chart=True, add_original_image=True)

            insp = md.inspect_workbook_objects(inp, {"Dashboard", "Dash_Calc", "Dash_Data"})
            self.assertTrue(insp.has_protected_objects)
            joined = " ".join(insp.issues).lower()
            self.assertIn("chart", joined)
            self.assertIn("image", joined)

            if not self.excel_ok:
                with self.assertRaises(md.ProtectedWorkbookError):
                    md.process_workbook(inp, out, self.dropdown_config)
            else:
                engine = md.process_workbook(inp, out, self.dropdown_config)
                self.assertEqual(engine, "xlwings")
                # Confirm original chart & image survived in output archive
                with zipfile.ZipFile(out, "r") as zf:
                    names = zf.namelist()
                    self.assertTrue(any(n.startswith("xl/media/") for n in names), "Original image must be preserved!")
                    self.assertGreaterEqual(
                        len([n for n in names if n.startswith("xl/charts/chart")]),
                        8,
                        "Original chart + 7 dashboard charts must all be present!",
                    )

    def test_watch_mode_skips_temp_and_processes_new_file(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            inp_dir = Path(td) / "input"
            out_dir = Path(td) / "output"
            inp_dir.mkdir()
            out_dir.mkdir()

            cfg = dict(self.dropdown_config)
            cfg["watch"] = {"poll_interval_seconds": 0.1, "stable_checks": 2, "max_wait_seconds": 10}
            handler = md._ExcelWatchHandler(cfg, out_dir)
            observer = md.Observer()
            observer.schedule(handler, str(inp_dir), recursive=False)
            observer.start()
            try:
                # 1. Create a temp ~$ file — must be ignored
                temp_file = inp_dir / "~$ignored.xlsx"
                temp_file.write_bytes(b"lockfile")
                time.sleep(0.3)
                self.assertFalse((out_dir / "~$ignored.xlsx").exists())

                # 2. Drop a real workbook
                src_tmp = Path(td) / "dropped.xlsx"
                _create_synthetic_workbook(src_tmp)
                shutil.copy2(src_tmp, inp_dir / "dropped.xlsx")

                # Wait up to 8s for watcher to finish
                deadline = time.monotonic() + 8.0
                while time.monotonic() < deadline and not (out_dir / "dropped.xlsx").exists():
                    time.sleep(0.2)
                self.assertTrue((out_dir / "dropped.xlsx").exists(), "Watch mode should process new .xlsx file!")
            finally:
                observer.stop()
                observer.join()

    def test_slicer_mode_live_filtering_and_idempotency(self) -> None:
        """Verify native Excel slicers update every KPI, chart table, and handle re-runs cleanly."""
        if not self.excel_ok:
            self.skipTest("Microsoft Excel/xlwings required for slicer mode test.")

        import xlwings as xw

        with tempfile.TemporaryDirectory() as td:
            inp = Path(td) / "slicer_src.xlsx"
            out1 = Path(td) / "slicer_run1.xlsx"
            out2 = Path(td) / "slicer_run2.xlsx"
            df = _create_synthetic_workbook(inp)

            # 1. Build with slicers mode (default in config.yaml)
            eng1 = md.process_workbook(inp, out1, self.config)
            self.assertEqual(eng1, "xlwings (slicers)")

            # 2. Re-run directly on the already-slicered workbook (idempotency!)
            eng2 = md.process_workbook(out1, out2, self.config)
            self.assertEqual(eng2, "xlwings (slicers)")

            app = xw.App(visible=False, add_book=False)
            app.display_alerts = False
            try:
                wb = app.books.open(str(out2.resolve()))
                try:
                    self.assertEqual(wb.api.SlicerCaches.Count, 4, "Expected 4 clickable slicers!")
                    calc = wb.sheets["Dash_Calc"]
                    dash = wb.sheets["Dashboard"]

                    def set_slicer(cache_fragment: str, keep_value: str | None) -> None:
                        target_sc = None
                        for idx in range(1, wb.api.SlicerCaches.Count + 1):
                            sc = wb.api.SlicerCaches(idx)
                            if cache_fragment in str(sc.Name).lower():
                                target_sc = sc
                                break
                        self.assertIsNotNone(target_sc, f"Missing slicer cache matching '{cache_fragment}'")
                        if keep_value is None:
                            target_sc.ClearManualFilter()
                            return
                        # Select target item FIRST so Excel never blocks deselecting the last active item
                        for i in range(1, target_sc.SlicerItems.Count + 1):
                            item = target_sc.SlicerItems(i)
                            if str(item.Name) == keep_value:
                                item.Selected = True
                                break
                        for i in range(1, target_sc.SlicerItems.Count + 1):
                            item = target_sc.SlicerItems(i)
                            if str(item.Name) != keep_value:
                                item.Selected = False

                    combos = [
                        ("All", "All", "All", False),
                        ("All", "All", "All", True),
                        ("sales", "All", "All", False),
                        ("All", "low", 3, False),
                        ("technical", "medium", 4, True),
                        ("marketing", "low", 7, True),  # empty group!
                    ]
                    for dept, sal, yrs, drop_rep in combos:
                        with self.subTest(dept=dept, sal=sal, yrs=yrs, drop_rep=drop_rep):
                            set_slicer("department", None if dept == "All" else dept)
                            set_slicer("salary", None if sal == "All" else sal)
                            set_slicer("time_spend", None if yrs == "All" else str(yrs))
                            set_slicer("repeated", "Unique" if drop_rep else None)
                            app.calculate()

                            errs = _scan_workbook_errors(wb, ["Dashboard", "Dash_Calc", "Dash_Data"])
                            self.assertEqual(errs, [], f"Formula errors under slicer filter: {errs}")

                            expected = _pandas_metrics(df, dept, sal, yrs, drop_repeats=drop_rep)
                            self.assertEqual(int(calc.range("B16").value), expected["total"])
                            self.assertEqual(int(calc.range("B17").value), expected["leavers"])
                            self.assertAlmostEqual(float(calc.range("B19").value), expected["rate"], places=6)
                            if expected["sat_leavers"] is not None:
                                self.assertAlmostEqual(float(calc.range("B20").value), expected["sat_leavers"], places=6)
                            else:
                                self.assertIn(calc.range("B20").value, ("", None))
                            sub_text = str(dash.range("B3").value)
                            if expected["total"] == 0:
                                self.assertIn("No employees match", sub_text)
                            else:
                                self.assertIn(f"{expected['leavers']:,} of {expected['total']:,}", sub_text)
                finally:
                    wb.close()
            finally:
                app.quit()

    def test_real_benchmark_file_if_present(self) -> None:
        """Runs exact expected benchmark checks if 'Why are employees leaving*.xlsx' is in input/."""
        input_dir = ROOT / self.config["paths"]["input_dir"]
        matches = list(input_dir.glob("*Why*leaving*.xlsx")) + list(input_dir.glob("*why*leaving*.xlsx"))
        if not matches:
            self.skipTest("Place 'Why are employees leaving.xlsx' in input/ to run real benchmark verification.")
        if not self.excel_ok:
            self.skipTest("Excel required for full benchmark recalculation.")

        import xlwings as xw

        inp = matches[0]
        out = ROOT / self.config["paths"]["output_dir"] / inp.name
        md.process_workbook(inp, out, self.config)

        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        try:
            wb = app.books.open(str(out.resolve()))
            try:
                app.calculate()
                errs = _scan_workbook_errors(wb, ["Dashboard", "Dash_Calc"])
                self.assertEqual(errs, [], f"Errors in real workbook: {errs}")
                calc = wb.sheets["Dash_Calc"]
                self.assertEqual(int(calc.range("B16").value), 14999)
                self.assertEqual(int(calc.range("B17").value), 3571)
                self.assertAlmostEqual(float(calc.range("B19").value), 0.238, places=3)
                self.assertEqual(int(calc.range("B28").value), 3008)
                self.assertAlmostEqual(float(calc.range("B31").value), 0.166, places=3)
                self.assertAlmostEqual(float(calc.range("B20").value), 0.44, places=2)
                self.assertAlmostEqual(float(calc.range("B21").value), 0.67, places=2)

                # Check attrition by projects, salary, and leaver types against exact benchmarks
                col_i = calc.range("I1:I100").value
                p_hdr = col_i.index("Projects") + 1
                proj_actual = {
                    int(calc.range(f"I{r}").value): round(float(calc.range(f"L{r}").value) * 100, 1)
                    for r in range(p_hdr + 1, p_hdr + 7)
                }
                self.assertEqual(proj_actual, {2: 65.6, 3: 1.8, 4: 9.4, 5: 22.2, 6: 55.8, 7: 100.0})

                s_hdr = col_i.index("Salary") + 1
                sal_actual = {
                    str(calc.range(f"I{r}").value).lower(): round(float(calc.range(f"L{r}").value) * 100, 1)
                    for r in range(s_hdr + 1, s_hdr + 4)
                }
                self.assertEqual(sal_actual, {"low": 29.7, "medium": 20.4, "high": 6.6})

                lt_hdr = col_i.index("Leaver Type") + 1
                lt_actual = {
                    str(calc.range(f"I{r}").value): int(calc.range(f"J{r}").value)
                    for r in range(lt_hdr + 1, lt_hdr + 5)
                }
                self.assertEqual(lt_actual, {
                    "Underused": 1531,
                    "Burned out": 856,
                    "Satisfied high performer": 896,
                    "Other": 288,
                })
            finally:
                wb.close()
        finally:
            app.quit()


if __name__ == "__main__":
    unittest.main(verbosity=2)

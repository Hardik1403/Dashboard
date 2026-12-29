#!/usr/bin/env python3
"""Universal Excel Auto-Dashboard engine.

Works on ANY .xlsx, .xlsm, or .csv file of ANY title and domain.
Automatically detects numeric measures, categories, dates, binary flags, and IDs,
then adds interactive native Excel sheets (`Dashboard`, `Dash_Calc`, `Dash_Data`)
with live slicers (or portable dropdowns) while preserving all original sheets.
"""

from __future__ import annotations

import logging
import math
import re
import shutil
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any

import numpy as np
import openpyxl
import pandas as pd
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import CharacterProperties, Font as DrawingFont, Paragraph, ParagraphProperties, RichTextProperties
from openpyxl.chart.text import RichText
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.pagebreak import Break

import make_dashboard as base

LOG = logging.getLogger("universal_dashboard")

# 8 distinct eye-catchy theme presets tailored to different data domains
THEMES: dict[str, dict[str, Any]] = {
    "Royal Indigo": {
        "font_family": "Segoe UI",
        "primary": "1E3A8A",
        "primary_mid": "2563EB",
        "primary_light": "DBEAFE",
        "accent_1": "E11D48",
        "accent_2": "1E3A8A",
        "accent_3": "0EA5E9",
        "accent_4": "4F46E5",
        "surface": "EEF2F7",
        "card_bg": "FFFFFF",
        "border": "CBD5E1",
        "text_dark": "0F172A",
        "text_muted": "475569",
        "note_bg": "EFF6FF",
        "filter_bg": "E0EAFF",
    },
    "Emerald Slate": {
        "font_family": "Segoe UI",
        "primary": "065F46",
        "primary_mid": "059669",
        "primary_light": "D1FAE5",
        "accent_1": "059669",
        "accent_2": "0F766E",
        "accent_3": "2563EB",
        "accent_4": "D97706",
        "surface": "F0FDF4",
        "card_bg": "FFFFFF",
        "border": "CBD5E1",
        "text_dark": "0F172A",
        "text_muted": "475569",
        "note_bg": "ECFDF5",
        "filter_bg": "DCFCE7",
    },
    "Midnight Gold": {
        "font_family": "Segoe UI",
        "primary": "1E293B",
        "primary_mid": "D97706",
        "primary_light": "FEF3C7",
        "accent_1": "D97706",
        "accent_2": "1E293B",
        "accent_3": "0EA5E9",
        "accent_4": "10B981",
        "surface": "F1F5F9",
        "card_bg": "FFFFFF",
        "border": "CBD5E1",
        "text_dark": "0F172A",
        "text_muted": "475569",
        "note_bg": "FFFBEB",
        "filter_bg": "FEF3C7",
    },
    "Electric Violet": {
        "font_family": "Segoe UI",
        "primary": "4C1D95",
        "primary_mid": "7C3AED",
        "primary_light": "EDE9FE",
        "accent_1": "DB2777",
        "accent_2": "7C3AED",
        "accent_3": "06B6D4",
        "accent_4": "F59E0B",
        "surface": "F5F3FF",
        "card_bg": "FFFFFF",
        "border": "DDD6FE",
        "text_dark": "1E1B4B",
        "text_muted": "5B21B6",
        "note_bg": "EDE9FE",
        "filter_bg": "DDD6FE",
    },
    "Ocean Teal": {
        "font_family": "Segoe UI",
        "primary": "155E75",
        "primary_mid": "0891B2",
        "primary_light": "CFFAFE",
        "accent_1": "0891B2",
        "accent_2": "0284C7",
        "accent_3": "F59E0B",
        "accent_4": "0D9488",
        "surface": "ECFEFF",
        "card_bg": "FFFFFF",
        "border": "CBD5E1",
        "text_dark": "0F172A",
        "text_muted": "475569",
        "note_bg": "ECFEFF",
        "filter_bg": "CFFAFE",
    },
    "Warm Terracotta": {
        "font_family": "Segoe UI",
        "primary": "9A3412",
        "primary_mid": "EA580C",
        "primary_light": "FFEDD5",
        "accent_1": "EA580C",
        "accent_2": "0F766E",
        "accent_3": "D97706",
        "accent_4": "4F46E5",
        "surface": "FFF7ED",
        "card_bg": "FFFFFF",
        "border": "FED7AA",
        "text_dark": "1C1917",
        "text_muted": "78350F",
        "note_bg": "FFEDD5",
        "filter_bg": "FFEDD5",
    },
    "Sunset Coral": {
        "font_family": "Segoe UI",
        "primary": "9F1239",
        "primary_mid": "E11D48",
        "primary_light": "FFE4E6",
        "accent_1": "E11D48",
        "accent_2": "EA580C",
        "accent_3": "7C3AED",
        "accent_4": "0EA5E9",
        "surface": "FFF1F2",
        "card_bg": "FFFFFF",
        "border": "FECDD3",
        "text_dark": "0F172A",
        "text_muted": "475569",
        "note_bg": "FFF1F2",
        "filter_bg": "FFE4E6",
    },
    "Berry Cyber": {
        "font_family": "Segoe UI",
        "primary": "831843",
        "primary_mid": "BE185D",
        "primary_light": "FCE7F3",
        "accent_1": "DB2777",
        "accent_2": "0284C7",
        "accent_3": "10B981",
        "accent_4": "6366F1",
        "surface": "FDF2F8",
        "card_bg": "FFFFFF",
        "border": "FBCFE8",
        "text_dark": "1F2937",
        "text_muted": "6B7280",
        "note_bg": "FCE7F3",
        "filter_bg": "FBCFE8",
    },
}

_DOMAIN_RULES: list[tuple[str, str, str, tuple[str, ...]]] = [
    ("Emerald Slate", "Sales & Retail", "📈", ("sales", "revenue", "order", "product", "store", "customer", "sku", "discount", "profit", "retail", "deal", "invoice")),
    ("Midnight Gold", "Finance & Accounting", "💰", ("finance", "expense", "budget", "tax", "cost", "salary", "payroll", "cashflow", "ledger", "bank", "asset", "debt", "audit")),
    ("Royal Indigo", "HR & People Analytics", "👥", ("employee", "attrition", "turnover", "hr", "satisfaction", "tenure", "department", "hire", "promotion", "absent", "workforce", "staff", "leave")),
    ("Electric Violet", "Marketing & Growth", "📣", ("campaign", "click", "conversion", "lead", "ad", "ads", "spend", "roi", "ctr", "impression", "bounce", "social", "funnel", "marketing", "seo")),
    ("Ocean Teal", "Healthcare & Clinical", "🏥", ("patient", "hospital", "clinic", "diagnosis", "doctor", "treatment", "ward", "readmission", "lab", "medical", "health", "pharmacy")),
    ("Warm Terracotta", "Education & Exams", "🎓", ("student", "score", "grade", "exam", "subject", "course", "campus", "attendance", "gpa", "teacher", "school", "university", "quiz")),
    ("Sunset Coral", "Support & Operations", "⚡", ("ticket", "sla", "priority", "agent", "shipping", "delivery", "freight", "warehouse", "delay", "incident", "bug", "support", "issue")),
    ("Berry Cyber", "Tech, Product & SaaS", "🚀", ("subscription", "mrr", "arr", "churn", "session", "feature", "api", "app", "user", "signup", "retention", "latency", "cloud", "saas")),
]


def auto_detect_theme(title: str, columns: list[str]) -> tuple[str, str, str]:
    """Pick a creative theme matched to the dataset domain (or hash-varied for unknown data)."""
    import hashlib

    blob = f"{title} " + " ".join(str(c) for c in columns)
    tokens = set(re.findall(r"[a-z]+", blob.lower()))
    best_score = 0
    best_match: tuple[str, str, str] | None = None
    for theme_name, domain_label, emoji, keywords in _DOMAIN_RULES:
        score = sum(1 for kw in keywords if kw in tokens or kw in blob.lower())
        if score > best_score:
            best_score = score
            best_match = (theme_name, domain_label, emoji)
    if best_match and best_score >= 1:
        return best_match

    # Deterministic creative fallback based on title + columns so distinct datasets get distinct palettes
    theme_names = list(THEMES.keys())
    digest = hashlib.md5(blob.encode("utf-8", errors="ignore")).digest()
    chosen = theme_names[digest[0] % len(theme_names)]
    return (chosen, "Custom Dataset", "✨")

_ID_NAME_RE = re.compile(r"(^|_|\b)(id|uuid|guid|code|sku|phone|mobile|zip|postal|email|index|row_?no|sr_?no|serial)(\b|_|$)", re.I)


@dataclass
class SheetProfile:
    sheet_name: str
    header_row: int  # 1-based Excel row index
    df: pd.DataFrame
    measures: list[str] = field(default_factory=list)
    categories: list[str] = field(default_factory=list)
    dates: list[str] = field(default_factory=list)
    flags: list[str] = field(default_factory=list)
    ignored: list[str] = field(default_factory=list)
    is_hr_attrition: bool = False
    duplicate_count: int = 0
    missing_cells: int = 0


@dataclass
class DashboardPlan:
    title: str
    sheet_name: str
    header_row: int
    slicer_cols: list[str]
    primary_measure: str | None
    primary_agg: str  # "SUM" or "AVERAGE"
    secondary_measure: str | None
    secondary_agg: str
    tertiary_measure: str | None
    tertiary_agg: str
    chart_categories: list[str]  # up to 4 categories (first = sorted horizontal bar chart)
    date_col: str | None
    filter_mode: str = "slicers"  # "slicers" or "dropdowns"
    theme_name: str = "Royal Indigo"


def list_candidate_sheets(file_path: Path, generated_names: set[str] | None = None) -> list[tuple[str, int, int]]:
    """Return list of (sheet_name, estimated_rows, estimated_cols) excluding generated dash sheets."""
    gen_lower = {s.strip().lower() for s in (generated_names or {"Dashboard", "Dash_Calc", "Dash_Data"})}
    if file_path.suffix.lower() == ".csv":
        df = pd.read_csv(file_path)
        return [("Data", len(df), len(df.columns))]

    wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
    try:
        out: list[tuple[str, int, int]] = []
        for sname in wb.sheetnames:
            if sname.strip().lower() in gen_lower:
                continue
            ws = wb[sname]
            out.append((sname, int(ws.max_row or 0), int(ws.max_column or 0)))
        return out
    finally:
        wb.close()


def detect_best_header_row(file_path: Path, sheet_name: str, max_scan: int = 12) -> int:
    """Detect the 1-based header row inside a sheet (handles leading title/blank rows)."""
    if file_path.suffix.lower() == ".csv":
        return 1
    wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
    try:
        ws = wb[sheet_name]
        best_row = 1
        best_score = -1.0
        rows_cache: list[tuple[Any, ...]] = list(ws.iter_rows(min_row=1, max_row=max_scan, values_only=True))
        for idx, vals in enumerate(rows_cache, start=1):
            non_empty = [v for v in vals if v is not None and str(v).strip() != ""]
            if len(non_empty) < 2:
                continue
            str_count = sum(1 for v in non_empty if isinstance(v, str) and not _looks_numeric(v))
            unique_ratio = len({str(v).strip().lower() for v in non_empty}) / max(len(non_empty), 1)
            # Favor rows with many unique text labels (typical header row)
            score = len(non_empty) * 1.5 + str_count * 2.0 + unique_ratio * 3.0
            # Small bonus if the very next row also has data
            if idx < len(rows_cache):
                next_non_empty = sum(1 for v in rows_cache[idx] if v is not None and str(v).strip() != "")
                if next_non_empty >= max(2, len(non_empty) // 2):
                    score += 3.0
            if score > best_score:
                best_score = score
                best_row = idx
        return best_row
    finally:
        wb.close()


def _looks_numeric(val: str) -> bool:
    s = val.strip().replace(",", "").replace("$", "").replace("€", "").replace("£", "").replace("₹", "").replace("%", "")
    if not s:
        return False
    try:
        float(s)
        return True
    except ValueError:
        return False


def _clean_column_name(raw: Any, fallback_idx: int, seen: dict[str, int]) -> str:
    txt = str(raw).strip() if raw is not None and str(raw).strip() != "" else f"Column_{fallback_idx + 1}"
    txt = re.sub(r"\s+", " ", txt)
    if txt in seen:
        seen[txt] += 1
        return f"{txt}_{seen[txt]}"
    seen[txt] = 0
    return txt


def load_sheet_dataframe(file_path: Path, sheet_name: str, header_row: int = 1) -> pd.DataFrame:
    """Load any .xlsx/.xlsm/.csv sheet into a clean pandas DataFrame."""
    if file_path.suffix.lower() == ".csv":
        df = pd.read_csv(file_path, skiprows=max(0, header_row - 1))
    else:
        wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
        try:
            ws = wb[sheet_name]
            all_rows = list(ws.iter_rows(min_row=header_row, values_only=True))
        finally:
            wb.close()
        if not all_rows:
            return pd.DataFrame()
        raw_hdr = list(all_rows[0])
        # Trim trailing completely empty columns
        last_col = 0
        for r in all_rows:
            for i in range(len(r) - 1, -1, -1):
                if r[i] is not None and str(r[i]).strip() != "":
                    last_col = max(last_col, i + 1)
                    break
        if last_col == 0:
            return pd.DataFrame()
        raw_hdr = raw_hdr[:last_col]
        seen: dict[str, int] = {}
        headers = [_clean_column_name(h, i, seen) for i, h in enumerate(raw_hdr)]
        body = []
        for r in all_rows[1:]:
            sliced = list(r[:last_col]) + [None] * max(0, last_col - len(r))
            if any(v is not None and str(v).strip() != "" for v in sliced):
                body.append(sliced)
        df = pd.DataFrame(body, columns=headers)

    # Clean whitespace in string columns and parse numeric-looking columns
    for col in df.columns:
        if df[col].dtype == object:
            # Keep native dates/datetimes intact
            non_null = df[col].dropna()
            if len(non_null) == 0:
                continue
            if all(isinstance(v, (datetime, date, pd.Timestamp)) for v in non_null.head(50)):
                df[col] = pd.to_datetime(df[col], errors="coerce")
                continue
            # Strip strings
            cleaned = df[col].map(lambda v: v.strip() if isinstance(v, str) else v)
            cleaned = cleaned.replace("", np.nan)
            df[col] = cleaned
    return df.reset_index(drop=True)


def profile_sheet(file_path: Path, sheet_name: str | None = None, header_row: int | None = None, hr_config: dict[str, Any] | None = None) -> SheetProfile:
    """Inspect and automatically classify columns for ANY Excel or CSV file."""
    sheets = list_candidate_sheets(file_path)
    if not sheets:
        raise ValueError("No readable data sheets found in this workbook.")

    chosen_sheet = sheet_name or max(sheets, key=lambda item: item[1] * max(item[2], 1))[0]
    chosen_hdr = header_row if header_row is not None else detect_best_header_row(file_path, chosen_sheet)
    df = load_sheet_dataframe(file_path, chosen_sheet, chosen_hdr)

    measures: list[str] = []
    categories: list[str] = []
    dates: list[str] = []
    flags: list[str] = []
    ignored: list[str] = []

    n_rows = len(df)
    for col in df.columns:
        ser = df[col]
        non_null = ser.dropna()
        if len(non_null) == 0:
            ignored.append(col)
            continue

        # 1. Datetime columns
        if pd.api.types.is_datetime64_any_dtype(ser):
            dates.append(col)
            continue

        # Try parsing text date columns safely (only if non-numeric!)
        if ser.dtype == object:
            sample = non_null.head(50).astype(str)
            if not all(_looks_numeric(s) for s in sample):
                if any(re.search(r"[-/]", s) for s in sample):
                    parsed = pd.to_datetime(sample, errors="coerce", format="mixed")
                    if parsed.notna().mean() >= 0.85:
                        df[col] = pd.to_datetime(ser, errors="coerce", format="mixed")
                        dates.append(col)
                        continue

        # 2. Numeric or numeric-string columns
        num_ser = None
        if pd.api.types.is_numeric_dtype(ser) and not pd.api.types.is_bool_dtype(ser):
            num_ser = pd.to_numeric(ser, errors="coerce")
        elif ser.dtype == object:
            sample_str = non_null.head(100).astype(str)
            if all(_looks_numeric(s) for s in sample_str):
                stripped = ser.astype(str).str.replace(",", "", regex=False).str.replace(r"[$€£₹%]", "", regex=True).str.strip()
                num_ser = pd.to_numeric(stripped, errors="coerce")
                df[col] = num_ser

        if pd.api.types.is_bool_dtype(ser):
            df[col] = ser.map(lambda v: "Yes" if v is True else ("No" if v is False else None))
            flags.append(col)
            categories.append(col)
            continue

        if num_ser is not None:
            uniq = num_ser.dropna().nunique()
            vals_set = set(num_ser.dropna().unique().tolist())
            if uniq == 2 and vals_set.issubset({0, 1, 0.0, 1.0}):
                flags.append(col)
                measures.append(col)
                continue
            # Detect ID-like numeric column
            if _ID_NAME_RE.search(col) and uniq > max(10, int(0.5 * max(n_rows, 1))):
                ignored.append(col)
                continue
            if uniq == n_rows and n_rows > 25 and pd.api.types.is_integer_dtype(num_ser.dropna().infer_objects()):
                # Pure sequential row ID? Keep out of KPI sums unless clearly meaningful
                if re.search(r"(id|num|no|index|key|code|serial|rank)", col, re.I):
                    ignored.append(col)
                    continue
            measures.append(col)
            # Low-cardinality discrete numeric columns (e.g. projects 2-7, rating 1-5, years) also work great as categories/slicers!
            if 2 <= uniq <= 15 and all(float(v).is_integer() for v in num_ser.dropna().head(200)):
                categories.append(col)
            continue

        # 3. Categorical / text columns
        str_ser = non_null.astype(str).str.strip()
        uniq = str_ser.nunique()
        if 2 <= uniq <= 35:
            if uniq == 2:
                flags.append(col)
            categories.append(col)
        elif uniq == 1:
            ignored.append(col)
        elif _ID_NAME_RE.search(col) or uniq > max(50, int(0.8 * max(n_rows, 1))):
            ignored.append(col)
        else:
            # High-cardinality text — usable for summary tables only if explicitly picked
            ignored.append(col)

    # Check if this workbook matches the specialized HR attrition schema
    is_hr = False
    if hr_config and "header_aliases" in hr_config:
        alias_map = base.build_alias_map(hr_config)
        matched = {alias_map[base.normalize_header(c)] for c in df.columns if base.normalize_header(c) in alias_map}
        is_hr = len(matched) == len(hr_config["header_aliases"])

    dup_count = int(df.duplicated(keep="first").sum()) if n_rows > 0 else 0
    missing_cells = int(df.isna().sum().sum()) if n_rows > 0 else 0

    return SheetProfile(
        sheet_name=chosen_sheet,
        header_row=chosen_hdr,
        df=df,
        measures=measures,
        categories=categories,
        dates=dates,
        flags=flags,
        ignored=ignored,
        is_hr_attrition=is_hr,
        duplicate_count=dup_count,
        missing_cells=missing_cells,
    )


def default_plan(profile: SheetProfile, title: str, filter_mode: str = "slicers", theme_name: str | None = None) -> DashboardPlan:
    """Create a sensible default dashboard configuration for any uploaded file."""
    if not theme_name or theme_name not in THEMES:
        theme_name, _, _ = auto_detect_theme(title, list(profile.df.columns))
    # Prefer pure text/low-cardinality categories for slicers (no duplicate IDs or continuous measures)
    slicer_candidates = [c for c in profile.categories if c not in profile.measures] + [c for c in profile.categories if c in profile.measures]
    slicer_candidates = sorted(
        dict.fromkeys(slicer_candidates),
        key=lambda c: (0 if c not in profile.measures else 1, profile.df[c].dropna().nunique(), c.lower()),
    )
    slicers = [c for c in slicer_candidates if 2 <= profile.df[c].dropna().nunique() <= 15][:4]
    if not slicers:
        slicers = slicer_candidates[:4]

    # Pick up to 3 numeric measures — prioritize high-value business KPIs (revenue, sales, profit, amount, etc.)
    priority_re = re.compile(r"(revenue|sales|profit|income|amount|spend|cost|budget|value|margin|total|score)", re.I)
    non_flag_m = [m for m in profile.measures if m not in profile.flags]
    ordered_m = sorted(
        non_flag_m,
        key=lambda c: (0 if priority_re.search(c) else 1, 0 if c not in profile.categories else 1),
    ) + [m for m in profile.measures if m in profile.flags]

    def pick_agg(col: str | None) -> str:
        if not col:
            return "SUM"
        if col in profile.flags:
            return "AVERAGE"
        if re.search(r"(rate|pct|percent|ratio|score|avg|average|satisfaction|evaluation|price|rating|temp|age|hours|margin)", col, re.I):
            return "AVERAGE"
        return "SUM"

    m1 = ordered_m[0] if len(ordered_m) >= 1 else None
    m2 = ordered_m[1] if len(ordered_m) >= 2 else None
    m3 = ordered_m[2] if len(ordered_m) >= 3 else None

    date_col = profile.dates[0] if profile.dates else None

    # Never chart a measure against itself (e.g. avoid "Total Units by Units")!
    # Strongly prefer pure text categories first, then discrete non-primary numeric categories.
    chart_pool = [c for c in profile.categories if c != m1]
    chart_cats = sorted(
        dict.fromkeys(chart_pool),
        key=lambda c: (
            0 if c not in profile.measures else 1,
            0 if c not in profile.flags else 1,
            abs(profile.df[c].dropna().nunique() - 6),
        ),
    )[:4]

    return DashboardPlan(
        title=title.strip() or "Excel Auto Dashboard",
        sheet_name=profile.sheet_name,
        header_row=profile.header_row,
        slicer_cols=slicers,
        primary_measure=m1,
        primary_agg=pick_agg(m1),
        secondary_measure=m2,
        secondary_agg=pick_agg(m2),
        tertiary_measure=m3,
        tertiary_agg=pick_agg(m3),
        chart_categories=chart_cats,
        date_col=date_col,
        filter_mode=filter_mode,
        theme_name=theme_name if theme_name in THEMES else "Royal Indigo",
    )


def ensure_xlsx_copy(src_path: Path, dest_xlsx: Path) -> None:
    """Convert CSV to .xlsx (if needed) or copy .xlsx/.xlsm safely without altering source."""
    dest_xlsx.parent.mkdir(parents=True, exist_ok=True)
    if src_path.suffix.lower() == ".csv":
        df = pd.read_csv(src_path)
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Data"
        ws.append(list(df.columns))
        for row in df.itertuples(index=False, name=None):
            ws.append([None if pd.isna(v) else v for v in row])
        wb.save(dest_xlsx)
        wb.close()
    else:
        shutil.copy2(src_path, dest_xlsx)


def _excel_safe_val(val: Any) -> Any:
    if val is None:
        return None
    if isinstance(val, (float, np.floating)):
        if math.isnan(val) or math.isinf(val):
            return None
        return float(val)
    if isinstance(val, (np.integer,)):
        return int(val)
    if isinstance(val, (np.bool_,)):
        return bool(val)
    if isinstance(val, pd.Timestamp):
        if pd.isna(val):
            return None
        return val.to_pydatetime()
    if pd.isna(val):
        return None
    return val


def _is_pct_metric(col: str | None, profile: SheetProfile, agg: str) -> bool:
    if not col:
        return False
    if col in profile.flags and agg == "AVERAGE":
        return True
    if re.search(r"(rate|pct|percent|ratio|margin)", col, re.I) and agg == "AVERAGE":
        ser = pd.to_numeric(profile.df[col], errors="coerce").dropna()
        if len(ser) and ser.min() >= -0.05 and ser.max() <= 1.05:
            return True
    return False


def _metric_num_fmt(col: str | None, profile: SheetProfile, agg: str) -> str:
    if not col:
        return "#,##0"
    if _is_pct_metric(col, profile, agg):
        return "0.0%"
    if re.search(r"(revenue|sales|profit|cost|price|amount|budget|salary|spend|expense|income|fee|total)", col, re.I):
        return "#,##0"
    if agg == "AVERAGE":
        return "0.00"
    ser = pd.to_numeric(profile.df[col], errors="coerce").dropna()
    if len(ser) and all(float(v).is_integer() for v in ser.head(100)):
        return "#,##0"
    return "#,##0.0"


def _shorten(text: Any, max_len: int = 26) -> str:
    s = str(text)
    return s if len(s) <= max_len else s[: max_len - 1] + "…"


def _rgb_int(hex_color: str) -> tuple[int, int, int]:
    hc = hex_color.lstrip("#")
    return (int(hc[0:2], 16), int(hc[2:4], 16), int(hc[4:6], 16))


def _bgr_int(hex_color: str) -> int:
    r, g, b = _rgb_int(hex_color)
    return r + (g << 8) + (b << 16)


def generate_universal_dashboard(
    input_path: Path,
    output_path: Path,
    profile: SheetProfile,
    plan: DashboardPlan,
) -> str:
    """Build a universal, interactive Excel dashboard inside the uploaded workbook."""
    theme = THEMES.get(plan.theme_name, THEMES["Royal Indigo"])
    df = profile.df.copy()
    if len(df) == 0:
        raise ValueError("The selected sheet has no data rows.")

    # Add clean derived helper columns for Dash_Data
    dup_flags = df.duplicated(keep="first").astype(int)
    period_col_name: str | None = None
    if plan.date_col and plan.date_col in df.columns:
        dt_ser = pd.to_datetime(df[plan.date_col], errors="coerce")
        if dt_ser.notna().any():
            period_col_name = "Period (YYYY-MM)"
            df[period_col_name] = dt_ser.dt.strftime("%Y-%m").where(dt_ser.notna(), "(No Date)")

    # Decide Excel COM (xlwings) vs openpyxl engine
    gen_names = {"Dashboard", "Dash_Calc", "Dash_Data"}
    use_slicers = (plan.filter_mode == "slicers")
    work_input = input_path
    tmp_csv_xlsx: Path | None = None
    if input_path.suffix.lower() == ".csv":
        tmp_csv_xlsx = output_path.with_suffix(".csvconv.xlsx")
        ensure_xlsx_copy(input_path, tmp_csv_xlsx)
        work_input = tmp_csv_xlsx

    try:
        insp = base.inspect_workbook_objects(work_input, gen_names)
        need_xlwings = use_slicers or insp.has_protected_objects
        if need_xlwings:
            if not base.is_excel_available():
                if use_slicers:
                    raise base.ProtectedWorkbookError(
                        "Native Excel slicers require Microsoft Excel and xlwings. "
                        "Switch Filter Mode to 'Data-Validation Dropdowns' to build without Excel."
                    )
                raise base.ProtectedWorkbookError(
                    f"Existing workbook objects ({', '.join(insp.issues)}) would be lost with openpyxl. "
                    "Install/enable Microsoft Excel + xlwings to preserve them."
                )
            _build_universal_xlwings(work_input, output_path, df, dup_flags, period_col_name, profile, plan, theme)
            return "xlwings (slicers)" if use_slicers else "xlwings (dropdowns)"
        else:
            _build_universal_openpyxl(work_input, output_path, df, dup_flags, period_col_name, profile, plan, theme)
            return "openpyxl (dropdowns)"
    finally:
        if tmp_csv_xlsx and tmp_csv_xlsx.exists():
            tmp_csv_xlsx.unlink(missing_ok=True)


def _metric_formula_expr(
    col_name: str | None,
    agg: str,
    col_ranges: dict[str, str],
    filt: str,
) -> str:
    """Build classic Excel formula expression for a KPI card or summary table cell."""
    if not col_name or col_name not in col_ranges:
        return f"=COUNTIFS({filt})"
    rng = col_ranges[col_name]
    if agg == "AVERAGE":
        return f'=IFERROR(AVERAGEIFS({rng},{filt}),0)'
    if agg == "COUNT":
        return f"=COUNTIFS({filt},{rng},\"<>\")"
    return f"=SUMIFS({rng},{filt})"


def _top_values_for_category(df: pd.DataFrame, col: str, max_items: int = 12) -> list[Any]:
    """Return ordered category values (natural order for discrete ints, frequency order capped for large sets)."""
    ser = df[col].dropna()
    if len(ser) == 0:
        return []
    uniq = ser.unique().tolist()
    if len(uniq) <= max_items:
        # Sort numerically if all numbers, else alphabetically
        if all(isinstance(v, (int, float, np.integer, np.floating)) for v in uniq):
            return sorted(uniq)
        return sorted(uniq, key=lambda x: str(x).lower())
    # Cap at top N by frequency for super clean readable charts
    return ser.value_counts().head(max_items).index.tolist()


def _build_universal_xlwings(
    input_path: Path,
    output_path: Path,
    df: pd.DataFrame,
    dup_flags: pd.Series,
    period_col_name: str | None,
    profile: SheetProfile,
    plan: DashboardPlan,
    theme: dict[str, Any],
) -> None:
    import xlwings as xw

    use_slicers = (plan.filter_mode == "slicers")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(input_path, output_path)

    app = xw.App(visible=False, add_book=False)
    app.display_alerts = False
    app.screen_updating = False
    wb = None
    try:
        wb = app.books.open(str(output_path.resolve()))

        # Delete any previous Universal/HR slicer caches cleanly
        for idx in range(wb.api.SlicerCaches.Count, 0, -1):
            sc = wb.api.SlicerCaches(idx)
            if str(sc.Name).startswith(("Slicer_UD_", "Slicer_HR_")):
                try:
                    sc.Delete()
                except Exception:
                    pass
        # Also remove slicer caches attached strictly to old AutoData / EmployeeData table
        for idx in range(wb.api.SlicerCaches.Count, 0, -1):
            sc = wb.api.SlicerCaches(idx)
            try:
                src = str(sc.SourceName)
                if src in ("AutoData", "EmployeeData"):
                    sc.Delete()
            except Exception:
                pass

        for s in list(wb.sheets):
            if s.name.strip().lower() in {"dashboard", "dash_calc", "dash_data"}:
                s.delete()

        ws_data = wb.sheets.add("Dash_Data", before=wb.sheets[0])
        ws_calc = wb.sheets.add("Dash_Calc", before=ws_data)
        ws_dash = wb.sheets.add("Dashboard", before=ws_calc)

        ws_dash.api.Tab.Color = _bgr_int(theme["primary"])
        ws_calc.api.Tab.Color = _bgr_int(theme["primary_mid"])
        ws_data.api.Tab.Color = _bgr_int("94A3B8")

        _populate_universal_xlwings(wb, ws_dash, ws_calc, ws_data, df, dup_flags, period_col_name, profile, plan, theme, use_slicers)

        wb.app.calculate()
        try:
            ws_dash.api.Activate()
        except Exception:
            pass
        wb.save()
    finally:
        if wb is not None:
            wb.close()
        app.quit()


def _populate_universal_xlwings(
    wb: Any,
    ws_dash: Any,
    ws_calc: Any,
    ws_data: Any,
    df: pd.DataFrame,
    dup_flags: pd.Series,
    period_col_name: str | None,
    profile: SheetProfile,
    plan: DashboardPlan,
    theme: dict[str, Any],
    use_slicers: bool,
) -> None:
    font_name = theme["font_family"]
    primary = _rgb_int(theme["primary"])
    primary_light = _rgb_int(theme["primary_light"])
    note_bg = _rgb_int(theme["note_bg"])
    filter_bg = _rgb_int(theme["filter_bg"])
    surface = _rgb_int(theme["surface"])
    card_bg = _rgb_int(theme["card_bg"])
    text_dark = _rgb_int(theme["text_dark"])
    text_muted = _rgb_int(theme["text_muted"])
    border_bgr = _bgr_int(theme["border"])
    primary_bgr = _bgr_int(theme["primary"])
    bar_bgr = _bgr_int(theme["primary_mid"])

    n_rows = len(df)
    last_row = n_rows + 1
    data_cols = list(df.columns)
    extra_cols = ["is_duplicate", "dup_label"] + (["visible"] if use_slicers else [])
    all_headers = data_cols + extra_cols
    n_cols = len(all_headers)

    # Map every column name -> Excel range on Dash_Data
    ds = "'Dash_Data'"
    col_letter: dict[str, str] = {}
    col_ranges: dict[str, str] = {}
    for i, cname in enumerate(all_headers, start=1):
        ltr = get_column_letter(i)
        col_letter[cname] = ltr
        col_ranges[cname] = f"{ds}!${ltr}$2:${ltr}${last_row}"

    # --- 1. Populate Dash_Data ---
    ws_data.range("A1").value = [all_headers]
    hdr_end_ltr = get_column_letter(n_cols)
    ws_data.range(f"A1:{hdr_end_ltr}1").color = primary
    ws_data.range(f"A1:{hdr_end_ltr}1").font.color = (255, 255, 255)
    ws_data.range(f"A1:{hdr_end_ltr}1").font.bold = True
    ws_data.range(f"A1:{hdr_end_ltr}1").font.name = font_name

    # Bulk values (replace NaN/Timestamp cleanly for Excel COM)
    val_matrix: list[list[Any]] = []
    dup_list = dup_flags.tolist()
    for row_idx, raw_row in enumerate(df.itertuples(index=False, name=None)):
        row_out = [_excel_safe_val(v) for v in raw_row]
        dv = int(dup_list[row_idx])
        row_out.append(dv)
        row_out.append("Duplicate" if dv == 1 else "Unique")
        val_matrix.append(row_out)

    ws_data.range("A2").value = val_matrix

    tbl_obj = None
    if use_slicers:
        vis_ltr = col_letter["visible"]
        # Use column A for visibility check — SUBTOTAL(103, A2) flips 1 -> 0 when filtered by any slicer.
        # If row has blank cell in col A, check row's own is_duplicate col which is ALWAYS non-blank!
        dup_ltr = col_letter["is_duplicate"]
        vis_fmls = [[f"=SUBTOTAL(103,{dup_ltr}{r})"] for r in range(2, last_row + 1)]
        ws_data.range(f"{vis_ltr}2:{vis_ltr}{last_row}").formula = vis_fmls
        tbl_obj = ws_data.api.ListObjects.Add(
            SourceType=1,
            Source=ws_data.range(f"A1:{hdr_end_ltr}{last_row}").api,
            XlListObjectHasHeaders=1,
        )
        tbl_obj.Name = "AutoData"
        tbl_obj.TableStyle = "TableStyleLight9"

    try:
        ws_data.api.Activate()
        ws_data.api.Parent.Windows(1).SplitRow = 1
        ws_data.api.Parent.Windows(1).FreezePanes = True
    except Exception:
        pass

    # --- 2. Populate Dash_Calc ---
    cs = "'Dash_Calc'"
    dsh = "'Dashboard'"
    dd_dup = col_ranges["is_duplicate"]

    # Pick up to 4 active filter columns (include dup_label automatically if fewer than 4 chosen!)
    active_filters = [c for c in plan.slicer_cols if c in col_ranges][:4]
    if len(active_filters) < 4 and profile.duplicate_count > 0:
        active_filters.append("dup_label")

    if use_slicers:
        filt = f"{col_ranges['visible']},1"
        ws_calc.range("A1:B1").value = [["Filter Mode", "Status"]]
        ws_calc.range("A2:B3").value = [["Mode", "Native Excel Slicers"], ["Table", "AutoData"]]
    else:
        # Dynamic criteria rows A2:B5 pointing to Dashboard dropdown cells
        crit_parts: list[str] = []
        crit_rows: list[list[Any]] = []
        dd_cells = ["$B$6", "$F$6", "$J$6", "$N$6"]
        for i, fcol in enumerate(active_filters):
            c_addr = dd_cells[i]
            is_num_col = pd.api.types.is_numeric_dtype(df[fcol]) if fcol in df.columns else False
            all_token = '">= -1E+99"' if is_num_col else '"<>"'
            crit_rows.append([fcol, f'=IF({dsh}!{c_addr}="All",{all_token},{dsh}!{c_addr})'])
            crit_parts.append(f"{col_ranges[fcol]},$B${2+i}")
        while len(crit_rows) < 4:
            crit_rows.append(["(unused)", ""])
        filt = ",".join(crit_parts) if crit_parts else f"{dd_dup},\">=0\""
        ws_calc.range("A1:B1").value = [["Filter Column", "Criterion"]]
        ws_calc.range("A2:B5").formula = crit_rows

        # Write dropdown option lists in D:G
        for i, fcol in enumerate(active_filters):
            ltr = get_column_letter(4 + i)
            if fcol == "dup_label":
                opts = ["All", "Unique", "Duplicate"]
            else:
                opts = ["All"] + _top_values_for_category(df, fcol, max_items=40)
            ws_calc.range(f"{ltr}1").value = [[fcol]] + [[v] for v in opts]

    # Headline KPIs (A7:B15)
    # Card 1: Total Records
    # Cards 2-4: chosen measures (primary, secondary, tertiary) or graceful fallback metrics
    kpi_defs: list[tuple[str, str, str, str]] = [
        ("TOTAL RECORDS", f"=COUNTIFS({filt})", "#,##0", f'="of "&TEXT(COUNT({dd_dup}),"#,##0")&" total rows"'),
    ]
    chosen_measures = [
        (plan.primary_measure, plan.primary_agg),
        (plan.secondary_measure, plan.secondary_agg),
        (plan.tertiary_measure, plan.tertiary_agg),
    ]
    for m_col, m_agg in chosen_measures:
        if m_col and m_col in col_ranges:
            agg_lbl = "AVG" if m_agg == "AVERAGE" else ("TOTAL" if m_agg == "SUM" else "COUNT")
            fml = _metric_formula_expr(m_col, m_agg, col_ranges, filt)
            nfmt = _metric_num_fmt(m_col, profile, m_agg)
            kpi_defs.append((f"{agg_lbl} {_shorten(m_col, 20).upper()}", fml, nfmt, f"{m_agg.title()} of {_shorten(m_col, 24)}"))
        else:
            kpi_defs.append(("UNIQUE ROWS", f"=COUNTIFS({filt},{dd_dup},0)", "#,##0", "Rows with no exact duplicate"))

    # Guarantee 4 KPIs
    kpi_defs = kpi_defs[:4]

    ws_calc.range("A7:B7").value = [["KPI Metric", "Value"]]
    ws_calc.range("A8:B11").formula = [[k[0], k[1]] for k in kpi_defs]
    for i, k in enumerate(kpi_defs):
        ws_calc.range(f"B{8+i}").number_format = k[2]

    # Subtitle & Data quality summary
    ws_calc.range("A13:B18").formula = [
        ["Subtitle", f'=IF(B8=0,"No rows match the current filters","Showing "&TEXT(B8,"#,##0")&" of "&TEXT(B15,"#,##0")&" records ("&TEXT(IF(B15=0,0,B8/B15),"0.0%")&")")'],
        ["Filter Count", f"={len(active_filters)}"],
        ["All Rows", f"=COUNT({dd_dup})"],
        ["Duplicate Rows", f"=SUM({dd_dup})"],
        ["Unique Rows", f"=COUNTIF({dd_dup},0)"],
        ["Missing Cells", f"={profile.missing_cells}"],
    ]
    ws_calc.range("B15:B18").number_format = "#,##0"

    # Decide which metric powers the charts (primary measure if present, else Record Count!)
    chart_metric_col = plan.primary_measure if (plan.primary_measure and plan.primary_measure in col_ranges) else None
    chart_metric_agg = plan.primary_agg if chart_metric_col else "COUNT"
    chart_metric_fmt = _metric_num_fmt(chart_metric_col, profile, chart_metric_agg) if chart_metric_col else "#,##0"
    chart_metric_lbl = (
        f"{'Avg' if chart_metric_agg == 'AVERAGE' else 'Total'} {_shorten(chart_metric_col, 20)}"
        if chart_metric_col
        else "Records"
    )
    chart_axis_fmt = "0%" if chart_metric_fmt == "0.0%" else ("#,##0" if "0.0" not in chart_metric_fmt else "0.0")

    def cat_metric_expr(cat_range: str, key_cell: str) -> str:
        if not chart_metric_col:
            return f"=COUNTIFS({filt},{cat_range},{key_cell})"
        mr = col_ranges[chart_metric_col]
        if chart_metric_agg == "AVERAGE":
            return f'=IFERROR(AVERAGEIFS({mr},{filt},{cat_range},{key_cell}),0)'
        if chart_metric_agg == "COUNT":
            return f'=COUNTIFS({filt},{cat_range},{key_cell},{mr},"<>")'
        return f"=SUMIFS({mr},{filt},{cat_range},{key_cell})"

    # --- Build Chart Summary Tables in Cols I:M ---
    cur = 1

    def write_tbl(hdrs: list[str], rows_f: list[list[Any]]) -> tuple[int, int]:
        nonlocal cur
        ws_calc.range((cur, 9)).value = [hdrs]
        h_rng = ws_calc.range((cur, 9), (cur, 9 + len(hdrs) - 1))
        h_rng.color = primary
        h_rng.font.color = (255, 255, 255)
        h_rng.font.bold = True
        s_r = cur + 1
        ws_calc.range((s_r, 9)).formula = rows_f
        e_r = s_r + len(rows_f) - 1
        cur = e_r + 3
        return s_r, e_r

    # Primary chart categories (up to 4) + optional Date trend
    chart_specs: list[dict[str, Any]] = []
    chosen_cats = [c for c in plan.chart_categories if c in col_ranges][:4]

    for c_idx, cat_col in enumerate(chosen_cats):
        vals = _top_values_for_category(df, cat_col, max_items=12)
        if not vals:
            continue
        cr = col_ranges[cat_col]
        if c_idx == 0:
            # First category gets dynamic highest-first sorting (bottom-to-top ascending for horizontal bar chart!)
            u_s, u_e = write_tbl(
                [cat_col, "Count", chart_metric_lbl, "Sort Key"],
                [
                    [
                        v,
                        f"=COUNTIFS({filt},{cr},I{cur+1+i})",
                        cat_metric_expr(cr, f"I{cur+1+i}"),
                        f"=IF(J{cur+1+i}=0,-1E+15,K{cur+1+i})+ROW()*0.0000001",
                    ]
                    for i, v in enumerate(vals)
                ],
            )
            ws_calc.range(f"K{u_s}:K{u_e}").number_format = chart_metric_fmt
            sk = f"$L${u_s}:$L${u_e}"
            n_v = len(vals)
            s_s, s_e = write_tbl(
                ["Rank", cat_col, "Count", "Share", chart_metric_lbl],
                [
                    [
                        n_v - off,
                        f"=INDEX($I${u_s}:$I${u_e},MATCH(LARGE({sk},I{cur+1+off}),{sk},0))",
                        f"=INDEX($J${u_s}:$J${u_e},MATCH(LARGE({sk},I{cur+1+off}),{sk},0))",
                        f"=IF($B$8=0,0,K{cur+1+off}/$B$8)",
                        f"=INDEX($K${u_s}:$K${u_e},MATCH(LARGE({sk},I{cur+1+off}),{sk},0))",
                    ]
                    for off in range(n_v)
                ],
            )
            ws_calc.range(f"L{s_s}:L{s_e}").number_format = "0.0%"
            ws_calc.range(f"M{s_s}:M{s_e}").number_format = chart_metric_fmt
            chart_specs.append({
                "kind": "bar",
                "title": f"{chart_metric_lbl} by {_shorten(cat_col, 22)} (Highest First)",
                "x_rng": f"J{s_s}:J{s_e}",
                "y_rng": f"M{s_s}:M{s_e}",
                "cat_col": cat_col,
                "table_start": s_s,
                "table_end": s_e,
                "is_primary_table": True,
            })
        else:
            s_s, s_e = write_tbl(
                [cat_col, "Count", chart_metric_lbl],
                [
                    [v, f"=COUNTIFS({filt},{cr},I{cur+1+i})", cat_metric_expr(cr, f"I{cur+1+i}")]
                    for i, v in enumerate(vals)
                ],
            )
            ws_calc.range(f"K{s_s}:K{s_e}").number_format = chart_metric_fmt
            # Creative chart variety: Donut for small share-of-total splits (c_idx==1, <=5 items, SUM/COUNT),
            # distinct accent column/bar charts for the rest!
            can_donut = (c_idx == 1 and 2 <= len(vals) <= 5 and chart_metric_agg in ("SUM", "COUNT"))
            chart_kind = "doughnut" if can_donut else ("bar" if c_idx == 3 and len(vals) > 5 else "col")
            accent_cycle = ["primary_mid", "accent_3", "accent_4", "accent_1"]
            chart_specs.append({
                "kind": chart_kind,
                "title": f"{chart_metric_lbl} by {_shorten(cat_col, 22)}",
                "x_rng": f"I{s_s}:I{s_e}",
                "y_rng": f"K{s_s}:K{s_e}",
                "cat_col": cat_col,
                "accent_key": accent_cycle[c_idx % len(accent_cycle)],
            })

    # Optional Date Trend (YYYY-MM)
    trend_spec: dict[str, Any] | None = None
    if period_col_name and period_col_name in col_ranges:
        p_vals = sorted([v for v in df[period_col_name].dropna().unique().tolist() if v != "(No Date)"])
        if 2 <= len(p_vals) <= 36:
            pr = col_ranges[period_col_name]
            t_s, t_e = write_tbl(
                [period_col_name, "Count", chart_metric_lbl],
                [
                    [pv, f"=COUNTIFS({filt},{pr},I{cur+1+i})", cat_metric_expr(pr, f"I{cur+1+i}")]
                    for i, pv in enumerate(p_vals)
                ],
            )
            ws_calc.range(f"K{t_s}:K{t_e}").number_format = chart_metric_fmt
            trend_spec = {
                "kind": "line",
                "title": f"{chart_metric_lbl} Trend Over Time",
                "x_rng": f"I{t_s}:I{t_e}",
                "y_rng": f"K{t_s}:K{t_e}",
            }

    # --- 3. Populate Dashboard Sheet ---
    api = ws_dash.api
    ws_dash.api.Activate()
    win = ws_dash.api.Parent.Windows(1)
    win.DisplayGridlines = False
    win.Zoom = 100

    off = 3 if (use_slicers and active_filters) else 0
    max_r = 68 + off
    ws_dash.range(f"A1:R{max_r}").color = surface
    ws_dash.range(f"A1:R{max_r}").font.name = font_name
    ws_dash.range("A:A").column_width = 2.0
    ws_dash.range("B:J").column_width = 10.2
    ws_dash.range("K:P").column_width = 10.6
    ws_dash.range("Q:Q").column_width = 14.0
    ws_dash.range("R:R").column_width = 2.0

    ws_dash.range("1:1").row_height = 10
    ws_dash.range("2:2").row_height = 38
    ws_dash.range("3:3").row_height = 24
    ws_dash.range("4:4").row_height = 8
    if off:
        for rr in range(5, 10):
            ws_dash.range(f"{rr}:{rr}").row_height = 24
        ws_dash.range("10:10").row_height = 10
    else:
        ws_dash.range("5:5").row_height = 15
        ws_dash.range("6:6").row_height = 25
        ws_dash.range("7:7").row_height = 10

    kpi_r = 8 + off
    sec1_r = 12 + off
    c1_t, c1_b = 13 + off, 24 + off
    c2_t, c2_b = 26 + off, 37 + off
    sec2_r = 39 + off
    c3_t, c3_b = 40 + off, 54 + off
    note_r = 56 + off

    ws_dash.range(f"{kpi_r}:{kpi_r}").row_height = 18
    ws_dash.range(f"{kpi_r+1}:{kpi_r+1}").row_height = 35
    ws_dash.range(f"{kpi_r+2}:{kpi_r+2}").row_height = 17
    ws_dash.range(f"{kpi_r+3}:{kpi_r+3}").row_height = 12
    ws_dash.range(f"{sec1_r}:{sec1_r}").row_height = 22
    for rr in list(range(c1_t, c1_b + 1)) + list(range(c2_t, c2_b + 1)):
        ws_dash.range(f"{rr}:{rr}").row_height = 17.5
    ws_dash.range(f"{c1_b+1}:{c1_b+1}").row_height = 10
    ws_dash.range(f"{c2_b+1}:{c2_b+1}").row_height = 10
    ws_dash.range(f"{sec2_r}:{sec2_r}").row_height = 22
    for rr in range(c3_t, c3_b + 1):
        ws_dash.range(f"{rr}:{rr}").row_height = 18.5
    ws_dash.range(f"{c3_b+1}:{c3_b+1}").row_height = 10
    ws_dash.range(f"{note_r}:{note_r}").row_height = 30
    ws_dash.range(f"{note_r+1}:{note_r+1}").row_height = 10

    # Hero title banner (user's exact title!)
    ws_dash.range("B2:Q2").merge()
    ws_dash.range("B2").value = plan.title
    ws_dash.range("B2:Q2").color = primary
    ws_dash.range("B2").font.size = 20
    ws_dash.range("B2").font.bold = True
    ws_dash.range("B2").font.color = (255, 255, 255)
    ws_dash.range("B2").api.VerticalAlignment = -4108
    ws_dash.range("B2").api.IndentLevel = 1
    tb_bot = ws_dash.range("B2:Q2").api.Borders(9)
    tb_bot.LineStyle = 1
    tb_bot.Weight = 4
    tb_bot.Color = _bgr_int(theme["accent_3"])

    ws_dash.range("B3:Q3").merge()
    ws_dash.range("B3").formula = f"={cs}!$B$13"
    ws_dash.range("B3:Q3").color = note_bg
    ws_dash.range("B3").font.size = 11
    ws_dash.range("B3").font.bold = True
    ws_dash.range("B3").font.color = primary
    ws_dash.range("B3").api.VerticalAlignment = -4108
    ws_dash.range("B3").api.IndentLevel = 1

    # Slicers or Dropdowns
    if use_slicers and tbl_obj is not None and active_filters:
        sl_style = base._ensure_slicer_style(wb, "HRDashSlicerStyle", theme)
        spans = [("B", "E"), ("F", "I"), ("J", "M"), ("N", "Q")]
        for i, fcol in enumerate(active_filters[:4]):
            c_s, c_e = spans[i]
            left_pt = ws_dash.range(f"{c_s}5").left
            top_pt = ws_dash.range(f"{c_s}5").top
            right_edge = ws_dash.range(f"{c_e}5").left + ws_dash.range(f"{c_e}5").width
            gap = 0.0 if i == len(active_filters[:4]) - 1 else 6.0
            n_uniq = 2 if fcol == "dup_label" else int(df[fcol].dropna().nunique())
            ncols = 1 if n_uniq <= 4 else (2 if n_uniq <= 8 else 3)
            sc = wb.api.SlicerCaches.Add2(tbl_obj, fcol)
            caption = "Duplicate Rows" if fcol == "dup_label" else _shorten(fcol, 22)
            sl = sc.Slicers.Add(
                SlicerDestination=ws_dash.api,
                Name=f"Slicer_UD_{i+1}",
                Caption=caption,
                Top=top_pt,
                Left=left_pt,
                Width=right_edge - left_pt - gap,
                Height=ws_dash.range("5:9").height,
            )
            sl.NumberOfColumns = ncols
            sl.DisplayHeader = True
            sl.RowHeight = 18.0
            try:
                sl.Style = sl_style
            except Exception:
                pass
    elif not use_slicers and active_filters:
        spans = [("B", "E"), ("F", "I"), ("J", "M"), ("N", "Q")]
        for i, fcol in enumerate(active_filters[:4]):
            c_s, c_e = spans[i]
            lbl = "DUPLICATE ROWS" if fcol == "dup_label" else _shorten(fcol, 22).upper()
            ws_dash.range(f"{c_s}5:{c_e}5").merge()
            ws_dash.range(f"{c_s}5").value = lbl
            ws_dash.range(f"{c_s}5").font.size = 8.5
            ws_dash.range(f"{c_s}5").font.bold = True
            ws_dash.range(f"{c_s}5").font.color = text_muted
            ws_dash.range(f"{c_s}6:{c_e}6").merge()
            ws_dash.range(f"{c_s}6:{c_e}6").color = filter_bg
            base._apply_com_box_border(ws_dash.range(f"{c_s}6:{c_e}6"), _bgr_int(theme["primary_mid"]))
            ws_dash.range(f"{c_s}6").value = "All"
            ws_dash.range(f"{c_s}6").font.bold = True
            ltr = get_column_letter(4 + i)
            cnt_opts = 3 if fcol == "dup_label" else (1 + len(_top_values_for_category(df, fcol, max_items=40)))
            dv = ws_dash.range(f"{c_s}6").api.Validation
            dv.Delete()
            dv.Add(Type=3, AlertStyle=1, Operator=1, Formula1=f"={cs}!${ltr}$2:${ltr}${cnt_opts+1}")

    # 4 Headline KPI Cards
    card_spans = [("B", "E"), ("F", "I"), ("J", "M"), ("N", "Q")]
    acc_keys = ["accent_1", "accent_2", "accent_3", "accent_4"]
    for i, (lbl, _fml, nfmt, cap) in enumerate(kpi_defs):
        c1, c2 = card_spans[i]
        acc_hex = theme[acc_keys[i]]
        rng = ws_dash.range(f"{c1}{kpi_r}:{c2}{kpi_r+2}")
        rng.color = card_bg
        base._apply_com_box_border(rng, border_bgr, top_bgr=_bgr_int(acc_hex))
        ws_dash.range(f"{c1}{kpi_r}:{c2}{kpi_r}").merge()
        ws_dash.range(f"{c1}{kpi_r+1}:{c2}{kpi_r+1}").merge()
        ws_dash.range(f"{c1}{kpi_r+2}:{c2}{kpi_r+2}").merge()
        ws_dash.range(f"{c1}{kpi_r}").value = lbl
        ws_dash.range(f"{c1}{kpi_r}").font.size = 8.5
        ws_dash.range(f"{c1}{kpi_r}").font.bold = True
        ws_dash.range(f"{c1}{kpi_r}").font.color = text_muted
        ws_dash.range(f"{c1}{kpi_r}").api.VerticalAlignment = -4107
        ws_dash.range(f"{c1}{kpi_r}").api.IndentLevel = 1

        c_v = ws_dash.range(f"{c1}{kpi_r+1}")
        c_v.formula = f"={cs}!$B${8+i}"
        c_v.number_format = nfmt
        c_v.font.size = 21
        c_v.font.bold = True
        c_v.font.color = _rgb_int(acc_hex) if i == 0 else primary
        c_v.api.VerticalAlignment = -4108
        c_v.api.IndentLevel = 1

        c_cap = ws_dash.range(f"{c1}{kpi_r+2}")
        c_cap.formula = cap if str(cap).startswith("=") else f'="{cap}"'
        c_cap.font.size = 8.5
        c_cap.font.color = text_muted
        c_cap.api.VerticalAlignment = -4160
        c_cap.api.IndentLevel = 1

    def heading(row: int, txt: str) -> None:
        rng = ws_dash.range(f"B{row}:Q{row}")
        rng.merge()
        c = ws_dash.range(f"B{row}")
        c.value = txt
        c.font.size = 11
        c.font.bold = True
        c.font.color = primary
        c.api.VerticalAlignment = -4108
        bot = rng.api.Borders(9)
        bot.LineStyle = 1
        bot.Weight = 3
        bot.Color = primary_bgr

    def geom(cs_l: str, ce_l: str, rs: int, re_: int, gap: float = 0.0) -> tuple[float, float, float, float]:
        lp = ws_dash.range(f"{cs_l}{rs}").left
        tp = ws_dash.range(f"{cs_l}{rs}").top
        rp = ws_dash.range(f"{ce_l}{rs}").left + ws_dash.range(f"{ce_l}{rs}").width
        bp = ws_dash.range(f"{cs_l}{re_}").top + ws_dash.range(f"{cs_l}{re_}").height
        return lp, tp, rp - lp - gap, bp - tp

    def add_chart(spec: dict[str, Any], box: tuple[float, float, float, float]) -> None:
        co = api.ChartObjects().Add(*box)
        ch = co.Chart
        kind = spec["kind"]
        accent_hex = theme.get(spec.get("accent_key", "primary_mid"), theme["primary_mid"])
        accent_bgr = _bgr_int(accent_hex)
        slice_palette = [
            theme["primary"], theme["primary_mid"], theme["accent_3"],
            theme["accent_4"], theme["accent_1"],
        ]

        if kind == "bar":
            ch.ChartType = 57  # xlBarClustered
        elif kind == "line":
            ch.ChartType = 65  # xlLineMarkers
        elif kind == "doughnut":
            ch.ChartType = -4120  # xlDoughnut
        else:
            ch.ChartType = 51  # xlColumnClustered

        ch.HasLegend = (kind == "doughnut")
        ser = ch.SeriesCollection().NewSeries()
        ser.Name = spec["title"]
        ser.XValues = ws_calc.range(spec["x_rng"]).api
        ser.Values = ws_calc.range(spec["y_rng"]).api

        if kind == "doughnut":
            try:
                ch.ChartGroups(1).DoughnutHoleSize = 55
            except Exception:
                pass
            for pt_idx in range(1, ser.Points().Count + 1):
                try:
                    pt = ser.Points(pt_idx)
                    pt.Format.Fill.Solid()
                    pt.Format.Fill.ForeColor.RGB = _bgr_int(slice_palette[(pt_idx - 1) % len(slice_palette)])
                    pt.Format.Line.ForeColor.RGB = _bgr_int("FFFFFF")
                    pt.Format.Line.Weight = 1.5
                except Exception:
                    pass
            ser.HasDataLabels = True
            dls = ser.DataLabels()
            dls.ShowPercentage = True
            dls.ShowValue = False
            dls.Font.Name = font_name
            dls.Font.Size = 8
            dls.Font.Bold = True
            dls.Font.Color = _bgr_int("FFFFFF")
            ch.Legend.Position = -4107  # xlBottom
            ch.Legend.IncludeInLayout = True
            ch.Legend.Font.Name = font_name
            ch.Legend.Font.Size = 8
            base._style_com_chart(co, theme, spec["title"], is_scatter=True)
            # Remove axes gridlines for doughnut
            for ax_id in (1, 2):
                try:
                    ch.Axes(ax_id).Delete()
                except Exception:
                    pass
            return

        if kind == "line":
            ser.Format.Line.ForeColor.RGB = bar_bgr
            ser.Format.Line.Weight = 2.5
            ser.MarkerStyle = 8
            ser.MarkerSize = 6
            ser.MarkerBackgroundColor = _bgr_int(theme["accent_3"])
            ser.MarkerForegroundColor = _bgr_int(theme["accent_3"])
        else:
            ser.Format.Fill.Solid()
            ser.Format.Fill.ForeColor.RGB = accent_bgr
            ser.Format.Line.Visible = False
            ch.ChartGroups(1).GapWidth = 60 if kind == "bar" else 75
        ser.HasDataLabels = (kind != "line")
        if kind != "line":
            dls = ser.DataLabels()
            dls.NumberFormat = chart_metric_fmt
            dls.Font.Name = font_name
            dls.Font.Size = 8
            dls.Font.Bold = True
            dls.Font.Color = _bgr_int(theme["text_dark"])
        base._style_com_chart(co, theme, spec["title"], is_scatter=False)
        ch.Axes(2).MinimumScale = 0
        ch.Axes(2).TickLabels.NumberFormat = chart_axis_fmt

    # --- Section 1: Key Breakdowns (2x2 grid) ---
    heading(sec1_r, "KEY BREAKDOWNS")
    grid_boxes = [
        geom("B", "I", c1_t, c1_b, gap=8.0),
        geom("J", "Q", c1_t, c1_b),
        geom("B", "I", c2_t, c2_b, gap=8.0),
        geom("J", "Q", c2_t, c2_b),
    ]
    for i, sp in enumerate(chart_specs[:4]):
        add_chart(sp, grid_boxes[i])

    # Horizontal page break between Page 1 and Page 2
    api.HPageBreaks.Add(Before=ws_dash.range(f"A{sec2_r}").api)

    # --- Section 2: Trend / Top Summary Table ---
    heading(sec2_r, "TRENDS & SUMMARY TABLE")
    if trend_spec:
        add_chart(trend_spec, geom("B", "J", c3_t, c3_b, gap=10.0))
        tbl_c_start, tbl_c_end = "K", "Q"
    else:
        tbl_c_start, tbl_c_end = "B", "Q"

    # Live Summary Table for Primary Category (sorted highest first!)
    prim_spec = next((s for s in chart_specs if s.get("is_primary_table")), None)
    if prim_spec:
        s_s = prim_spec["table_start"]
        s_e = prim_spec["table_end"]
        cat_label = _shorten(prim_spec["cat_col"], 22)
        show_rows = min(12, s_e - s_s + 1)

        if tbl_c_start == "K":
            c_lbl_s, c_lbl_e, c_cnt, c_shr, c_met = "K", "N", "O", "P", "Q"
        else:
            c_lbl_s, c_lbl_e, c_cnt, c_shr, c_met = "B", "K", "L", "M", "Q"

        ws_dash.range(f"{c_lbl_s}{c3_t}:{c_lbl_e}{c3_t}").merge()
        ws_dash.range(f"{c_lbl_s}{c3_t}").value = cat_label
        ws_dash.range(f"{c_cnt}{c3_t}").value = "Count"
        ws_dash.range(f"{c_shr}{c3_t}").value = "Share"
        ws_dash.range(f"{c_met}{c3_t}").value = _shorten(chart_metric_lbl, 14)
        hdr_rng = ws_dash.range(f"{c_lbl_s}{c3_t}:{c_met}{c3_t}")
        hdr_rng.color = primary
        hdr_rng.font.color = (255, 255, 255)
        hdr_rng.font.bold = True
        hdr_rng.font.size = 9
        hdr_rng.api.VerticalAlignment = -4108
        ws_dash.range(f"{c_lbl_s}{c3_t}").api.IndentLevel = 1
        ws_dash.range(f"{c_cnt}{c3_t}:{c_met}{c3_t}").api.HorizontalAlignment = -4152

        # Read descending (Rank 1 = row s_e down to Rank show_rows)
        for idx in range(show_rows):
            src_r = s_e - idx
            dst_r = c3_t + 1 + idx
            ws_dash.range(f"{c_lbl_s}{dst_r}:{c_lbl_e}{dst_r}").merge()
            ws_dash.range(f"{c_lbl_s}{dst_r}").formula = f"={cs}!$J${src_r}"
            ws_dash.range(f"{c_cnt}{dst_r}").formula = f"={cs}!$K${src_r}"
            ws_dash.range(f"{c_shr}{dst_r}").formula = f"={cs}!$L${src_r}"
            ws_dash.range(f"{c_met}{dst_r}").formula = f"={cs}!$M${src_r}"
            row_r = ws_dash.range(f"{c_lbl_s}{dst_r}:{c_met}{dst_r}")
            row_r.color = card_bg if idx % 2 == 0 else (248, 250, 252)
            row_r.font.size = 8.5
            row_r.api.VerticalAlignment = -4108
            ws_dash.range(f"{c_lbl_s}{dst_r}").api.IndentLevel = 1
            ws_dash.range(f"{c_lbl_s}{dst_r}").font.bold = True
            ws_dash.range(f"{c_cnt}{dst_r}").number_format = "#,##0"
            ws_dash.range(f"{c_shr}{dst_r}").number_format = "0.0%"
            ws_dash.range(f"{c_met}{dst_r}").number_format = chart_metric_fmt
            ws_dash.range(f"{c_cnt}{dst_r}:{c_met}{dst_r}").api.HorizontalAlignment = -4152
            base._apply_com_box_border(row_r, border_bgr)

    # --- Data Quality Note Banner ---
    note_rng = ws_dash.range(f"B{note_r}:Q{note_r}")
    note_rng.merge()
    note_rng.color = note_bg
    base._apply_com_box_border(note_rng, border_bgr, left_bgr=primary_bgr)
    nc = ws_dash.range(f"B{note_r}")
    nc.formula = (
        f'="Data note (source sheet: {profile.sheet_name}): "&TEXT({cs}!$B$15,"#,##0")'
        f'&" total rows  |  "&TEXT({cs}!$B$16,"#,##0")&" exact duplicate rows  |  "'
        f'&TEXT({cs}!$B$18,"#,##0")&" blank cells across "&{len(df.columns)}&" columns."'
    )
    nc.font.size = 9.0
    nc.font.color = text_dark
    nc.api.VerticalAlignment = -4108
    nc.api.IndentLevel = 1

    # Landscape print setup
    ps = api.PageSetup
    ps.Orientation = 2
    ps.PaperSize = 1
    ps.Zoom = False
    ps.FitToPagesWide = 1
    ps.FitToPagesTall = False
    ps.LeftMargin = 22
    ps.RightMargin = 22
    ps.TopMargin = 22
    ps.BottomMargin = 22
    ps.CenterHorizontally = True
    ps.PrintArea = f"B2:Q{note_r}"


def _build_universal_openpyxl(
    input_path: Path,
    output_path: Path,
    df: pd.DataFrame,
    dup_flags: pd.Series,
    period_col_name: str | None,
    profile: SheetProfile,
    plan: DashboardPlan,
    theme: dict[str, Any],
) -> None:
    """Portable pure-openpyxl builder (data-validation dropdowns, works without Excel installed)."""
    wb = openpyxl.load_workbook(input_path)
    for name in list(wb.sheetnames):
        if name.strip().lower() in {"dashboard", "dash_calc", "dash_data"}:
            del wb[name]

    ws_dash = wb.create_sheet("Dashboard", index=0)
    ws_calc = wb.create_sheet("Dash_Calc", index=1)
    ws_data = wb.create_sheet("Dash_Data", index=2)

    font_name = theme["font_family"]
    hdr_fill = PatternFill(start_color=theme["primary"], end_color=theme["primary"], fill_type="solid")
    hdr_font = Font(name=font_name, size=10, bold=True, color="FFFFFF")

    data_cols = list(df.columns)
    all_headers = data_cols + ["is_duplicate", "dup_label"]
    ws_data.append(all_headers)
    for c in range(1, len(all_headers) + 1):
        cell = ws_data.cell(row=1, column=c)
        cell.fill = hdr_fill
        cell.font = hdr_font

    dup_list = dup_flags.tolist()
    for i, raw_row in enumerate(df.itertuples(index=False, name=None)):
        dv = int(dup_list[i])
        ws_data.append([_excel_safe_val(v) for v in raw_row] + [dv, "Duplicate" if dv == 1 else "Unique"])

    last_row = len(df) + 1
    ws_data.freeze_panes = "A2"
    ws_data.auto_filter.ref = f"A1:{get_column_letter(len(all_headers))}{last_row}"

    ds = "'Dash_Data'"
    cs = "'Dash_Calc'"
    col_ranges = {cname: f"{ds}!${get_column_letter(i+1)}$2:${get_column_letter(i+1)}${last_row}" for i, cname in enumerate(all_headers)}
    dd_dup = col_ranges["is_duplicate"]

    active_filters = [c for c in plan.slicer_cols if c in col_ranges][:4]
    if len(active_filters) < 4 and profile.duplicate_count > 0:
        active_filters.append("dup_label")

    crit_parts: list[str] = []
    dd_cells = ["$B$6", "$F$6", "$J$6", "$N$6"]
    ws_calc["A1"] = "Filter Column"
    ws_calc["B1"] = "Criterion"
    for i, fcol in enumerate(active_filters):
        is_num = pd.api.types.is_numeric_dtype(df[fcol]) if fcol in df.columns else False
        all_tok = '">=-1E+99"' if is_num else '"<>"'
        ws_calc.cell(row=2 + i, column=1, value=fcol)
        ws_calc.cell(row=2 + i, column=2, value=f'=IF(\'Dashboard\'!{dd_cells[i]}="All",{all_tok},\'Dashboard\'!{dd_cells[i]})')
        crit_parts.append(f"{col_ranges[fcol]},$B${2+i}")
        ltr = get_column_letter(4 + i)
        opts = ["All", "Unique", "Duplicate"] if fcol == "dup_label" else (["All"] + _top_values_for_category(df, fcol, 40))
        ws_calc.cell(row=1, column=4 + i, value=fcol)
        for j, v in enumerate(opts, start=2):
            ws_calc.cell(row=j, column=4 + i, value=v)

    filt = ",".join(crit_parts) if crit_parts else f"{dd_dup},\">=0\""

    # KPIs
    kpi_defs = [("TOTAL RECORDS", f"=COUNTIFS({filt})", "#,##0")]
    for m_col, m_agg in [(plan.primary_measure, plan.primary_agg), (plan.secondary_measure, plan.secondary_agg), (plan.tertiary_measure, plan.tertiary_agg)]:
        if m_col and m_col in col_ranges:
            lbl = f"{'AVG' if m_agg == 'AVERAGE' else 'TOTAL'} {_shorten(m_col, 20).upper()}"
            kpi_defs.append((lbl, _metric_formula_expr(m_col, m_agg, col_ranges, filt), _metric_num_fmt(m_col, profile, m_agg)))
        else:
            kpi_defs.append(("UNIQUE ROWS", f"=COUNTIFS({filt},{dd_dup},0)", "#,##0"))
    ws_calc["A7"] = "KPI"
    ws_calc["B7"] = "Value"
    for i, (lbl, fml, nfmt) in enumerate(kpi_defs[:4]):
        ws_calc.cell(row=8 + i, column=1, value=lbl)
        c = ws_calc.cell(row=8 + i, column=2, value=fml)
        c.number_format = nfmt
    ws_calc["A13"] = "Subtitle"
    ws_calc["B13"] = f'=IF(B8=0,"No rows match the current filters","Showing "&TEXT(B8,"#,##0")&" of "&TEXT(B15,"#,##0")&" records ("&TEXT(IF(B15=0,0,B8/B15),"0.0%")&")")'
    ws_calc["A15"] = "All Rows"
    ws_calc["B15"] = f"=COUNT({dd_dup})"
    ws_calc["A16"] = "Duplicate Rows"
    ws_calc["B16"] = f"=SUM({dd_dup})"
    ws_calc["A18"] = "Missing Cells"
    ws_calc["B18"] = profile.missing_cells

    chart_metric_col = plan.primary_measure if (plan.primary_measure and plan.primary_measure in col_ranges) else None
    chart_metric_agg = plan.primary_agg if chart_metric_col else "COUNT"
    chart_metric_fmt = _metric_num_fmt(chart_metric_col, profile, chart_metric_agg) if chart_metric_col else "#,##0"
    chart_metric_lbl = f"{'Avg' if chart_metric_agg == 'AVERAGE' else 'Total'} {_shorten(chart_metric_col, 20)}" if chart_metric_col else "Records"

    def cat_metric(cr: str, key_c: str) -> str:
        if not chart_metric_col:
            return f"=COUNTIFS({filt},{cr},{key_c})"
        mr = col_ranges[chart_metric_col]
        if chart_metric_agg == "AVERAGE":
            return f'=IFERROR(AVERAGEIFS({mr},{filt},{cr},{key_c}),0)'
        if chart_metric_agg == "COUNT":
            return f'=COUNTIFS({filt},{cr},{key_c},{mr},"<>")'
        return f"=SUMIFS({mr},{filt},{cr},{key_c})"

    # Summary tables & charts
    ws_dash.views.sheetView[0].showGridLines = False
    ws_dash.column_dimensions["A"].width = 2.0
    for c_idx in range(2, 18):
        ws_dash.column_dimensions[get_column_letter(c_idx)].width = 10.2
    ws_dash.column_dimensions["R"].width = 2.0

    bg = PatternFill(start_color=theme["surface"], end_color=theme["surface"], fill_type="solid")
    for r in range(1, 45):
        for c in range(1, 19):
            ws_dash.cell(row=r, column=c).fill = bg

    ws_dash.merge_cells("B2:Q2")
    ws_dash["B2"] = plan.title
    ws_dash["B2"].font = Font(name=font_name, size=18, bold=True, color="FFFFFF")
    ws_dash["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c in range(2, 18):
        ws_dash.cell(row=2, column=c).fill = hdr_fill
    ws_dash.row_dimensions[2].height = 36

    ws_dash.merge_cells("B3:Q3")
    ws_dash["B3"] = f"={cs}!$B$13"
    ws_dash["B3"].font = Font(name=font_name, size=11, bold=True, color=theme["primary"])
    ws_dash["B3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c in range(2, 18):
        ws_dash.cell(row=3, column=c).fill = PatternFill(start_color=theme["note_bg"], end_color=theme["note_bg"], fill_type="solid")
    ws_dash.row_dimensions[3].height = 22

    # Dropdown filters
    spans = [(2, 5), (6, 9), (10, 13), (14, 17)]
    for i, fcol in enumerate(active_filters[:4]):
        c_s, c_e = spans[i]
        ws_dash.merge_cells(start_row=5, start_column=c_s, end_row=5, end_column=c_e)
        lc = ws_dash.cell(row=5, column=c_s, value="DUPLICATE ROWS" if fcol == "dup_label" else _shorten(fcol, 22).upper())
        lc.font = Font(name=font_name, size=8.5, bold=True, color=theme["text_muted"])
        base._style_merged_box(ws_dash, 6, c_s, 6, c_e, fill_hex=theme["filter_bg"], border_color=theme["primary_mid"])
        vc = ws_dash.cell(row=6, column=c_s, value="All")
        vc.font = Font(name=font_name, size=10, bold=True, color=theme["text_dark"])
        ltr = get_column_letter(4 + i)
        cnt = 3 if fcol == "dup_label" else (1 + len(_top_values_for_category(df, fcol, 40)))
        dv = DataValidation(type="list", formula1=f"={cs}!${ltr}$2:${ltr}${cnt+1}", allow_blank=False)
        dv.showDropDown = False
        ws_dash.add_data_validation(dv)
        dv.add(vc)
    ws_dash.row_dimensions[6].height = 24

    # KPI cards
    acc_keys = ["accent_1", "accent_2", "accent_3", "accent_4"]
    for i, (lbl, _fml, nfmt) in enumerate(kpi_defs[:4]):
        c_s, c_e = spans[i]
        acc = theme[acc_keys[i]]
        card_f = PatternFill(start_color=theme["card_bg"], end_color=theme["card_bg"], fill_type="solid")
        thin = Side(style="thin", color=theme["border"])
        top_s = Side(style="thick", color=acc)
        for rr in range(8, 11):
            for cc in range(c_s, c_e + 1):
                cell = ws_dash.cell(row=rr, column=cc)
                cell.fill = card_f
                cell.border = Border(top=top_s if rr == 8 else Side(style=None), bottom=thin if rr == 10 else Side(style=None), left=thin if cc == c_s else Side(style=None), right=thin if cc == c_e else Side(style=None))
        ws_dash.merge_cells(start_row=8, start_column=c_s, end_row=8, end_column=c_e)
        ws_dash.merge_cells(start_row=9, start_column=c_s, end_row=9, end_column=c_e)
        ws_dash.merge_cells(start_row=10, start_column=c_s, end_row=10, end_column=c_e)
        ws_dash.cell(row=8, column=c_s, value=lbl).font = Font(name=font_name, size=8.5, bold=True, color=theme["text_muted"])
        val_c = ws_dash.cell(row=9, column=c_s, value=f"={cs}!$B${8+i}")
        val_c.font = Font(name=font_name, size=20, bold=True, color=acc if i == 0 else theme["primary"])
        val_c.number_format = nfmt
    ws_dash.row_dimensions[9].height = 34

    # Up to 4 native openpyxl charts with creative variety (Ranked Bar + Doughnut + Accent Columns)
    from openpyxl.chart import DoughnutChart
    from openpyxl.chart.series import DataPoint

    cur = 1
    anchors = ["B13", "J13", "B26", "J26"]
    accent_cycle = ["primary_mid", "accent_3", "accent_4", "accent_1"]
    slice_palette = [theme["primary"], theme["primary_mid"], theme["accent_3"], theme["accent_4"], theme["accent_1"]]
    for i, cat_col in enumerate([c for c in plan.chart_categories if c in col_ranges][:4]):
        vals = _top_values_for_category(df, cat_col, max_items=12)
        if not vals:
            continue
        cr = col_ranges[cat_col]
        ws_calc.cell(row=cur, column=9, value=cat_col)
        ws_calc.cell(row=cur, column=10, value=chart_metric_lbl)
        s_r = cur + 1
        for off_i, v in enumerate(vals):
            rr = s_r + off_i
            ws_calc.cell(row=rr, column=9, value=v)
            c_v = ws_calc.cell(row=rr, column=10, value=cat_metric(cr, f"I{rr}"))
            c_v.number_format = chart_metric_fmt
        e_r = s_r + len(vals) - 1
        cur = e_r + 3

        data_ref = Reference(ws_calc, min_col=10, min_row=s_r - 1, max_row=e_r)
        cats_ref = Reference(ws_calc, min_col=9, min_row=s_r, max_row=e_r)
        use_donut = (i == 1 and 2 <= len(vals) <= 5 and chart_metric_agg in ("SUM", "COUNT"))
        if use_donut:
            ch = DoughnutChart()
            ch.holeSize = 55
            ch.title = f"{chart_metric_lbl} by {_shorten(cat_col, 22)}"
            ch.title.overlay = False
            ch.add_data(data_ref, titles_from_data=True)
            ch.set_categories(cats_ref)
            ch.series[0].data_points = [
                DataPoint(idx=idx_pt) for idx_pt in range(len(vals))
            ]
            for idx_pt, dp in enumerate(ch.series[0].data_points):
                dp.graphicalProperties.solidFill = slice_palette[idx_pt % len(slice_palette)]
            ch.series[0].dLbls = DataLabelList()
            ch.series[0].dLbls.showPercent = True
            ch.series[0].dLbls.showVal = False
            ch.legend.position = "b"
        else:
            ch = BarChart()
            ch.type = "bar" if i == 0 else "col"
            ch.legend = None
            ch.title = f"{chart_metric_lbl} by {_shorten(cat_col, 22)}"
            ch.title.overlay = False
            ch.add_data(data_ref, titles_from_data=True)
            ch.set_categories(cats_ref)
            ch.series[0].graphicalProperties.solidFill = theme[accent_cycle[i % len(accent_cycle)]]
            ch.series[0].dLbls = DataLabelList()
            ch.series[0].dLbls.showVal = True
            ch.series[0].dLbls.numFmt = chart_metric_fmt
            ch.y_axis.scaling.min = 0
        ch.width = 15.6
        ch.height = 7.2
        ws_dash.add_chart(ch, anchors[i])

    ws_dash.page_setup.orientation = "landscape"
    ws_dash.sheet_properties.pageSetUpPr.fitToPage = True
    ws_dash.page_setup.fitToWidth = 1
    ws_dash.page_setup.fitToHeight = 0
    ws_dash.sheet_properties.tabColor = theme["primary"]
    ws_calc.sheet_properties.tabColor = theme["primary_mid"]
    ws_data.sheet_properties.tabColor = "94A3B8"
    for idx, s in enumerate(wb.worksheets):
        s.sheet_view.tabSelected = (idx == 0)
    wb.active = 0

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    wb.close()

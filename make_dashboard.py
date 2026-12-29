#!/usr/bin/env python3
"""Add a native, formula-driven HR attrition dashboard to an Excel workbook.

Usage:
    python make_dashboard.py                # process all .xlsx files in input/
    python make_dashboard.py --watch        # watch input/ and process new files
    python make_dashboard.py --config path  # use a custom config.yaml
"""

from __future__ import annotations

import argparse
import logging
import os
import posixpath
import re
import shutil
import sys
import time
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import openpyxl
import yaml
from openpyxl.chart import BarChart, Reference, ScatterChart, Series
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.marker import Marker
from openpyxl.chart.text import RichText
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import CharacterProperties, Font as DrawingFont, Paragraph, ParagraphProperties, RichTextProperties
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.pagebreak import Break

# Optional watchdog import (only required for --watch mode)
try:
    from watchdog.events import FileSystemEventHandler
    from watchdog.observers import Observer
except ImportError:  # pragma: no cover - handled gracefully when --watch runs
    FileSystemEventHandler = object  # type: ignore[assignment,misc]
    Observer = None  # type: ignore[assignment]

LOG = logging.getLogger("hr_dashboard")

CANONICAL_COLUMNS = [
    "satisfaction_level",
    "last_evaluation",
    "number_project",
    "average_monthly_hours",
    "time_spend_company",
    "work_accident",
    "left",
    "promotion_last_5years",
    "department",
    "salary",
]

NUMERIC_COLUMNS = {
    "satisfaction_level",
    "last_evaluation",
    "number_project",
    "average_monthly_hours",
    "time_spend_company",
    "work_accident",
    "left",
    "promotion_last_5years",
}

INTEGER_COLUMNS = {
    "number_project",
    "time_spend_company",
    "work_accident",
    "left",
    "promotion_last_5years",
}

# XML namespaces inside .xlsx archives
_NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NS_REL_DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_REL_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"


class DashboardError(Exception):
    """Base user-facing error for dashboard generation."""


class MissingColumnError(DashboardError):
    """Raised when no sheet contains all required columns."""


class ProtectedWorkbookError(DashboardError):
    """Raised when openpyxl would lose objects and Excel/xlwings is unavailable."""


@dataclass
class InspectionResult:
    has_protected_objects: bool
    issues: list[str] = field(default_factory=list)


@dataclass
class PreparedData:
    source_sheet: str
    header_map: dict[str, str]
    rows: list[dict[str, Any]]
    departments: list[str]
    salaries: list[str]
    projects: list[int | float]
    years: list[int | float]
    repeated_count: int
    leaver_count: int


@dataclass
class TableRange:
    start_row: int
    end_row: int
    cat_col: int
    val_col: int
    total_col: int | None = None
    leaver_col: int | None = None


@dataclass
class CalcRefs:
    """Tracks exact cell addresses on Dash_Calc so Dashboard & formulas stay synced."""

    data_last_row: int
    # Criteria cells
    crit_dept: str
    crit_salary: str
    crit_years: str
    crit_repeated: str
    # Cut-off cells
    cut_underused_proj: str
    cut_underused_eval: str
    cut_burned_proj: str
    cut_burned_sat: str
    cut_high_sat: str
    cut_high_eval: str
    # Dropdown list ranges (sheet-qualified)
    dd_dept_range: str
    dd_salary_range: str
    dd_years_range: str
    dd_repeated_range: str
    # KPI cells
    kpi_total: str
    kpi_leavers: str
    kpi_stayers: str
    kpi_rate: str
    kpi_sat_leavers: str
    kpi_sat_stayers: str
    kpi_hrs_leavers: str
    kpi_hrs_stayers: str
    subtitle_formula_cell: str
    # Unfiltered data quality cells
    dq_all_rows: str
    dq_rep_rows: str
    dq_uniq_rows: str
    dq_attr_all: str
    dq_attr_uniq: str
    # Chart summary tables
    tbl_projects: TableRange
    tbl_hours: TableRange
    tbl_satisfaction: TableRange
    tbl_years: TableRange
    tbl_dept_sorted: TableRange
    tbl_salary: TableRange
    tbl_promotion: TableRange
    # Types of leavers table (row bounds for the 4 types + total row)
    leaver_types_start_row: int
    leaver_types_end_row: int
    leaver_types_total_row: int
    leaver_types_label_col: int
    leaver_types_leavers_col: int
    leaver_types_share_col: int
    leaver_types_current_col: int
    leaver_types_rate_col: int
    # Scatter XY series: list of (label, x_col, y_col, start_row, end_row)
    scatter_series: list[tuple[str, int, int, int, int]]


# ---------------------------------------------------------------------------
# Config & Header Matching
# ---------------------------------------------------------------------------


def load_config(config_path: Path) -> dict[str, Any]:
    with config_path.open("r", encoding="utf-8") as fh:
        cfg = yaml.safe_load(fh)
    if not isinstance(cfg, dict):
        raise DashboardError(f"Invalid config file: {config_path}")
    return cfg


def normalize_header(value: Any) -> str:
    """Normalize header text ignoring case, spaces, and underscores."""
    if value is None:
        return ""
    return re.sub(r"[\s_]+", "", str(value).strip().lower())


def build_alias_map(config: dict[str, Any]) -> dict[str, str]:
    alias_map: dict[str, str] = {}
    for canonical, aliases in config["header_aliases"].items():
        alias_map[normalize_header(canonical)] = canonical
        for alias in aliases:
            alias_map[normalize_header(alias)] = canonical
    return alias_map


def get_generated_sheet_names(config: dict[str, Any]) -> tuple[str, str, str]:
    sheets = config["sheets"]
    return str(sheets["dashboard"]), str(sheets["calc"]), str(sheets["data"])


# ---------------------------------------------------------------------------
# Zip-Level Object Protection Inspection
# ---------------------------------------------------------------------------


def _resolve_target(base_xml_path: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    base_dir = posixpath.dirname(base_xml_path)
    return posixpath.normpath(posixpath.join(base_dir, target))


def _rels_path_for(xml_path: str) -> str:
    directory, filename = posixpath.split(xml_path)
    return posixpath.join(directory, "_rels", f"{filename}.rels")


def _parse_rels(zf: zipfile.ZipFile, xml_path: str) -> list[tuple[str, str, str]]:
    """Return list of (rId, rel_type, resolved_target) for a part XML path."""
    rp = _rels_path_for(xml_path)
    if rp not in zf.namelist():
        return []
    root = ET.fromstring(zf.read(rp))
    rels: list[tuple[str, str, str]] = []
    for rel in root.findall(f"{{{_NS_REL_PKG}}}Relationship"):
        rid = rel.attrib.get("Id", "")
        rtype = rel.attrib.get("Type", "")
        target = rel.attrib.get("Target", "")
        mode = rel.attrib.get("TargetMode", "")
        if mode.lower() == "external" or not target:
            continue
        rels.append((rid, rtype, _resolve_target(xml_path, target)))
    return rels


def _collect_nested_parts(zf: zipfile.ZipFile, start_part: str, visited: set[str]) -> set[str]:
    """Collect parts referenced by a drawing/chart part (to ignore our own generated assets)."""
    if start_part in visited or start_part not in zf.namelist():
        return set()
    visited.add(start_part)
    found = {start_part}
    for _, _, target in _parse_rels(zf, start_part):
        if target in zf.namelist():
            found.add(target)
            found.update(_collect_nested_parts(zf, target, visited))
    return found


def inspect_workbook_objects(xlsx_path: Path, generated_names: set[str]) -> InspectionResult:
    """Check if original (non-generated) sheets contain charts, images, pivots, or macros."""
    issues: list[str] = []
    gen_lower = {name.strip().lower() for name in generated_names}

    if not zipfile.is_zipfile(xlsx_path):
        raise DashboardError(f"File is not a valid Excel .xlsx archive: {xlsx_path.name}")

    with zipfile.ZipFile(xlsx_path, "r") as zf:
        names = set(zf.namelist())

        # 1. Macros / VBA
        if any(n.lower().endswith("vbaproject.bin") for n in names):
            issues.append("VBA macros (vbaProject.bin)")
        elif "[Content_Types].xml" in names:
            ct_text = zf.read("[Content_Types].xml").decode("utf-8", errors="ignore").lower()
            if "macroenabled" in ct_text or "vbaproject" in ct_text:
                issues.append("VBA macros (macro-enabled content type)")

        # 2. Parse workbook sheets & map to sheet XML paths
        wb_xml = "xl/workbook.xml"
        generated_owned_parts: set[str] = set()
        original_sheets: list[tuple[str, str]] = []

        if wb_xml in names:
            wb_rels = {rid: target for rid, _, target in _parse_rels(zf, wb_xml)}
            wb_root = ET.fromstring(zf.read(wb_xml))
            for sheet_el in wb_root.findall(f".//{{{_NS_MAIN}}}sheet"):
                sname = sheet_el.attrib.get("name", "")
                rid = sheet_el.attrib.get(f"{{{_NS_REL_DOC}}}id", "")
                spath = wb_rels.get(rid, "")
                if not spath:
                    continue
                if sname.strip().lower() in gen_lower:
                    # Track everything belonging to previously generated sheets
                    generated_owned_parts.update(_collect_nested_parts(zf, spath, set()))
                else:
                    original_sheets.append((sname, spath))

        # 3. Inspect every original sheet's relationships
        for sname, spath in original_sheets:
            rels = _parse_rels(zf, spath)
            has_chart = False
            has_drawing = False
            has_pivot = False
            has_control = False
            for _, rtype, target in rels:
                rtl = rtype.lower()
                tl = target.lower()
                if rtl.endswith("/chart") or "/charts/" in tl:
                    has_chart = True
                elif rtl.endswith("/drawing") or "/drawings/" in tl:
                    # Check if drawing embeds charts/images/shapes
                    sub_rels = _parse_rels(zf, target)
                    if any("/chart" in sr[1].lower() or "/charts/" in sr[2].lower() for sr in sub_rels):
                        has_chart = True
                    if any("/image" in sr[1].lower() or "/media/" in sr[2].lower() for sr in sub_rels):
                        has_drawing = True
                    else:
                        has_drawing = True
                elif rtl.endswith("/image") or "/media/" in tl:
                    has_drawing = True
                elif rtl.endswith("/pivottable") or "/pivottables/" in tl:
                    has_pivot = True
                elif any(tok in rtl for tok in ("/slicer", "/timeline", "/control", "/oleobject")):
                    has_control = True

            if has_chart:
                issues.append(f"chart(s) on sheet '{sname}'")
            if has_drawing:
                issues.append(f"image(s)/drawing(s) on sheet '{sname}'")
            if has_pivot:
                issues.append(f"pivot table(s) on sheet '{sname}'")
            if has_control:
                issues.append(f"form control(s)/slicer(s) on sheet '{sname}'")

        # 4. Catch unreferenced workbook-level pivot caches, charts, media, or slicers
        leftover_pivots = [
            n for n in names if n.startswith("xl/pivotTables/") or n.startswith("xl/pivotCache/")
        ]
        if leftover_pivots and not any("pivot" in i.lower() for i in issues):
            issues.append("pivot table cache(s)")

        leftover_media = [
            n for n in names if n.startswith("xl/media/") and n not in generated_owned_parts
        ]
        if leftover_media and not any("image(s)" in i.lower() for i in issues):
            issues.append("embedded image(s) in workbook")

        leftover_charts = [
            n for n in names if n.startswith("xl/charts/") and n not in generated_owned_parts
        ]
        if leftover_charts and not any("chart(s)" in i.lower() for i in issues):
            issues.append("chart(s) in workbook")

        leftover_slicers = [
            n for n in names
            if (n.startswith("xl/slicers/") or n.startswith("xl/timelines/"))
            and n not in generated_owned_parts
        ]
        if leftover_slicers and not any("slicer" in i.lower() for i in issues):
            issues.append("slicer(s)/timeline(s) in workbook")

    # Deduplicate while preserving order
    deduped = list(dict.fromkeys(issues))
    return InspectionResult(has_protected_objects=bool(deduped), issues=deduped)


def is_excel_available() -> bool:
    """Return True if xlwings is installed and Excel can be launched."""
    try:
        import xlwings as xw  # noqa: F401
    except Exception:
        return False
    try:
        app = xw.App(visible=False, add_book=False)
        app.quit()
        return True
    except Exception:
        return False


# ---------------------------------------------------------------------------
# Employee Sheet Detection & Data Preparation
# ---------------------------------------------------------------------------


def _is_blank(val: Any) -> bool:
    return val is None or (isinstance(val, str) and val.strip() == "")


def _to_number(val: Any, col_name: str, row_num: int, sheet_name: str) -> int | float:
    if isinstance(val, bool):
        return int(val)
    if isinstance(val, (int, float)):
        num = float(val)
    elif isinstance(val, str):
        cleaned = val.strip().replace(",", "")
        if cleaned == "":
            raise DashboardError(
                f"Blank value in required column '{col_name}' at row {row_num} of sheet '{sheet_name}'."
            )
        try:
            num = float(cleaned)
        except ValueError as exc:
            raise DashboardError(
                f"Non-numeric value '{val}' in column '{col_name}' at row {row_num} of sheet '{sheet_name}'."
            ) from exc
    else:
        raise DashboardError(
            f"Unsupported value '{val}' in column '{col_name}' at row {row_num} of sheet '{sheet_name}'."
        )
    if col_name in INTEGER_COLUMNS and num.is_integer():
        return int(num)
    if num.is_integer() and col_name == "average_monthly_hours":
        return int(num)
    return num


def _classify_leaver_type(row: dict[str, Any], rules: dict[str, Any]) -> str:
    proj = row["number_project"]
    sat = row["satisfaction_level"]
    ev = row["last_evaluation"]

    u = rules["underused"]
    if proj == u["exact_projects"] and ev <= u["max_evaluation"]:
        return str(u["label"])

    b = rules["burned_out"]
    if proj >= b["min_projects"] and sat <= b["max_satisfaction"]:
        return str(b["label"])

    s = rules["satisfied_high_performer"]
    if sat >= s["min_satisfaction"] and ev >= s["min_evaluation"]:
        return str(s["label"])

    return str(rules["other"]["label"])


def _order_salaries(values: set[str], preferred: list[str]) -> list[str]:
    pref_rank = {str(p).strip().lower(): idx for idx, p in enumerate(preferred)}
    return sorted(values, key=lambda v: (pref_rank.get(v.strip().lower(), len(pref_rank)), v.lower()))


def detect_and_prepare_data(xlsx_path: Path, config: dict[str, Any]) -> PreparedData:
    """Find the employee sheet by headers (largest match), clean rows, flag repeats."""
    alias_map = build_alias_map(config)
    dash_name, calc_name, data_name = get_generated_sheet_names(config)
    generated_lower = {dash_name.lower(), calc_name.lower(), data_name.lower()}
    required = list(config["header_aliases"].keys())

    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    try:
        candidates: list[tuple[int, str, int, dict[str, int], dict[str, str]]] = []
        partial_matches: list[tuple[int, str, list[str]]] = []

        for sname in wb.sheetnames:
            if sname.strip().lower() in generated_lower:
                continue
            ws = wb[sname]

            # Find header row within top 5 rows
            header_row_idx = None
            header_vals: list[Any] = []
            for r_idx, row_vals in enumerate(ws.iter_rows(min_row=1, max_row=5, values_only=True), start=1):
                if any(not _is_blank(v) for v in row_vals):
                    header_row_idx = r_idx
                    header_vals = list(row_vals)
                    break

            if header_row_idx is None:
                continue

            col_idx_map: dict[str, int] = {}
            orig_header_map: dict[str, str] = {}
            for c_idx, raw_h in enumerate(header_vals):
                norm = normalize_header(raw_h)
                if norm in alias_map:
                    canon = alias_map[norm]
                    if canon not in col_idx_map:
                        col_idx_map[canon] = c_idx
                        orig_header_map[canon] = str(raw_h).strip()

            missing = [col for col in required if col not in col_idx_map]
            if missing:
                partial_matches.append((len(missing), sname, missing))
                continue

            # Count non-empty data rows across the matched columns
            matched_indices = list(col_idx_map.values())
            row_count = 0
            for r_vals in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
                if any(idx < len(r_vals) and not _is_blank(r_vals[idx]) for idx in matched_indices):
                    row_count += 1

            candidates.append((row_count, sname, header_row_idx, col_idx_map, orig_header_map))

        if not candidates:
            if partial_matches:
                partial_matches.sort(key=lambda item: item[0])
                _, best_sheet, missing_cols = partial_matches[0]
                raise MissingColumnError(
                    f"No sheet in '{xlsx_path.name}' contains all required columns. "
                    f"Closest match is sheet '{best_sheet}', missing: {', '.join(missing_cols)}."
                )
            raise MissingColumnError(
                f"No readable sheets with employee data found in '{xlsx_path.name}'. "
                f"Required columns: {', '.join(required)}."
            )

        # Pick matching sheet with the most employee rows
        candidates.sort(key=lambda item: item[0], reverse=True)
        row_count, chosen_sheet, header_row_idx, col_idx_map, orig_header_map = candidates[0]
        if row_count == 0:
            raise DashboardError(
                f"Sheet '{chosen_sheet}' matches required headers but has no employee rows."
            )

        LOG.info("Selected employee sheet '%s' (%s rows).", chosen_sheet, f"{row_count:,}")

        ws = wb[chosen_sheet]
        rows: list[dict[str, Any]] = []
        seen: set[tuple[Any, ...]] = set()
        repeated_count = 0
        leaver_count = 0
        dept_set: set[str] = set()
        sal_set: set[str] = set()
        proj_set: set[int | float] = set()
        year_set: set[int | float] = set()
        matched_indices = list(col_idx_map.values())

        for excel_row_num, r_vals in enumerate(
            ws.iter_rows(min_row=header_row_idx + 1, values_only=True), start=header_row_idx + 1
        ):
            if not any(idx < len(r_vals) and not _is_blank(r_vals[idx]) for idx in matched_indices):
                continue

            record: dict[str, Any] = {}
            for canon in CANONICAL_COLUMNS:
                c_idx = col_idx_map[canon]
                raw_val = r_vals[c_idx] if c_idx < len(r_vals) else None
                if canon in NUMERIC_COLUMNS:
                    record[canon] = _to_number(raw_val, canon, excel_row_num, chosen_sheet)
                else:
                    if _is_blank(raw_val):
                        raise DashboardError(
                            f"Blank value in required column '{canon}' at row {excel_row_num} of sheet '{chosen_sheet}'."
                        )
                    record[canon] = str(raw_val).strip()

            if record["left"] not in (0, 1):
                raise DashboardError(
                    f"Column 'left' must contain only 0 or 1; found '{record['left']}' at row {excel_row_num}."
                )

            # Duplicate check across all 10 cleaned original columns
            key = tuple(
                round(float(record[c]), 10) if c in NUMERIC_COLUMNS else record[c]
                for c in CANONICAL_COLUMNS
            )
            if key in seen:
                record["repeated"] = 1
                repeated_count += 1
            else:
                seen.add(key)
                record["repeated"] = 0

            record["leaver_type"] = _classify_leaver_type(record, config["leaver_types"])
            if record["left"] == 1:
                leaver_count += 1

            dept_set.add(record["department"])
            sal_set.add(record["salary"])
            proj_set.add(record["number_project"])
            year_set.add(record["time_spend_company"])
            rows.append(record)

    finally:
        wb.close()

    return PreparedData(
        source_sheet=chosen_sheet,
        header_map=orig_header_map,
        rows=rows,
        departments=sorted(dept_set, key=lambda s: s.lower()),
        salaries=_order_salaries(sal_set, config.get("salary_preferred_order", [])),
        projects=sorted(proj_set),
        years=sorted(year_set),
        repeated_count=repeated_count,
        leaver_count=leaver_count,
    )


# ---------------------------------------------------------------------------
# Formula Helpers (Excel 2007+ / LibreOffice compatible — zero M365 functions)
# ---------------------------------------------------------------------------


def _quote_sheet(name: str) -> str:
    escaped = name.replace("'", "''")
    return f"'{escaped}'"


def _band_criteria(band: dict[str, Any]) -> tuple[str, str]:
    """Build exact COUNTIFS criterion strings for a numeric band."""
    lo = band.get("min")
    hi = band.get("max")
    lo_inc = bool(band.get("min_inclusive", True))
    hi_inc = bool(band.get("max_inclusive", True))
    parts: list[str] = []
    if lo is not None:
        op = ">=" if lo_inc else ">"
        parts.append(f'"{op}{lo}"')
    if hi is not None:
        op = "<=" if hi_inc else "<"
        parts.append(f'"{op}{hi}"')
    return (parts[0] if len(parts) > 0 else "", parts[1] if len(parts) > 1 else "")


# ---------------------------------------------------------------------------
# openpyxl Builder (Dashboard, Dash_Calc, Dash_Data)
# ---------------------------------------------------------------------------


def _make_fill(hex_color: str) -> PatternFill:
    return PatternFill(start_color=hex_color, end_color=hex_color, fill_type="solid")


def _make_thin_border(color: str = "CBD5E1") -> Border:
    side = Side(style="thin", color=color)
    return Border(left=side, right=side, top=side, bottom=side)


def _style_chart_common(chart: Any, theme: dict[str, Any], title: str) -> None:
    """Apply clean, flat, readable styling to any openpyxl chart."""
    font_name = theme["font_family"]
    chart.title = title
    chart.title.overlay = False  # Always reserve space above plot area so data labels never touch title
    chart.title.tx.rich.p[0].pPr = ParagraphProperties(
        defRPr=CharacterProperties(
            sz=1100,
            b=True,
            solidFill=theme["text_dark"],
            latin=DrawingFont(typeface=font_name),
        )
    )
    chart.roundedCorners = False
    # Clean white background with subtle border
    chart.graphical_properties = openpyxl.chart.shapes.GraphicalProperties(
        solidFill=theme["card_bg"],
        ln=LineProperties(solidFill=theme["border"], w=9525),
    )
    chart.style = 2


def _set_axis_font(axis: Any, font_name: str, color: str, size_pt: int = 9) -> None:
    axis.txPr = RichText(
        bodyPr=RichTextProperties(),
        p=[
            Paragraph(
                pPr=ParagraphProperties(
                    defRPr=CharacterProperties(
                        sz=size_pt * 100,
                        solidFill=color,
                        latin=DrawingFont(typeface=font_name),
                    )
                ),
                endParaRPr=CharacterProperties(lang="en-US"),
            )
        ],
    )


def _build_column_chart(
    title: str,
    calc_ws: Any,
    tbl: TableRange,
    theme: dict[str, Any],
    pct_format: str = "0.0%",
    num_fmt_labels: str = "0%",
    width_cm: float = 13.5,
    height_cm: float = 6.8,
) -> BarChart:
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.overlap = 0
    chart.legend = None
    _style_chart_common(chart, theme, title)

    data_ref = Reference(calc_ws, min_col=tbl.val_col, min_row=tbl.start_row - 1, max_row=tbl.end_row)
    cats_ref = Reference(calc_ws, min_col=tbl.cat_col, min_row=tbl.start_row, max_row=tbl.end_row)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)

    series = chart.series[0]
    series.graphicalProperties.solidFill = theme.get("primary_mid", theme["primary"])
    series.graphicalProperties.line.noFill = True
    chart.gapWidth = 75

    # Percentage data labels above bars
    series.dLbls = DataLabelList()
    series.dLbls.showVal = True
    series.dLbls.showCatName = False
    series.dLbls.showSerName = False
    series.dLbls.showPercent = False
    series.dLbls.showLegendKey = False
    series.dLbls.numFmt = num_fmt_labels
    series.dLbls.dLblPos = "outEnd"
    series.dLbls.txPr = RichText(
        bodyPr=RichTextProperties(),
        p=[
            Paragraph(
                pPr=ParagraphProperties(
                    defRPr=CharacterProperties(
                        sz=800,
                        b=True,
                        solidFill=theme["text_dark"],
                        latin=DrawingFont(typeface=theme["font_family"]),
                    )
                ),
                endParaRPr=CharacterProperties(lang="en-US"),
            )
        ],
    )

    chart.y_axis.number_format = pct_format
    chart.y_axis.scaling.min = 0
    chart.y_axis.majorGridlines = openpyxl.chart.axis.ChartLines()
    chart.y_axis.majorGridlines.graphicalProperties = openpyxl.chart.shapes.GraphicalProperties(
        ln=LineProperties(solidFill="E2E8F0", w=6350)
    )
    chart.y_axis.graphicalProperties = openpyxl.chart.shapes.GraphicalProperties(
        ln=LineProperties(noFill=True)
    )
    chart.x_axis.graphicalProperties = openpyxl.chart.shapes.GraphicalProperties(
        ln=LineProperties(solidFill=theme["border"], w=9525)
    )
    chart.x_axis.tickLblPos = "low"
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.y_axis.majorTickMark = "none"
    chart.x_axis.majorTickMark = "none"
    _set_axis_font(chart.x_axis, theme["font_family"], theme["text_dark"], 8)
    _set_axis_font(chart.y_axis, theme["font_family"], theme["text_muted"], 8)

    chart.width = width_cm
    chart.height = height_cm
    return chart


def _build_dept_bar_chart(
    title: str,
    calc_ws: Any,
    tbl: TableRange,
    theme: dict[str, Any],
    width_cm: float = 15.0,
    height_cm: float = 8.3,
) -> BarChart:
    """Horizontal bar chart pointing at bottom-to-top ascending table so Rank #1 sits at the TOP left-to-right."""
    chart = BarChart()
    chart.type = "bar"
    chart.grouping = "clustered"
    chart.legend = None
    _style_chart_common(chart, theme, title)

    data_ref = Reference(calc_ws, min_col=tbl.val_col, min_row=tbl.start_row - 1, max_row=tbl.end_row)
    cats_ref = Reference(calc_ws, min_col=tbl.cat_col, min_row=tbl.start_row, max_row=tbl.end_row)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)

    series = chart.series[0]
    series.graphicalProperties.solidFill = theme.get("primary_mid", theme["primary"])
    series.graphicalProperties.line.noFill = True
    chart.gapWidth = 55

    series.dLbls = DataLabelList()
    series.dLbls.showVal = True
    series.dLbls.showCatName = False
    series.dLbls.showSerName = False
    series.dLbls.showPercent = False
    series.dLbls.showLegendKey = False
    series.dLbls.numFmt = "0.0%"
    series.dLbls.dLblPos = "outEnd"
    series.dLbls.txPr = RichText(
        bodyPr=RichTextProperties(),
        p=[
            Paragraph(
                pPr=ParagraphProperties(
                    defRPr=CharacterProperties(
                        sz=800,
                        b=True,
                        solidFill=theme["text_dark"],
                        latin=DrawingFont(typeface=theme["font_family"]),
                    )
                ),
                endParaRPr=CharacterProperties(lang="en-US"),
            )
        ],
    )

    # Standard minMax orientation with bottom value axis — zero inverted bars in Excel or LibreOffice
    chart.x_axis.scaling.orientation = "minMax"
    chart.x_axis.crosses = "autoZero"
    chart.x_axis.tickLblPos = "low"
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.y_axis.scaling.min = 0
    chart.y_axis.number_format = "0%"
    chart.y_axis.tickLblPos = "low"
    chart.y_axis.crosses = "autoZero"
    chart.y_axis.majorGridlines = openpyxl.chart.axis.ChartLines()
    chart.y_axis.majorGridlines.graphicalProperties = openpyxl.chart.shapes.GraphicalProperties(
        ln=LineProperties(solidFill="E2E8F0", w=6350)
    )
    chart.y_axis.graphicalProperties = openpyxl.chart.shapes.GraphicalProperties(
        ln=LineProperties(noFill=True)
    )
    chart.x_axis.graphicalProperties = openpyxl.chart.shapes.GraphicalProperties(
        ln=LineProperties(solidFill=theme["border"], w=9525)
    )
    chart.y_axis.majorTickMark = "none"
    chart.x_axis.majorTickMark = "none"
    _set_axis_font(chart.x_axis, theme["font_family"], theme["text_dark"], 8)
    _set_axis_font(chart.y_axis, theme["font_family"], theme["text_muted"], 8)

    chart.width = width_cm
    chart.height = height_cm
    return chart


def _build_scatter_chart(
    title: str,
    calc_ws: Any,
    scatter_series: list[tuple[str, int, int, int, int]],
    theme: dict[str, Any],
    width_cm: float = 15.2,
    height_cm: float = 7.8,
) -> ScatterChart:
    chart = ScatterChart()
    chart.scatterStyle = "marker"
    _style_chart_common(chart, theme, title)

    color_map = theme.get("scatter_colors", {})
    for label, x_col, y_col, s_row, e_row in scatter_series:
        if e_row < s_row:
            continue
        x_vals = Reference(calc_ws, min_col=x_col, min_row=s_row, max_row=e_row)
        y_vals = Reference(calc_ws, min_col=y_col, min_row=s_row, max_row=e_row)
        series = Series(y_vals, x_vals, title=label)
        color = color_map.get(label, theme["primary"])
        series.marker = Marker(symbol="circle", size=4)
        series.marker.graphicalProperties.solidFill = color
        series.marker.graphicalProperties.line.noFill = True
        series.graphicalProperties.line.noFill = True
        chart.series.append(series)

    chart.x_axis.title = "Satisfaction Level"
    chart.x_axis.title.overlay = False
    chart.x_axis.title.tx.rich.p[0].pPr = ParagraphProperties(
        defRPr=CharacterProperties(
            sz=850,
            b=True,
            solidFill=theme["text_muted"],
            latin=DrawingFont(typeface=theme["font_family"]),
        )
    )
    chart.y_axis.title = "Last Evaluation"
    chart.y_axis.title.overlay = False
    chart.y_axis.title.tx.rich.p[0].pPr = ParagraphProperties(
        defRPr=CharacterProperties(
            sz=850,
            b=True,
            solidFill=theme["text_muted"],
            latin=DrawingFont(typeface=theme["font_family"]),
        )
    )
    chart.x_axis.scaling.min = 0
    chart.x_axis.scaling.max = 1.0
    chart.y_axis.scaling.min = 0.3
    chart.y_axis.scaling.max = 1.0
    chart.x_axis.number_format = "0.0"
    chart.y_axis.number_format = "0.0"
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.x_axis.tickLblPos = "low"
    chart.y_axis.tickLblPos = "low"
    chart.x_axis.majorGridlines = openpyxl.chart.axis.ChartLines()
    chart.x_axis.majorGridlines.graphicalProperties = openpyxl.chart.shapes.GraphicalProperties(
        ln=LineProperties(solidFill="E2E8F0", w=6350)
    )
    y_grid = openpyxl.chart.axis.ChartLines()
    y_grid.graphicalProperties = openpyxl.chart.shapes.GraphicalProperties(
        ln=LineProperties(solidFill="E2E8F0", w=6350)
    )
    chart.y_axis.majorGridlines = y_grid
    _set_axis_font(chart.x_axis, theme["font_family"], theme["text_muted"], 8)
    _set_axis_font(chart.y_axis, theme["font_family"], theme["text_muted"], 8)

    chart.legend.position = "b"
    chart.legend.overlay = False
    chart.legend.txPr = RichText(
        bodyPr=RichTextProperties(),
        p=[
            Paragraph(
                pPr=ParagraphProperties(
                    defRPr=CharacterProperties(
                        sz=800,
                        solidFill=theme["text_dark"],
                        latin=DrawingFont(typeface=theme["font_family"]),
                    )
                ),
                endParaRPr=CharacterProperties(lang="en-US"),
            )
        ],
    )

    chart.width = width_cm
    chart.height = height_cm
    return chart


def _write_dash_data(ws: Any, data: PreparedData, calc_sheet_name: str, refs_cutoffs: dict[str, str], theme: dict[str, Any]) -> int:
    """Populate Dash_Data with cleaned rows, repeated flag, and leaver_type formula."""
    headers = CANONICAL_COLUMNS + ["repeated", "leaver_type"]
    hdr_fill = _make_fill(theme["primary"])
    hdr_font = Font(name=theme["font_family"], size=10, bold=True, color="FFFFFF")

    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 22

    cs = _quote_sheet(calc_sheet_name)
    u_proj = f"{cs}!{refs_cutoffs['underused_proj']}"
    u_eval = f"{cs}!{refs_cutoffs['underused_eval']}"
    b_proj = f"{cs}!{refs_cutoffs['burned_proj']}"
    b_sat = f"{cs}!{refs_cutoffs['burned_sat']}"
    h_sat = f"{cs}!{refs_cutoffs['high_sat']}"
    h_eval = f"{cs}!{refs_cutoffs['high_eval']}"

    u_lbl = refs_cutoffs["label_underused"]
    b_lbl = refs_cutoffs["label_burned"]
    h_lbl = refs_cutoffs["label_high"]
    o_lbl = refs_cutoffs["label_other"]

    for idx, rec in enumerate(data.rows, start=2):
        leaver_formula = (
            f'=IF(AND(C{idx}={u_proj},B{idx}<={u_eval}),"{u_lbl}",'
            f'IF(AND(C{idx}>={b_proj},A{idx}<={b_sat}),"{b_lbl}",'
            f'IF(AND(A{idx}>={h_sat},B{idx}>={h_eval}),"{h_lbl}","{o_lbl}")))'
        )
        ws.append([
            rec["satisfaction_level"],
            rec["last_evaluation"],
            rec["number_project"],
            rec["average_monthly_hours"],
            rec["time_spend_company"],
            rec["work_accident"],
            rec["left"],
            rec["promotion_last_5years"],
            rec["department"],
            rec["salary"],
            rec["repeated"],
            leaver_formula,
        ])

    last_row = len(data.rows) + 1

    # Number formatting
    col_widths = {
        1: 18, 2: 16, 3: 15, 4: 22, 5: 19, 6: 14,
        7: 8, 8: 22, 9: 16, 10: 12, 11: 11, 12: 26,
    }
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:L{last_row}"
    return last_row


def _write_dash_calc(
    ws: Any,
    data: PreparedData,
    config: dict[str, Any],
    dash_name: str,
    data_name: str,
) -> tuple[CalcRefs, dict[str, str]]:
    """Populate Dash_Calc with criteria, parameters, dynamic dropdown lists, tables & scatter data."""
    theme = config["theme"]
    calc_name = ws.title
    ds = _quote_sheet(data_name)
    dsh = _quote_sheet(dash_name)
    last_row = len(data.rows) + 1

    hdr_fill = _make_fill(theme["primary"])
    sub_fill = _make_fill(theme["primary_light"])
    hdr_font = Font(name=theme["font_family"], size=10, bold=True, color="FFFFFF")
    bold_font = Font(name=theme["font_family"], size=10, bold=True, color=theme["text_dark"])
    reg_font = Font(name=theme["font_family"], size=10, color=theme["text_dark"])

    def put_hdr(row: int, col: int, text: str) -> None:
        c = ws.cell(row=row, column=col, value=text)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center")

    # Data column ranges on Dash_Data
    dd_sat = f"{ds}!$A$2:$A${last_row}"
    dd_proj = f"{ds}!$C$2:$C${last_row}"
    dd_hrs = f"{ds}!$D$2:$D${last_row}"
    dd_yrs = f"{ds}!$E$2:$E${last_row}"
    dd_left = f"{ds}!$G$2:$G${last_row}"
    dd_promo = f"{ds}!$H$2:$H${last_row}"
    dd_dept = f"{ds}!$I$2:$I${last_row}"
    dd_sal = f"{ds}!$J$2:$J${last_row}"
    dd_rep = f"{ds}!$K$2:$K${last_row}"
    dd_type = f"{ds}!$L$2:$L${last_row}"

    # --- Block A: Resolved Filter Criteria (A1:B5) ---
    put_hdr(1, 1, "Filter Criteria")
    put_hdr(1, 2, "Criterion")
    filter_defs = [
        (2, "Department", f'=IF({dsh}!$B$6="All","<>",{dsh}!$B$6)'),
        (3, "Salary", f'=IF({dsh}!$F$6="All","<>",{dsh}!$F$6)'),
        (4, "Years at company", f'=IF({dsh}!$J$6="All",">=0",{dsh}!$J$6)'),
        (5, "Repeated rows", f'=IF({dsh}!$N$6="Count every row",">=0",0)'),
    ]
    for r, label, formula in filter_defs:
        ws.cell(row=r, column=1, value=label).font = reg_font
        ws.cell(row=r, column=2, value=formula).font = bold_font

    # --- Leaver Type Cut-offs from config.yaml (A7:B13) ---
    lt = config["leaver_types"]
    put_hdr(7, 1, "Leaver Type Cut-off")
    put_hdr(7, 2, "Value")
    cutoffs_rows = [
        (8, "Underused exact projects", lt["underused"]["exact_projects"]),
        (9, "Underused max evaluation", lt["underused"]["max_evaluation"]),
        (10, "Burned out min projects", lt["burned_out"]["min_projects"]),
        (11, "Burned out max satisfaction", lt["burned_out"]["max_satisfaction"]),
        (12, "High perf min satisfaction", lt["satisfied_high_performer"]["min_satisfaction"]),
        (13, "High perf min evaluation", lt["satisfied_high_performer"]["min_evaluation"]),
    ]
    for r, label, val in cutoffs_rows:
        ws.cell(row=r, column=1, value=label).font = reg_font
        ws.cell(row=r, column=2, value=val).font = reg_font

    refs_cutoffs = {
        "underused_proj": "$B$8",
        "underused_eval": "$B$9",
        "burned_proj": "$B$10",
        "burned_sat": "$B$11",
        "high_sat": "$B$12",
        "high_eval": "$B$13",
        "label_underused": str(lt["underused"]["label"]),
        "label_burned": str(lt["burned_out"]["label"]),
        "label_high": str(lt["satisfied_high_performer"]["label"]),
        "label_other": str(lt["other"]["label"]),
    }

    # Base filter args reused in every COUNTIFS / AVERAGEIFS
    filt = f"{dd_dept},$B$2,{dd_sal},$B$3,{dd_yrs},$B$4,{dd_rep},$B$5"

    # --- Block B: Headline KPIs (A15:B24) ---
    put_hdr(15, 1, "KPI Metric")
    put_hdr(15, 2, "Value")
    kpis = [
        (16, "Total Employees", f"=COUNTIFS({filt})", "#,##0"),
        (17, "Employees Who Left", f"=COUNTIFS({filt},{dd_left},1)", "#,##0"),
        (18, "Current Employees", "=B16-B17", "#,##0"),
        (19, "Attrition Rate", "=IF(B16=0,0,B17/B16)", "0.0%"),
        (20, "Avg Sat - Leavers", f'=IFERROR(AVERAGEIFS({dd_sat},{filt},{dd_left},1),"")', "0.00"),
        (21, "Avg Sat - Stayers", f'=IFERROR(AVERAGEIFS({dd_sat},{filt},{dd_left},0),"")', "0.00"),
        (22, "Avg Hours - Leavers", f'=IFERROR(AVERAGEIFS({dd_hrs},{filt},{dd_left},1),"")', "0.0"),
        (23, "Avg Hours - Stayers", f'=IFERROR(AVERAGEIFS({dd_hrs},{filt},{dd_left},0),"")', "0.0"),
        (
            24,
            "Subtitle Text",
            '=IF(B16=0,"No employees match the current filters",'
            'TEXT(B17,"#,##0")&" of "&TEXT(B16,"#,##0")&" employees left ("&TEXT(B19,"0.0%")&")")',
            "@",
        ),
    ]
    for r, label, formula, num_fmt in kpis:
        ws.cell(row=r, column=1, value=label).font = reg_font
        c = ws.cell(row=r, column=2, value=formula)
        c.font = bold_font
        c.number_format = num_fmt

    # --- Unfiltered Data Quality Summary (A26:B31) ---
    put_hdr(26, 1, "All Rows (Unfiltered)")
    put_hdr(26, 2, "Value")
    dq_rows = [
        (27, "Total Rows", f"=COUNT({dd_left})", "#,##0"),
        (28, "Repeated Rows", f"=SUM({dd_rep})", "#,##0"),
        (29, "Unique Rows", f"=COUNTIF({dd_rep},0)", "#,##0"),
        (30, "Attrition (all rows)", f"=IF(B27=0,0,COUNTIF({dd_left},1)/B27)", "0.0%"),
        (31, "Attrition (no repeats)", f"=IF(B29=0,0,COUNTIFS({dd_rep},0,{dd_left},1)/B29)", "0.0%"),
    ]
    for r, label, formula, num_fmt in dq_rows:
        ws.cell(row=r, column=1, value=label).font = reg_font
        c = ws.cell(row=r, column=2, value=formula)
        c.font = bold_font
        c.number_format = num_fmt

    # --- Dropdown Option Lists (Cols D:G) ---
    cs = _quote_sheet(calc_name)
    put_hdr(1, 4, "Departments")
    dept_opts = ["All"] + data.departments
    for i, val in enumerate(dept_opts, start=2):
        ws.cell(row=i, column=4, value=val).font = reg_font
    dd_dept_range = f"{cs}!$D$2:$D${len(dept_opts) + 1}"

    put_hdr(1, 5, "Salaries")
    sal_opts = ["All"] + data.salaries
    for i, val in enumerate(sal_opts, start=2):
        ws.cell(row=i, column=5, value=val).font = reg_font
    dd_salary_range = f"{cs}!$E$2:$E${len(sal_opts) + 1}"

    put_hdr(1, 6, "Years")
    yr_opts: list[Any] = ["All"] + data.years
    for i, val in enumerate(yr_opts, start=2):
        ws.cell(row=i, column=6, value=val).font = reg_font
    dd_years_range = f"{cs}!$F$2:$F${len(yr_opts) + 1}"

    put_hdr(1, 7, "Repeated Options")
    rep_opts = ["Count every row", "Leave out repeats"]
    for i, val in enumerate(rep_opts, start=2):
        ws.cell(row=i, column=7, value=val).font = reg_font
    dd_repeated_range = f"{cs}!$G$2:$G$3"

    # --- Block C: Stacked Summary Tables (Cols I:O) ---
    cur = 1

    # 1. Attrition by Projects
    put_hdr(cur, 9, "Projects")
    put_hdr(cur, 10, "Total")
    put_hdr(cur, 11, "Leavers")
    put_hdr(cur, 12, "Attrition Rate")
    p_start = cur + 1
    for offset, proj in enumerate(data.projects):
        r = p_start + offset
        ws.cell(row=r, column=9, value=proj).number_format = "0"
        ws.cell(row=r, column=10, value=f"=COUNTIFS({filt},{dd_proj},I{r})").number_format = "#,##0"
        ws.cell(row=r, column=11, value=f"=COUNTIFS({filt},{dd_proj},I{r},{dd_left},1)").number_format = "#,##0"
        ws.cell(row=r, column=12, value=f"=IF(J{r}=0,0,K{r}/J{r})").number_format = "0.0%"
    p_end = p_start + len(data.projects) - 1
    tbl_projects = TableRange(p_start, p_end, cat_col=9, val_col=12, total_col=10, leaver_col=11)
    cur = p_end + 3

    # 2. Attrition by Monthly Hours Bands
    put_hdr(cur, 9, "Hours Band")
    put_hdr(cur, 10, "Total")
    put_hdr(cur, 11, "Leavers")
    put_hdr(cur, 12, "Attrition Rate")
    h_start = cur + 1
    hours_bands = config["hours_bands"]
    for offset, band in enumerate(hours_bands):
        r = h_start + offset
        c1, c2 = _band_criteria(band)
        cond = f"{dd_hrs},{c1}" + (f",{dd_hrs},{c2}" if c2 else "")
        ws.cell(row=r, column=9, value=str(band["label"]))
        ws.cell(row=r, column=10, value=f"=COUNTIFS({filt},{cond})").number_format = "#,##0"
        ws.cell(row=r, column=11, value=f"=COUNTIFS({filt},{cond},{dd_left},1)").number_format = "#,##0"
        ws.cell(row=r, column=12, value=f"=IF(J{r}=0,0,K{r}/J{r})").number_format = "0.0%"
    h_end = h_start + len(hours_bands) - 1
    tbl_hours = TableRange(h_start, h_end, cat_col=9, val_col=12, total_col=10, leaver_col=11)
    cur = h_end + 3

    # 3. Attrition by Satisfaction Bands
    put_hdr(cur, 9, "Satisfaction Band")
    put_hdr(cur, 10, "Total")
    put_hdr(cur, 11, "Leavers")
    put_hdr(cur, 12, "Attrition Rate")
    s_start = cur + 1
    sat_bands = config["satisfaction_bands"]
    for offset, band in enumerate(sat_bands):
        r = s_start + offset
        c1, c2 = _band_criteria(band)
        cond = f"{dd_sat},{c1}" + (f",{dd_sat},{c2}" if c2 else "")
        ws.cell(row=r, column=9, value=str(band["label"]))
        ws.cell(row=r, column=10, value=f"=COUNTIFS({filt},{cond})").number_format = "#,##0"
        ws.cell(row=r, column=11, value=f"=COUNTIFS({filt},{cond},{dd_left},1)").number_format = "#,##0"
        ws.cell(row=r, column=12, value=f"=IF(J{r}=0,0,K{r}/J{r})").number_format = "0.0%"
    s_end = s_start + len(sat_bands) - 1
    tbl_satisfaction = TableRange(s_start, s_end, cat_col=9, val_col=12, total_col=10, leaver_col=11)
    cur = s_end + 3

    # 4. Attrition by Years at Company
    put_hdr(cur, 9, "Years at Company")
    put_hdr(cur, 10, "Total")
    put_hdr(cur, 11, "Leavers")
    put_hdr(cur, 12, "Attrition Rate")
    y_start = cur + 1
    for offset, yr in enumerate(data.years):
        r = y_start + offset
        ws.cell(row=r, column=9, value=yr).number_format = "0"
        ws.cell(row=r, column=10, value=f"=COUNTIFS({filt},{dd_yrs},I{r})").number_format = "#,##0"
        ws.cell(row=r, column=11, value=f"=COUNTIFS({filt},{dd_yrs},I{r},{dd_left},1)").number_format = "#,##0"
        ws.cell(row=r, column=12, value=f"=IF(J{r}=0,0,K{r}/J{r})").number_format = "0.0%"
    y_end = y_start + len(data.years) - 1
    tbl_years = TableRange(y_start, y_end, cat_col=9, val_col=12, total_col=10, leaver_col=11)
    cur = y_end + 3

    # 5. Attrition by Department (Unsorted I:M + Dynamically Sorted N:R? Put sorted right below!)
    put_hdr(cur, 9, "Department (Unsorted)")
    put_hdr(cur, 10, "Total")
    put_hdr(cur, 11, "Leavers")
    put_hdr(cur, 12, "Attrition Rate")
    put_hdr(cur, 13, "Sort Key")
    du_start = cur + 1
    for offset, dept in enumerate(data.departments):
        r = du_start + offset
        ws.cell(row=r, column=9, value=dept)
        ws.cell(row=r, column=10, value=f"=COUNTIFS({filt},{dd_dept},I{r})").number_format = "#,##0"
        ws.cell(row=r, column=11, value=f"=COUNTIFS({filt},{dd_dept},I{r},{dd_left},1)").number_format = "#,##0"
        ws.cell(row=r, column=12, value=f"=IF(J{r}=0,0,K{r}/J{r})").number_format = "0.0%"
        # Tie-breaker ensures LARGE() + MATCH() never duplicates a department row
        ws.cell(row=r, column=13, value=f"=IF(J{r}=0,-1,L{r})+ROW()*0.000000001")
    du_end = du_start + len(data.departments) - 1
    cur = du_end + 2

    put_hdr(cur, 9, "Rank")
    put_hdr(cur, 10, "Department")
    put_hdr(cur, 11, "Total")
    put_hdr(cur, 12, "Leavers")
    put_hdr(cur, 13, "Attrition Rate")
    ds_start = cur + 1
    dept_names_rng = f"$I${du_start}:$I${du_end}"
    dept_tot_rng = f"$J${du_start}:$J${du_end}"
    dept_lv_rng = f"$K${du_start}:$K${du_end}"
    dept_rate_rng = f"$L${du_start}:$L${du_end}"
    dept_key_rng = f"$M${du_start}:$M${du_end}"
    # Store ascending bottom-to-top (Rank N -> Rank 1) so horizontal bar chart shows highest at TOP
    # with standard left-to-right bars and bottom value axis across Excel & LibreOffice.
    n_depts = len(data.departments)
    for row_off in range(n_depts):
        rank = n_depts - row_off
        r = ds_start + row_off
        ws.cell(row=r, column=9, value=rank).number_format = "0"
        match_expr = f"MATCH(LARGE({dept_key_rng},I{r}),{dept_key_rng},0)"
        ws.cell(row=r, column=10, value=f"=INDEX({dept_names_rng},{match_expr})")
        ws.cell(row=r, column=11, value=f"=INDEX({dept_tot_rng},{match_expr})").number_format = "#,##0"
        ws.cell(row=r, column=12, value=f"=INDEX({dept_lv_rng},{match_expr})").number_format = "#,##0"
        ws.cell(row=r, column=13, value=f"=INDEX({dept_rate_rng},{match_expr})").number_format = "0.0%"
    ds_end = ds_start + n_depts - 1
    tbl_dept_sorted = TableRange(ds_start, ds_end, cat_col=10, val_col=13, total_col=11, leaver_col=12)
    cur = ds_end + 3

    # 6. Attrition by Salary
    put_hdr(cur, 9, "Salary")
    put_hdr(cur, 10, "Total")
    put_hdr(cur, 11, "Leavers")
    put_hdr(cur, 12, "Attrition Rate")
    sal_start = cur + 1
    for offset, sal in enumerate(data.salaries):
        r = sal_start + offset
        ws.cell(row=r, column=9, value=sal)
        ws.cell(row=r, column=10, value=f"=COUNTIFS({filt},{dd_sal},I{r})").number_format = "#,##0"
        ws.cell(row=r, column=11, value=f"=COUNTIFS({filt},{dd_sal},I{r},{dd_left},1)").number_format = "#,##0"
        ws.cell(row=r, column=12, value=f"=IF(J{r}=0,0,K{r}/J{r})").number_format = "0.0%"
    sal_end = sal_start + len(data.salaries) - 1
    tbl_salary = TableRange(sal_start, sal_end, cat_col=9, val_col=12, total_col=10, leaver_col=11)
    cur = sal_end + 3

    # 7. Attrition by Promotion
    put_hdr(cur, 9, "Promotion")
    put_hdr(cur, 10, "Total")
    put_hdr(cur, 11, "Leavers")
    put_hdr(cur, 12, "Attrition Rate")
    put_hdr(cur, 13, "Code")
    promo_defs = [("Not promoted", 0), ("Promoted", 1)]
    pr_start = cur + 1
    for offset, (label, code) in enumerate(promo_defs):
        r = pr_start + offset
        ws.cell(row=r, column=9, value=label)
        ws.cell(row=r, column=13, value=code).number_format = "0"
        ws.cell(row=r, column=10, value=f"=COUNTIFS({filt},{dd_promo},M{r})").number_format = "#,##0"
        ws.cell(row=r, column=11, value=f"=COUNTIFS({filt},{dd_promo},M{r},{dd_left},1)").number_format = "#,##0"
        ws.cell(row=r, column=12, value=f"=IF(J{r}=0,0,K{r}/J{r})").number_format = "0.0%"
    pr_end = pr_start + len(promo_defs) - 1
    tbl_promotion = TableRange(pr_start, pr_end, cat_col=9, val_col=12, total_col=10, leaver_col=11)
    cur = pr_end + 3

    # 8. Types of Leavers Summary Table (Cols I:M)
    type_labels = [
        str(lt["underused"]["label"]),
        str(lt["burned_out"]["label"]),
        str(lt["satisfied_high_performer"]["label"]),
        str(lt["other"]["label"]),
    ]
    put_hdr(cur, 9, "Leaver Type")
    put_hdr(cur, 10, "Leavers")
    put_hdr(cur, 11, "Share of Leavers")
    put_hdr(cur, 12, "Current (Same Pattern)")
    put_hdr(cur, 13, "Attrition Rate")
    lt_start = cur + 1
    lt_total = lt_start + len(type_labels)
    for offset, label in enumerate(type_labels):
        r = lt_start + offset
        ws.cell(row=r, column=9, value=label)
        ws.cell(row=r, column=10, value=f"=COUNTIFS({filt},{dd_type},I{r},{dd_left},1)").number_format = "#,##0"
        ws.cell(row=r, column=11, value=f"=IF($J${lt_total}=0,0,J{r}/$J${lt_total})").number_format = "0.0%"
        ws.cell(row=r, column=12, value=f"=COUNTIFS({filt},{dd_type},I{r},{dd_left},0)").number_format = "#,##0"
        ws.cell(row=r, column=13, value=f"=IF((J{r}+L{r})=0,0,J{r}/(J{r}+L{r}))").number_format = "0.0%"
    # Total row
    lt_end = lt_start + len(type_labels) - 1
    ws.cell(row=lt_total, column=9, value="Total").font = bold_font
    ws.cell(row=lt_total, column=10, value=f"=SUM(J{lt_start}:J{lt_end})").number_format = "#,##0"
    ws.cell(row=lt_total, column=11, value=f"=IF(J{lt_total}=0,0,SUM(K{lt_start}:K{lt_end}))").number_format = "0.0%"
    ws.cell(row=lt_total, column=12, value=f"=SUM(L{lt_start}:L{lt_end})").number_format = "#,##0"
    ws.cell(row=lt_total, column=13, value=f"=IF((J{lt_total}+L{lt_total})=0,0,J{lt_total}/(J{lt_total}+L{lt_total}))").number_format = "0.0%"
    for c_idx in range(9, 14):
        cell = ws.cell(row=lt_total, column=c_idx)
        cell.fill = sub_fill
        cell.font = bold_font

    # --- Block D: Scatter XY Series Data for ALL Leavers (Cols P:W) ---
    scatter_series: list[tuple[str, int, int, int, int]] = []
    scatter_col = 16  # Column P
    for label in type_labels:
        pts = [
            (r["satisfaction_level"], r["last_evaluation"])
            for r in data.rows
            if r["left"] == 1 and r["leaver_type"] == label
        ]
        put_hdr(1, scatter_col, f"{label} - Sat")
        put_hdr(1, scatter_col + 1, f"{label} - Eval")
        for idx, (sat_val, eval_val) in enumerate(pts, start=2):
            ws.cell(row=idx, column=scatter_col, value=sat_val).number_format = "0.00"
            ws.cell(row=idx, column=scatter_col + 1, value=eval_val).number_format = "0.00"
        scatter_series.append((label, scatter_col, scatter_col + 1, 2, 1 + len(pts)))
        scatter_col += 2

    # Column widths for readability when inspecting Dash_Calc
    widths = {
        1: 26, 2: 18, 3: 3, 4: 18, 5: 12, 6: 10, 7: 20, 8: 3,
        9: 24, 10: 16, 11: 14, 12: 20, 13: 16, 14: 3, 15: 3,
    }
    for c_idx, width in widths.items():
        ws.column_dimensions[get_column_letter(c_idx)].width = width
    for c_idx in range(16, scatter_col):
        ws.column_dimensions[get_column_letter(c_idx)].width = 16

    ws.freeze_panes = "A2"
    refs = CalcRefs(
        data_last_row=last_row,
        crit_dept="$B$2",
        crit_salary="$B$3",
        crit_years="$B$4",
        crit_repeated="$B$5",
        cut_underused_proj="$B$8",
        cut_underused_eval="$B$9",
        cut_burned_proj="$B$10",
        cut_burned_sat="$B$11",
        cut_high_sat="$B$12",
        cut_high_eval="$B$13",
        dd_dept_range=dd_dept_range,
        dd_salary_range=dd_salary_range,
        dd_years_range=dd_years_range,
        dd_repeated_range=dd_repeated_range,
        kpi_total=f"{cs}!$B$16",
        kpi_leavers=f"{cs}!$B$17",
        kpi_stayers=f"{cs}!$B$18",
        kpi_rate=f"{cs}!$B$19",
        kpi_sat_leavers=f"{cs}!$B$20",
        kpi_sat_stayers=f"{cs}!$B$21",
        kpi_hrs_leavers=f"{cs}!$B$22",
        kpi_hrs_stayers=f"{cs}!$B$23",
        subtitle_formula_cell=f"{cs}!$B$24",
        dq_all_rows=f"{cs}!$B$27",
        dq_rep_rows=f"{cs}!$B$28",
        dq_uniq_rows=f"{cs}!$B$29",
        dq_attr_all=f"{cs}!$B$30",
        dq_attr_uniq=f"{cs}!$B$31",
        tbl_projects=tbl_projects,
        tbl_hours=tbl_hours,
        tbl_satisfaction=tbl_satisfaction,
        tbl_years=tbl_years,
        tbl_dept_sorted=tbl_dept_sorted,
        tbl_salary=tbl_salary,
        tbl_promotion=tbl_promotion,
        leaver_types_start_row=lt_start,
        leaver_types_end_row=lt_end,
        leaver_types_total_row=lt_total,
        leaver_types_label_col=9,
        leaver_types_leavers_col=10,
        leaver_types_share_col=11,
        leaver_types_current_col=12,
        leaver_types_rate_col=13,
        scatter_series=scatter_series,
    )
    return refs, refs_cutoffs


def _style_merged_box(
    ws: Any,
    start_row: int,
    start_col: int,
    end_row: int,
    end_col: int,
    fill_hex: str | None = None,
    border_color: str = "CBD5E1",
    top_thick_color: str | None = None,
    left_thick_color: str | None = None,
) -> None:
    """Apply consistent outer border and fill across a merged or unmerged cell block."""
    if start_row != end_row or start_col != end_col:
        ws.merge_cells(start_row=start_row, start_column=start_col, end_row=end_row, end_column=end_col)
    fill = _make_fill(fill_hex) if fill_hex else None
    thin = Side(style="thin", color=border_color)
    top_side = Side(style="medium", color=top_thick_color) if top_thick_color else thin
    left_side = Side(style="thick", color=left_thick_color) if left_thick_color else thin
    for r in range(start_row, end_row + 1):
        for c in range(start_col, end_col + 1):
            cell = ws.cell(row=r, column=c)
            if fill is not None:
                cell.fill = fill
            cell.border = Border(
                top=top_side if r == start_row else Side(style=None),
                bottom=thin if r == end_row else Side(style=None),
                left=left_side if c == start_col else Side(style=None),
                right=thin if c == end_col else Side(style=None),
            )


def _write_dashboard(ws: Any, calc_ws: Any, refs: CalcRefs, config: dict[str, Any]) -> None:
    """Design the clean, executive-ready Dashboard sheet."""
    theme = config["theme"]
    font_name = theme["font_family"]
    cs = _quote_sheet(calc_ws.title)
    lt = config["leaver_types"]

    # Gridlines hidden, subtle background surface
    ws.views.sheetView[0].showGridLines = False
    ws.views.sheetView[0].zoomScale = 100

    # Column layout: A (spacer), B:Q (16 equal content cols), R (spacer)
    ws.column_dimensions["A"].width = 2.0
    for c_idx in range(2, 18):
        ws.column_dimensions[get_column_letter(c_idx)].width = 9.8
    # Give slight extra room to table numeric columns K:Q on Page 2? Keep balanced!
    ws.column_dimensions["K"].width = 10.2
    ws.column_dimensions["L"].width = 10.2
    ws.column_dimensions["M"].width = 10.2
    ws.column_dimensions["N"].width = 9.8
    ws.column_dimensions["O"].width = 9.8
    ws.column_dimensions["P"].width = 10.2
    ws.column_dimensions["Q"].width = 10.5
    ws.column_dimensions["R"].width = 2.0

    # Subtle page canvas background inside B1:Q74
    bg_fill = _make_fill(theme["surface"])
    for r in range(1, 75):
        for c in range(1, 19):
            ws.cell(row=r, column=c).fill = bg_fill

    # Row heights
    row_heights = {
        1: 10, 2: 34, 3: 22, 4: 8, 5: 15, 6: 25, 7: 10,
        8: 18, 9: 34, 10: 17, 11: 12, 12: 22,
        25: 10, 38: 8, 39: 22,
        40: 28, 41: 21, 42: 21, 43: 21, 44: 21, 45: 22, 46: 10,
        47: 18, 48: 17, 49: 17, 50: 17, 51: 17, 52: 10,
        55: 10, 56: 22, 71: 10, 72: 30, 73: 10,
    }
    for r in range(13, 25):
        row_heights[r] = 17
    for r in range(26, 38):
        row_heights[r] = 17
    for r in range(53, 55):
        row_heights[r] = 15
    for r in range(57, 71):
        row_heights[r] = 17.5
    for r, h in row_heights.items():
        ws.row_dimensions[r].height = h

    # --- Title Banner & Dynamic Subtitle ---
    ws.merge_cells("B2:Q2")
    title_cell = ws["B2"]
    title_cell.value = "HR Attrition Dashboard"
    title_cell.font = Font(name=font_name, size=18, bold=True, color="FFFFFF")
    title_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c in range(2, 18):
        ws.cell(row=2, column=c).fill = _make_fill(theme["primary"])

    ws.merge_cells("B3:Q3")
    sub_cell = ws["B3"]
    sub_cell.value = f"={refs.subtitle_formula_cell}"
    sub_cell.font = Font(name=font_name, size=11, bold=True, color=theme["primary"])
    sub_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c in range(2, 18):
        cell = ws.cell(row=3, column=c)
        cell.fill = _make_fill(theme["note_bg"])
        cell.border = Border(bottom=Side(style="thin", color=theme["border"]))

    # --- Filter Dropdown Bar (Rows 5–6) ---
    filters_ui = [
        (2, 5, "DEPARTMENT", "All", refs.dd_dept_range),
        (6, 9, "SALARY", "All", refs.dd_salary_range),
        (10, 13, "YEARS AT COMPANY", "All", refs.dd_years_range),
        (14, 17, "REPEATED ROWS", "Count every row", refs.dd_repeated_range),
    ]
    for c_start, c_end, label, default_val, list_range in filters_ui:
        ws.merge_cells(start_row=5, start_column=c_start, end_row=5, end_column=c_end)
        lbl_cell = ws.cell(row=5, column=c_start, value=label)
        lbl_cell.font = Font(name=font_name, size=8.5, bold=True, color=theme["text_muted"])
        lbl_cell.alignment = Alignment(horizontal="left", vertical="bottom", indent=1)

        _style_merged_box(ws, 6, c_start, 6, c_end, fill_hex=theme["filter_bg"], border_color=theme["primary_mid"])
        val_cell = ws.cell(row=6, column=c_start, value=default_val)
        val_cell.font = Font(name=font_name, size=10.5, bold=True, color=theme["text_dark"])
        val_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        dv = DataValidation(type="list", formula1=f"={list_range}", allow_blank=False)
        dv.showDropDown = False  # False ensures Excel displays the dropdown arrow
        dv.errorTitle = "Invalid selection"
        dv.error = "Please choose a value from the dropdown list."
        dv.promptTitle = label.title()
        dv.prompt = "Select a filter value to update the dashboard."
        ws.add_data_validation(dv)
        dv.add(val_cell)

    # --- Four Headline KPI Cards (Rows 8–10) ---
    cards = [
        (
            2, 5,
            "ATTRITION RATE",
            f"={refs.kpi_rate}",
            "0.0%",
            22,
            "Leavers ÷ total employees",
        ),
        (
            6, 9,
            "EMPLOYEES WHO LEFT",
            f"={refs.kpi_leavers}",
            "#,##0",
            22,
            f'="of "&TEXT({refs.kpi_total},"#,##0")&" employees"',
        ),
        (
            10, 13,
            "AVG SATISFACTION (L vs S)",
            f'=IF({refs.kpi_sat_leavers}="","—",TEXT({refs.kpi_sat_leavers},"0.00"))'
            f'&" vs "&IF({refs.kpi_sat_stayers}="","—",TEXT({refs.kpi_sat_stayers},"0.00"))',
            "@",
            17,
            "Leavers vs stayers (0–1 scale)",
        ),
        (
            14, 17,
            "AVG MONTHLY HOURS (L vs S)",
            f'=IF({refs.kpi_hrs_leavers}="","—",TEXT({refs.kpi_hrs_leavers},"0"))'
            f'&" vs "&IF({refs.kpi_hrs_stayers}="","—",TEXT({refs.kpi_hrs_stayers},"0"))',
            "@",
            17,
            "Leavers vs stayers (hours/mo)",
        ),
    ]
    card_accents = [
        theme.get("accent_coral", theme["primary"]),
        theme["primary"],
        theme.get("accent_teal", theme["primary_mid"]),
        theme.get("accent_indigo", theme["primary"]),
    ]
    for card_idx, (c_start, c_end, label, formula, num_fmt, val_size, caption) in enumerate(cards):
        # Card background + vibrant top accent bar
        accent_hex = card_accents[card_idx % len(card_accents)]
        card_fill = _make_fill(theme["card_bg"])
        thin = Side(style="thin", color=theme["border"])
        top_acc = Side(style="thick", color=accent_hex)
        for r in range(8, 11):
            for c in range(c_start, c_end + 1):
                cell = ws.cell(row=r, column=c)
                cell.fill = card_fill
                cell.border = Border(
                    top=top_acc if r == 8 else Side(style=None),
                    bottom=thin if r == 10 else Side(style=None),
                    left=thin if c == c_start else Side(style=None),
                    right=thin if c == c_end else Side(style=None),
                )
        ws.merge_cells(start_row=8, start_column=c_start, end_row=8, end_column=c_end)
        ws.merge_cells(start_row=9, start_column=c_start, end_row=9, end_column=c_end)
        ws.merge_cells(start_row=10, start_column=c_start, end_row=10, end_column=c_end)

        c_lbl = ws.cell(row=8, column=c_start, value=label)
        c_lbl.font = Font(name=font_name, size=8.5, bold=True, color=theme["text_muted"])
        c_lbl.alignment = Alignment(horizontal="left", vertical="bottom", indent=1)

        c_val = ws.cell(row=9, column=c_start, value=formula)
        c_val.font = Font(name=font_name, size=val_size, bold=True, color=accent_hex if card_idx == 0 else theme["primary"])
        c_val.number_format = num_fmt
        c_val.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        c_cap = ws.cell(row=10, column=c_start, value=caption)
        c_cap.font = Font(name=font_name, size=8.5, color=theme["text_muted"])
        c_cap.alignment = Alignment(horizontal="left", vertical="top", indent=1)

    def section_heading(row: int, text: str) -> None:
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=17)
        cell = ws.cell(row=row, column=2, value=text)
        cell.font = Font(name=font_name, size=11, bold=True, color=theme["primary"])
        cell.alignment = Alignment(horizontal="left", vertical="center")
        accent_bottom = Side(style="medium", color=theme["primary"])
        for c in range(2, 18):
            ws.cell(row=row, column=c).border = Border(bottom=accent_bottom)

    # Helper to compute exact chart box width in cm matching Excel column widths flush
    def span_width_cm(c_start: int, c_end: int, right_pad_cm: float = 0.25) -> float:
        total_chars = sum(ws.column_dimensions[get_column_letter(c)].width for c in range(c_start, c_end + 1))
        # In Excel Calibri 11pt, 1 char unit ≈ 7.4 px at 96 dpi
        px = total_chars * 7.4
        return round(px * 2.54 / 96.0 - right_pad_cm, 2)

    def span_height_cm(r_start: int, r_end: int) -> float:
        total_pt = sum(ws.row_dimensions[r].height or 15.0 for r in range(r_start, r_end + 1))
        return round(total_pt * 2.54 / 72.0, 2)

    # --- Section 1: Why They Leave (Rows 12–37) ---
    section_heading(12, "WHY THEY LEAVE")

    ch_proj = _build_column_chart(
        "Attrition Rate by Number of Projects",
        calc_ws, refs.tbl_projects, theme,
        width_cm=span_width_cm(2, 9, 0.30), height_cm=span_height_cm(13, 24),
    )
    ws.add_chart(ch_proj, "B13")

    ch_hrs = _build_column_chart(
        "Attrition Rate by Monthly Hours",
        calc_ws, refs.tbl_hours, theme,
        width_cm=span_width_cm(10, 17, 0.0), height_cm=span_height_cm(13, 24),
    )
    ws.add_chart(ch_hrs, "J13")

    ch_sat = _build_column_chart(
        "Attrition Rate by Satisfaction Level",
        calc_ws, refs.tbl_satisfaction, theme,
        width_cm=span_width_cm(2, 9, 0.30), height_cm=span_height_cm(26, 37),
    )
    ws.add_chart(ch_sat, "B26")

    ch_yrs = _build_column_chart(
        "Attrition Rate by Years at Company",
        calc_ws, refs.tbl_years, theme,
        width_cm=span_width_cm(10, 17, 0.0), height_cm=span_height_cm(26, 37),
    )
    ws.add_chart(ch_yrs, "J26")

    # Explicit horizontal page break between Page 1 and Page 2
    ws.row_breaks.append(Break(id=38))

    # --- Section 2: Types of Leavers (Rows 39–54) ---
    section_heading(39, "TYPES OF LEAVERS")

    ch_scatter = _build_scatter_chart(
        "Satisfaction vs Evaluation (All Leavers — Unfiltered)",
        calc_ws, refs.scatter_series, theme,
        width_cm=span_width_cm(2, 10, 0.30), height_cm=span_height_cm(40, 54),
    )
    ws.add_chart(ch_scatter, "B40")

    # Types of Leavers Summary Table (K40:Q45)
    tbl_headers = [
        (11, 13, "Leaver Type", "left"),
        (14, 14, "Leavers", "right"),
        (15, 15, "Share", "right"),
        (16, 16, "Current*", "right"),
        (17, 17, "Attrition", "right"),
    ]
    for cs_col, ce_col, text, align in tbl_headers:
        if cs_col != ce_col:
            ws.merge_cells(start_row=40, start_column=cs_col, end_row=40, end_column=ce_col)
        c = ws.cell(row=40, column=cs_col, value=text)
        c.font = Font(name=font_name, size=9, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
        for cc in range(cs_col, ce_col + 1):
            ws.cell(row=40, column=cc).fill = _make_fill(theme["primary"])

    thin_border = Side(style="thin", color=theme["border"])
    for idx in range(4):
        src_r = refs.leaver_types_start_row + idx
        dst_r = 41 + idx
        row_bg = theme["card_bg"] if idx % 2 == 0 else "F8FAFC"
        ws.merge_cells(start_row=dst_r, start_column=11, end_row=dst_r, end_column=13)
        c_lbl = ws.cell(row=dst_r, column=11, value=f"={cs}!$I${src_r}")
        c_lbl.font = Font(name=font_name, size=9, bold=True, color=theme["text_dark"])
        c_lbl.alignment = Alignment(horizontal="left", vertical="center")

        cols_spec = [
            (14, f"={cs}!$J${src_r}", "#,##0"),
            (15, f"={cs}!$K${src_r}", "0.0%"),
            (16, f"={cs}!$L${src_r}", "#,##0"),
            (17, f"={cs}!$M${src_r}", "0.0%"),
        ]
        for cc, formula, nfmt in cols_spec:
            cell = ws.cell(row=dst_r, column=cc, value=formula)
            cell.font = Font(name=font_name, size=9, color=theme["text_dark"])
            cell.number_format = nfmt
            cell.alignment = Alignment(horizontal="right", vertical="center")

        for cc in range(11, 18):
            cell = ws.cell(row=dst_r, column=cc)
            cell.fill = _make_fill(row_bg)
            cell.border = Border(
                bottom=thin_border,
                left=thin_border if cc == 11 else Side(style=None),
                right=thin_border if cc == 17 else Side(style=None),
            )

    # Total Row (Row 45)
    tot_r = refs.leaver_types_total_row
    ws.merge_cells(start_row=45, start_column=11, end_row=45, end_column=13)
    c_tlbl = ws.cell(row=45, column=11, value="Total")
    c_tlbl.font = Font(name=font_name, size=9, bold=True, color=theme["primary"])
    c_tlbl.alignment = Alignment(horizontal="left", vertical="center")
    for cc, ref_col, nfmt in [(14, "J", "#,##0"), (15, "K", "0.0%"), (16, "L", "#,##0"), (17, "M", "0.0%")]:
        cell = ws.cell(row=45, column=cc, value=f"={cs}!${ref_col}${tot_r}")
        cell.font = Font(name=font_name, size=9, bold=True, color=theme["primary"])
        cell.number_format = nfmt
        cell.alignment = Alignment(horizontal="right", vertical="center")
    for cc in range(11, 18):
        cell = ws.cell(row=45, column=cc)
        cell.fill = _make_fill(theme["primary_light"])
        cell.border = Border(
            top=Side(style="thin", color=theme["primary"]),
            bottom=Side(style="medium", color=theme["primary"]),
            left=thin_border if cc == 11 else Side(style=None),
            right=thin_border if cc == 17 else Side(style=None),
        )

    # Segment Rules Legend Box (K47:Q51)
    _style_merged_box(ws, 47, 11, 47, 17, fill_hex=theme["note_bg"], border_color=theme["border"])
    hdr_key = ws.cell(row=47, column=11, value="Pattern Rules (applied in order; *Current = stayers in pattern)")
    hdr_key.font = Font(name=font_name, size=8.0, bold=True, color=theme["primary"])
    hdr_key.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    rule_texts = [
        f'="1. {lt["underused"]["label"]}: "&{cs}!{refs.cut_underused_proj}&" projects & eval ≤ "&TEXT({cs}!{refs.cut_underused_eval},"0.00")',
        f'="2. {lt["burned_out"]["label"]}: "&{cs}!{refs.cut_burned_proj}&"+ projects & satisfaction ≤ "&TEXT({cs}!{refs.cut_burned_sat},"0.00")',
        f'="3. {lt["satisfied_high_performer"]["label"]}: sat ≥ "&TEXT({cs}!{refs.cut_high_sat},"0.00")&" & eval ≥ "&TEXT({cs}!{refs.cut_high_eval},"0.00")',
        f'="4. {lt["other"]["label"]}: all remaining employees"',
    ]
    for idx, rformula in enumerate(rule_texts):
        rr = 48 + idx
        _style_merged_box(ws, rr, 11, rr, 17, fill_hex=theme["card_bg"], border_color=theme["border"])
        rc = ws.cell(row=rr, column=11, value=rformula)
        rc.font = Font(name=font_name, size=8.0, color=theme["text_muted"])
        rc.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    # --- Section 3: Where They Leave (Rows 56–70) ---
    section_heading(56, "WHERE THEY LEAVE")

    ch_dept = _build_dept_bar_chart(
        "Attrition Rate by Department (Highest First)",
        calc_ws, refs.tbl_dept_sorted, theme,
        width_cm=span_width_cm(2, 9, 0.30), height_cm=span_height_cm(57, 70),
    )
    ws.add_chart(ch_dept, "B57")

    ch_sal = _build_column_chart(
        "Attrition by Salary",
        calc_ws, refs.tbl_salary, theme,
        width_cm=span_width_cm(10, 13, 0.30), height_cm=span_height_cm(57, 70),
    )
    ws.add_chart(ch_sal, "J57")

    ch_promo = _build_column_chart(
        "Attrition by Promotion",
        calc_ws, refs.tbl_promotion, theme,
        width_cm=span_width_cm(14, 17, 0.0), height_cm=span_height_cm(57, 70),
    )
    ws.add_chart(ch_promo, "N57")

    # --- Repeated Rows Data Quality Note (Row 72) ---
    _style_merged_box(
        ws, 72, 2, 72, 17,
        fill_hex=theme["note_bg"],
        border_color=theme["border"],
        left_thick_color=theme["primary"],
    )
    note_cell = ws.cell(
        row=72, column=2,
        value=(
            f'="Data quality note (all employees, unfiltered): "&TEXT({refs.dq_rep_rows},"#,##0")'
            f'&" repeated rows detected out of "&TEXT({refs.dq_all_rows},"#,##0")'
            f'&" total rows.   Attrition counting every row: "&TEXT({refs.dq_attr_all},"0.0%")'
            f'&"   |   Without repeated rows: "&TEXT({refs.dq_attr_uniq},"0.0%")&"."'
        ),
    )
    note_cell.font = Font(name=font_name, size=9.5, color=theme["text_dark"])
    note_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)

    # --- Print Setup: Landscape, Fit to 1 Page Wide ---
    p_cfg = config.get("print", {})
    ws.page_setup.orientation = p_cfg.get("orientation", "landscape")
    paper_map = {"letter": ws.PAPERSIZE_LETTER, "a4": ws.PAPERSIZE_A4}
    ws.page_setup.paperSize = paper_map.get(str(p_cfg.get("paper_size", "letter")).lower(), ws.PAPERSIZE_LETTER)
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = int(p_cfg.get("fit_to_width", 1))
    ws.page_setup.fitToHeight = int(p_cfg.get("fit_to_height", 0))
    ws.page_margins.left = 0.35
    ws.page_margins.right = 0.35
    ws.page_margins.top = 0.35
    ws.page_margins.bottom = 0.35
    ws.page_margins.header = 0.15
    ws.page_margins.footer = 0.15
    ws.print_options.horizontalCentered = True
    ws.print_area = "B2:Q72"


def build_with_openpyxl(
    input_path: Path,
    output_path: Path,
    data: PreparedData,
    config: dict[str, Any],
) -> None:
    """Build Dashboard, Dash_Calc, and Dash_Data using openpyxl while protecting original sheets."""
    dash_name, calc_name, data_name = get_generated_sheet_names(config)

    # Always open input read/write in memory, never saving back to input_path
    wb = openpyxl.load_workbook(input_path)

    # Remove ONLY sheets created by this tool
    for existing in list(wb.sheetnames):
        if existing.strip().lower() in {dash_name.lower(), calc_name.lower(), data_name.lower()}:
            del wb[existing]

    # Create fresh sheets at the front in order: Dashboard, Dash_Calc, Dash_Data
    ws_dash = wb.create_sheet(title=dash_name, index=0)
    ws_calc = wb.create_sheet(title=calc_name, index=1)
    ws_data = wb.create_sheet(title=data_name, index=2)

    refs, refs_cutoffs = _write_dash_calc(ws_calc, data, config, dash_name, data_name)
    _write_dash_data(ws_data, data, calc_name, refs_cutoffs, config["theme"])
    _write_dashboard(ws_dash, ws_calc, refs, config)

    # Tab colours for clean visual hierarchy
    ws_dash.sheet_properties.tabColor = config["theme"]["primary"]
    ws_calc.sheet_properties.tabColor = config["theme"]["primary_mid"]
    ws_data.sheet_properties.tabColor = "94A3B8"

    # Ensure Dashboard is open by default and only Dashboard is selected
    for i, s in enumerate(wb.worksheets):
        s.sheet_view.tabSelected = (i == 0)
    wb.active = 0

    output_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = output_path.with_suffix(".tmp.xlsx")
    wb.save(tmp_path)
    wb.close()
    tmp_path.replace(output_path)


# ---------------------------------------------------------------------------
# xlwings (Installed Excel) Fallback Builder for Workbooks with Objects
# ---------------------------------------------------------------------------


def _rgb_int(hex_color: str) -> tuple[int, int, int]:
    hc = hex_color.lstrip("#")
    return (int(hc[0:2], 16), int(hc[2:4], 16), int(hc[4:6], 16))


def _bgr_int(hex_color: str) -> int:
    """Excel COM expects RGB colors packed as 0xBBGGRR integers."""
    r, g, b = _rgb_int(hex_color)
    return r + (g << 8) + (b << 16)


def _apply_com_box_border(rng: Any, border_bgr: int, top_bgr: int | None = None, left_bgr: int | None = None) -> None:
    """Apply clean outer border with optional thick top or left accent stripe in Excel COM."""
    # Clear inside borders first
    for idx in (11, 12):  # xlInsideVertical, xlInsideHorizontal
        try:
            rng.api.Borders(idx).LineStyle = -4142  # xlLineStyleNone
        except Exception:
            pass
    # Edge indices: 7=Left, 8=Top, 9=Bottom, 10=Right
    edges = [
        (7, left_bgr or border_bgr, 4 if left_bgr else 2),
        (8, top_bgr or border_bgr, 4 if top_bgr else 2),
        (9, border_bgr, 2),
        (10, border_bgr, 2),
    ]
    for edge_id, color_bgr, weight in edges:
        b = rng.api.Borders(edge_id)
        b.LineStyle = 1  # xlContinuous
        b.Weight = weight
        b.Color = color_bgr


def _style_com_chart(co: Any, theme: dict[str, Any], title: str, is_scatter: bool = False) -> None:
    """Apply sleek flat executive card styling to an Excel COM ChartObject."""
    ch = co.Chart
    font_name = theme["font_family"]
    card_bgr = _bgr_int(theme["card_bg"])
    border_bgr = _bgr_int(theme["border"])
    text_dark_bgr = _bgr_int(theme["text_dark"])
    text_muted_bgr = _bgr_int(theme["text_muted"])
    grid_bgr = _bgr_int("E2E8F0")

    co.RoundedCorners = False
    ch.ChartArea.Format.Fill.Solid()
    ch.ChartArea.Format.Fill.ForeColor.RGB = card_bgr
    ch.ChartArea.Format.Line.Visible = True
    ch.ChartArea.Format.Line.ForeColor.RGB = border_bgr
    ch.ChartArea.Format.Line.Weight = 0.75

    ch.PlotArea.Format.Fill.Solid()
    ch.PlotArea.Format.Fill.ForeColor.RGB = card_bgr
    ch.PlotArea.Format.Line.Visible = False

    ch.HasTitle = True
    ch.ChartTitle.Text = title
    ch.ChartTitle.IncludeInLayout = True  # Reserve clean space above plot area so bars/dots never touch title
    ch.ChartTitle.Format.TextFrame2.TextRange.Font.Name = font_name
    ch.ChartTitle.Format.TextFrame2.TextRange.Font.Size = 11
    ch.ChartTitle.Format.TextFrame2.TextRange.Font.Bold = True
    ch.ChartTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = text_dark_bgr

    # Style axes
    for axis_id in (1, 2):  # 1=Category/X, 2=Value/Y
        try:
            ax = ch.Axes(axis_id)
            ax.TickLabels.Font.Name = font_name
            ax.TickLabels.Font.Size = 8
            ax.TickLabels.Font.Color = text_muted_bgr if (axis_id == 2 or is_scatter) else text_dark_bgr
            ax.MajorTickMark = -4142  # xlTickMarkNone
            if axis_id == 2 or is_scatter:
                ax.HasMajorGridlines = True
                ax.MajorGridlines.Format.Line.ForeColor.RGB = grid_bgr
                ax.MajorGridlines.Format.Line.Weight = 0.5
                ax.Format.Line.Visible = False
            else:
                ax.HasMajorGridlines = False
                ax.Format.Line.Visible = True
                ax.Format.Line.ForeColor.RGB = border_bgr
                ax.Format.Line.Weight = 0.75
        except Exception:
            pass


def _ensure_slicer_style(wb: Any, style_name: str, theme: dict[str, Any]) -> str:
    """Create a custom Royal Indigo Excel SlicerStyle matching the dashboard theme."""
    try:
        existing = [wb.api.TableStyles(i).Name for i in range(1, wb.api.TableStyles.Count + 1)]
    except Exception:
        return "SlicerStyleLight2"

    if style_name in existing:
        try:
            wb.api.TableStyles(style_name).Delete()
        except Exception:
            return style_name

    try:
        ts = wb.api.TableStyles.Add(style_name)
        ts.ShowAsAvailableSlicerStyle = True
        ts.ShowAsAvailableTableStyle = False
        ts.ShowAsAvailablePivotTableStyle = False

        # Element constants: 0=WholeTable, 1=HeaderRow, 22=SelectedItemWithData,
        # 23=SelectedItemWithNoData, 24=UnselectedItemWithData, 26=HoveredSelectedItemWithData,
        # 28=HoveredUnselectedItemWithData
        primary_bgr = _bgr_int(theme["primary"])
        bar_bgr = _bgr_int(theme.get("primary_mid", theme["primary"]))
        light_bgr = _bgr_int(theme["primary_light"])
        hover_bgr = _bgr_int("BFDBFE")
        white_bgr = _bgr_int("FFFFFF")
        border_bgr = _bgr_int(theme["border"])
        dark_bgr = _bgr_int(theme["text_dark"])
        muted_bgr = _bgr_int(theme["text_muted"])

        # Whole slicer card
        whole = ts.TableStyleElements(0)
        whole.Interior.Color = white_bgr
        for edge in (7, 8, 9, 10):
            whole.Borders(edge).LineStyle = 1
            whole.Borders(edge).Color = border_bgr
            whole.Borders(edge).Weight = 2

        # Header caption bar
        hdr = ts.TableStyleElements(1)
        hdr.Interior.Color = primary_bgr
        hdr.Font.Bold = True
        hdr.Font.Color = white_bgr
        hdr.Font.Name = theme["font_family"]
        hdr.Font.Size = 9

        # Selected button (vibrant Royal Blue!)
        sel = ts.TableStyleElements(22)
        sel.Interior.Color = bar_bgr
        sel.Font.Bold = True
        sel.Font.Color = white_bgr
        sel.Font.Name = theme["font_family"]
        sel.Font.Size = 8.5

        # Selected button with no data
        sel_no = ts.TableStyleElements(23)
        sel_no.Interior.Color = light_bgr
        sel_no.Font.Color = muted_bgr

        # Unselected button with data
        unsel = ts.TableStyleElements(24)
        unsel.Interior.Color = _bgr_int("F8FAFC")
        unsel.Font.Color = dark_bgr
        unsel.Font.Name = theme["font_family"]
        unsel.Font.Size = 8.5

        # Hovered states
        hov_sel = ts.TableStyleElements(26)
        hov_sel.Interior.Color = primary_bgr
        hov_sel.Font.Color = white_bgr

        hov_unsel = ts.TableStyleElements(28)
        hov_unsel.Interior.Color = hover_bgr
        hov_unsel.Font.Color = dark_bgr

        return style_name
    except Exception as exc:
        LOG.debug("Falling back to built-in slicer style (%s).", exc)
        return "SlicerStyleLight2"


def build_with_xlwings(
    input_path: Path,
    output_path: Path,
    data: PreparedData,
    config: dict[str, Any],
    filter_mode: str = "slicers",
) -> None:
    """Use installed Excel via xlwings to build slicer dashboards or preserve existing workbook objects."""
    try:
        import xlwings as xw
    except ImportError as exc:
        raise ProtectedWorkbookError(
            "xlwings is not installed, so Excel cannot be used to build slicers or preserve existing workbook objects."
        ) from exc

    dash_name, calc_name, data_name = get_generated_sheet_names(config)
    gen_lower = {dash_name.lower(), calc_name.lower(), data_name.lower()}
    theme = config["theme"]

    output_path.parent.mkdir(parents=True, exist_ok=True)
    # Work strictly on a copy in output/; never touch input_path
    shutil.copy2(input_path, output_path)

    app = xw.App(visible=False, add_book=False)
    app.display_alerts = False
    app.screen_updating = False
    wb = None
    try:
        wb = app.books.open(str(output_path.resolve()))

        # Remove previously generated HR dashboard slicer caches (for clean re-runs)
        for idx in range(wb.api.SlicerCaches.Count, 0, -1):
            sc = wb.api.SlicerCaches(idx)
            sc_name = str(sc.Name)
            if sc_name.startswith("Slicer_HR_") or sc_name.startswith("Slicer_department") or sc_name.startswith("Slicer_salary") or sc_name.startswith("Slicer_time_spend") or sc_name.startswith("Slicer_repeated"):
                try:
                    sc.Delete()
                except Exception:
                    pass

        # Delete ONLY previously generated dashboard sheets
        for sheet in list(wb.sheets):
            if sheet.name.strip().lower() in gen_lower:
                sheet.delete()

        # Add fresh sheets at front (order: Dashboard, Dash_Calc, Dash_Data)
        ws_data = wb.sheets.add(data_name, before=wb.sheets[0])
        ws_calc = wb.sheets.add(calc_name, before=ws_data)
        ws_dash = wb.sheets.add(dash_name, before=ws_calc)

        # Clean tab colours matching theme
        ws_dash.api.Tab.Color = _bgr_int(theme["primary"])
        ws_calc.api.Tab.Color = _bgr_int(theme.get("primary_mid", theme["primary"]))
        ws_data.api.Tab.Color = _bgr_int("94A3B8")

        _populate_sheets_xlwings(wb, ws_dash, ws_calc, ws_data, data, config, theme, filter_mode=filter_mode)

        # Recalculate and open Dashboard as the sole active sheet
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


def _populate_sheets_xlwings(
    wb: Any,
    ws_dash: Any,
    ws_calc: Any,
    ws_data: Any,
    data: PreparedData,
    config: dict[str, Any],
    theme: dict[str, Any],
    filter_mode: str = "slicers",
) -> None:
    """Populate Dash_Data, Dash_Calc, and eye-catchy Dashboard directly via Excel COM/xlwings."""
    use_slicers = (filter_mode == "slicers")
    dash_name = ws_dash.name
    calc_name = ws_calc.name
    data_name = ws_data.name
    cs = _quote_sheet(calc_name)
    ds = _quote_sheet(data_name)
    dsh = _quote_sheet(dash_name)
    lt = config["leaver_types"]
    last_row = len(data.rows) + 1

    primary = _rgb_int(theme["primary"])
    primary_mid = _rgb_int(theme.get("primary_mid", theme["primary"]))
    primary_light = _rgb_int(theme["primary_light"])
    note_bg = _rgb_int(theme["note_bg"])
    filter_bg = _rgb_int(theme["filter_bg"])
    surface = _rgb_int(theme["surface"])
    card_bg = _rgb_int(theme["card_bg"])
    text_dark = _rgb_int(theme["text_dark"])
    text_muted = _rgb_int(theme["text_muted"])
    border_bgr = _bgr_int(theme["border"])
    primary_bgr = _bgr_int(theme["primary"])
    bar_bgr = _bgr_int(theme.get("primary_mid", theme["primary"]))
    font_name = theme["font_family"]

    card_accent_hexes = [
        theme.get("accent_coral", theme["primary"]),
        theme["primary"],
        theme.get("accent_teal", theme.get("primary_mid", theme["primary"])),
        theme.get("accent_indigo", theme["primary"]),
    ]

    # --- 1. Dash_Data (bulk write for speed) ---
    if use_slicers:
        headers = CANONICAL_COLUMNS + ["repeated", "repeated_label", "leaver_type", "visible"]
        end_col_ltr = "N"
        type_col_ltr = "M"
        vis_col_ltr = "N"
        rows_values = [
            [r[c] for c in CANONICAL_COLUMNS] + [r["repeated"], "Repeat" if r["repeated"] == 1 else "Unique"]
            for r in data.rows
        ]
    else:
        headers = CANONICAL_COLUMNS + ["repeated", "leaver_type"]
        end_col_ltr = "L"
        type_col_ltr = "L"
        vis_col_ltr = None
        rows_values = [
            [r[c] for c in CANONICAL_COLUMNS] + [r["repeated"]]
            for r in data.rows
        ]

    ws_data.range("A1").value = [headers]
    ws_data.range(f"A1:{end_col_ltr}1").color = primary
    ws_data.range(f"A1:{end_col_ltr}1").font.color = (255, 255, 255)
    ws_data.range(f"A1:{end_col_ltr}1").font.bold = True
    ws_data.range(f"A1:{end_col_ltr}1").font.name = font_name
    ws_data.range("A2").value = rows_values

    type_formulas = [
        [
            f'=IF(AND(C{idx}={cs}!$B$8,B{idx}<={cs}!$B$9),"{lt["underused"]["label"]}",'
            f'IF(AND(C{idx}>={cs}!$B$10,A{idx}<={cs}!$B$11),"{lt["burned_out"]["label"]}",'
            f'IF(AND(A{idx}>={cs}!$B$12,B{idx}>={cs}!$B$13),"{lt["satisfied_high_performer"]["label"]}",'
            f'"{lt["other"]["label"]}")))'
        ]
        for idx in range(2, last_row + 1)
    ]
    ws_data.range(f"{type_col_ltr}2:{type_col_ltr}{last_row}").formula = type_formulas

    tbl_obj = None
    if use_slicers:
        # SUBTOTAL(103, A2) returns 1 for visible rows matching active slicers, 0 for hidden rows
        vis_formulas = [[f"=SUBTOTAL(103,A{idx})"] for idx in range(2, last_row + 1)]
        ws_data.range(f"{vis_col_ltr}2:{vis_col_ltr}{last_row}").formula = vis_formulas
        tbl_obj = ws_data.api.ListObjects.Add(
            SourceType=1,  # xlSrcRange
            Source=ws_data.range(f"A1:{end_col_ltr}{last_row}").api,
            XlListObjectHasHeaders=1,  # xlYes
        )
        tbl_obj.Name = "EmployeeData"
        tbl_obj.TableStyle = "TableStyleLight9"

    ws_data.range("A1").api.Resize(1, len(headers)).EntireColumn.AutoFit()
    try:
        ws_data.api.Activate()
        ws_data.api.Parent.Windows(1).SplitRow = 1
        ws_data.api.Parent.Windows(1).FreezePanes = True
    except Exception:
        pass

    # --- 2. Dash_Calc ---
    dd_sat = f"{ds}!$A$2:$A${last_row}"
    dd_proj = f"{ds}!$C$2:$C${last_row}"
    dd_hrs = f"{ds}!$D$2:$D${last_row}"
    dd_yrs = f"{ds}!$E$2:$E${last_row}"
    dd_left = f"{ds}!$G$2:$G${last_row}"
    dd_promo = f"{ds}!$H$2:$H${last_row}"
    dd_dept = f"{ds}!$I$2:$I${last_row}"
    dd_sal = f"{ds}!$J$2:$J${last_row}"
    dd_rep = f"{ds}!$K$2:$K${last_row}"
    dd_type = f"{ds}!${type_col_ltr}$2:${type_col_ltr}${last_row}"

    if use_slicers:
        dd_vis = f"{ds}!${vis_col_ltr}$2:${vis_col_ltr}${last_row}"
        filt = f"{dd_vis},1"
        ws_calc.range("A1:B1").value = [["Filter Mode", "Status"]]
        ws_calc.range("A2:B5").value = [
            ["Mode", "Native Excel Slicers"],
            ["Table Name", "EmployeeData"],
            ["Visibility Column", "Dash_Data!N (SUBTOTAL)"],
            ["Tip", "Click any slicer button; funnel clears"],
        ]
    else:
        filt = f"{dd_dept},$B$2,{dd_sal},$B$3,{dd_yrs},$B$4,{dd_rep},$B$5"
        ws_calc.range("A1:B1").value = [["Filter Criteria", "Criterion"]]
        ws_calc.range("A2:B5").formula = [
            ["Department", f'=IF({dsh}!$B$6="All","<>",{dsh}!$B$6)'],
            ["Salary", f'=IF({dsh}!$F$6="All","<>",{dsh}!$F$6)'],
            ["Years at company", f'=IF({dsh}!$J$6="All",">=0",{dsh}!$J$6)'],
            ["Repeated rows", f'=IF({dsh}!$N$6="Count every row",">=0",0)'],
        ]

    ws_calc.range("A1:B1").color = primary
    ws_calc.range("A1:B1").font.color = (255, 255, 255)
    ws_calc.range("A1:B1").font.bold = True

    ws_calc.range("A7:B7").value = [["Leaver Type Cut-off", "Value"]]
    ws_calc.range("A7:B7").color = primary
    ws_calc.range("A7:B7").font.color = (255, 255, 255)
    ws_calc.range("A7:B7").font.bold = True
    ws_calc.range("A8:B13").value = [
        ["Underused exact projects", lt["underused"]["exact_projects"]],
        ["Underused max evaluation", lt["underused"]["max_evaluation"]],
        ["Burned out min projects", lt["burned_out"]["min_projects"]],
        ["Burned out max satisfaction", lt["burned_out"]["max_satisfaction"]],
        ["High perf min satisfaction", lt["satisfied_high_performer"]["min_satisfaction"]],
        ["High perf min evaluation", lt["satisfied_high_performer"]["min_evaluation"]],
    ]

    empty_msg = "No employees match the current slicers" if use_slicers else "No employees match the current filters"
    ws_calc.range("A15:B15").value = [["KPI Metric", "Value"]]
    ws_calc.range("A15:B15").color = primary
    ws_calc.range("A15:B15").font.color = (255, 255, 255)
    ws_calc.range("A15:B15").font.bold = True
    ws_calc.range("A16:B24").formula = [
        ["Total Employees", f"=COUNTIFS({filt})"],
        ["Employees Who Left", f"=COUNTIFS({filt},{dd_left},1)"],
        ["Current Employees", "=B16-B17"],
        ["Attrition Rate", "=IF(B16=0,0,B17/B16)"],
        ["Avg Sat - Leavers", f'=IFERROR(AVERAGEIFS({dd_sat},{filt},{dd_left},1),"")'],
        ["Avg Sat - Stayers", f'=IFERROR(AVERAGEIFS({dd_sat},{filt},{dd_left},0),"")'],
        ["Avg Hours - Leavers", f'=IFERROR(AVERAGEIFS({dd_hrs},{filt},{dd_left},1),"")'],
        ["Avg Hours - Stayers", f'=IFERROR(AVERAGEIFS({dd_hrs},{filt},{dd_left},0),"")'],
        [
            "Subtitle Text",
            f'=IF(B16=0,"{empty_msg}",'
            'TEXT(B17,"#,##0")&" of "&TEXT(B16,"#,##0")&" employees left ("&TEXT(B19,"0.0%")&")")',
        ],
    ]
    ws_calc.range("B16:B18").number_format = "#,##0"
    ws_calc.range("B19").number_format = "0.0%"
    ws_calc.range("B20:B21").number_format = "0.00"
    ws_calc.range("B22:B23").number_format = "0.0"

    ws_calc.range("A26:B26").value = [["All Rows (Unfiltered)", "Value"]]
    ws_calc.range("A26:B26").color = primary
    ws_calc.range("A26:B26").font.color = (255, 255, 255)
    ws_calc.range("A26:B26").font.bold = True
    ws_calc.range("A27:B31").formula = [
        ["Total Rows", f"=COUNT({dd_left})"],
        ["Repeated Rows", f"=SUM({dd_rep})"],
        ["Unique Rows", f"=COUNTIF({dd_rep},0)"],
        ["Attrition (all rows)", f"=IF(B27=0,0,COUNTIF({dd_left},1)/B27)"],
        ["Attrition (no repeats)", f"=IF(B29=0,0,COUNTIFS({dd_rep},0,{dd_left},1)/B29)"],
    ]
    ws_calc.range("B27:B29").number_format = "#,##0"
    ws_calc.range("B30:B31").number_format = "0.0%"

    # Option lists D:G (kept tidy for dropdown mode & audit)
    dept_opts = ["All"] + data.departments
    sal_opts = ["All"] + data.salaries
    yr_opts = ["All"] + data.years
    rep_opts = ["Count every row", "Leave out repeats"]
    ws_calc.range("D1").value = [["Departments"]] + [[v] for v in dept_opts]
    ws_calc.range("E1").value = [["Salaries"]] + [[v] for v in sal_opts]
    ws_calc.range("F1").value = [["Years"]] + [[v] for v in yr_opts]
    ws_calc.range("G1").value = [["Repeated Options"]] + [[v] for v in rep_opts]
    ws_calc.range("D1:G1").color = primary
    ws_calc.range("D1:G1").font.color = (255, 255, 255)
    ws_calc.range("D1:G1").font.bold = True

    # Stacked summary tables in I:M
    cur = 1

    def write_table(hdrs: list[str], rows_f: list[list[Any]]) -> tuple[int, int]:
        nonlocal cur
        ws_calc.range((cur, 9)).value = [hdrs]
        hdr_rng = ws_calc.range((cur, 9), (cur, 9 + len(hdrs) - 1))
        hdr_rng.color = primary
        hdr_rng.font.color = (255, 255, 255)
        hdr_rng.font.bold = True
        s_r = cur + 1
        ws_calc.range((s_r, 9)).formula = rows_f
        e_r = s_r + len(rows_f) - 1
        cur = e_r + 3
        return s_r, e_r

    p_s, p_e = write_table(
        ["Projects", "Total", "Leavers", "Attrition Rate"],
        [
            [p, f"=COUNTIFS({filt},{dd_proj},I{cur+1+i})", f"=COUNTIFS({filt},{dd_proj},I{cur+1+i},{dd_left},1)", f"=IF(J{cur+1+i}=0,0,K{cur+1+i}/J{cur+1+i})"]
            for i, p in enumerate(data.projects)
        ],
    )
    ws_calc.range(f"L{p_s}:L{p_e}").number_format = "0.0%"

    h_s, h_e = write_table(
        ["Hours Band", "Total", "Leavers", "Attrition Rate"],
        [
            [
                str(b["label"]),
                f"=COUNTIFS({filt},{dd_hrs},{_band_criteria(b)[0]}" + (f",{dd_hrs},{_band_criteria(b)[1]}" if _band_criteria(b)[1] else "") + ")",
                f"=COUNTIFS({filt},{dd_hrs},{_band_criteria(b)[0]}" + (f",{dd_hrs},{_band_criteria(b)[1]}" if _band_criteria(b)[1] else "") + f",{dd_left},1)",
                f"=IF(J{cur+1+i}=0,0,K{cur+1+i}/J{cur+1+i})",
            ]
            for i, b in enumerate(config["hours_bands"])
        ],
    )
    ws_calc.range(f"L{h_s}:L{h_e}").number_format = "0.0%"

    s_s, s_e = write_table(
        ["Satisfaction Band", "Total", "Leavers", "Attrition Rate"],
        [
            [
                str(b["label"]),
                f"=COUNTIFS({filt},{dd_sat},{_band_criteria(b)[0]}" + (f",{dd_sat},{_band_criteria(b)[1]}" if _band_criteria(b)[1] else "") + ")",
                f"=COUNTIFS({filt},{dd_sat},{_band_criteria(b)[0]}" + (f",{dd_sat},{_band_criteria(b)[1]}" if _band_criteria(b)[1] else "") + f",{dd_left},1)",
                f"=IF(J{cur+1+i}=0,0,K{cur+1+i}/J{cur+1+i})",
            ]
            for i, b in enumerate(config["satisfaction_bands"])
        ],
    )
    ws_calc.range(f"L{s_s}:L{s_e}").number_format = "0.0%"

    y_s, y_e = write_table(
        ["Years at Company", "Total", "Leavers", "Attrition Rate"],
        [
            [y, f"=COUNTIFS({filt},{dd_yrs},I{cur+1+i})", f"=COUNTIFS({filt},{dd_yrs},I{cur+1+i},{dd_left},1)", f"=IF(J{cur+1+i}=0,0,K{cur+1+i}/J{cur+1+i})"]
            for i, y in enumerate(data.years)
        ],
    )
    ws_calc.range(f"L{y_s}:L{y_e}").number_format = "0.0%"

    du_s, du_e = write_table(
        ["Department (Unsorted)", "Total", "Leavers", "Attrition Rate", "Sort Key"],
        [
            [
                d,
                f"=COUNTIFS({filt},{dd_dept},I{cur+1+i})",
                f"=COUNTIFS({filt},{dd_dept},I{cur+1+i},{dd_left},1)",
                f"=IF(J{cur+1+i}=0,0,K{cur+1+i}/J{cur+1+i})",
                f"=IF(J{cur+1+i}=0,-1,L{cur+1+i})+ROW()*0.000000001",
            ]
            for i, d in enumerate(data.departments)
        ],
    )
    dk = f"$M${du_s}:$M${du_e}"
    n_depts = len(data.departments)
    ds_s, ds_e = write_table(
        ["Rank", "Department", "Total", "Leavers", "Attrition Rate"],
        [
            [
                n_depts - row_off,
                f"=INDEX($I${du_s}:$I${du_e},MATCH(LARGE({dk},I{cur+1+row_off}),{dk},0))",
                f"=INDEX($J${du_s}:$J${du_e},MATCH(LARGE({dk},I{cur+1+row_off}),{dk},0))",
                f"=INDEX($K${du_s}:$K${du_e},MATCH(LARGE({dk},I{cur+1+row_off}),{dk},0))",
                f"=INDEX($L${du_s}:$L${du_e},MATCH(LARGE({dk},I{cur+1+row_off}),{dk},0))",
            ]
            for row_off in range(n_depts)
        ],
    )
    ws_calc.range(f"M{ds_s}:M{ds_e}").number_format = "0.0%"

    sal_s, sal_e = write_table(
        ["Salary", "Total", "Leavers", "Attrition Rate"],
        [
            [s, f"=COUNTIFS({filt},{dd_sal},I{cur+1+i})", f"=COUNTIFS({filt},{dd_sal},I{cur+1+i},{dd_left},1)", f"=IF(J{cur+1+i}=0,0,K{cur+1+i}/J{cur+1+i})"]
            for i, s in enumerate(data.salaries)
        ],
    )
    ws_calc.range(f"L{sal_s}:L{sal_e}").number_format = "0.0%"

    pr_s, pr_e = write_table(
        ["Promotion", "Total", "Leavers", "Attrition Rate", "Code"],
        [
            [lbl, f"=COUNTIFS({filt},{dd_promo},M{cur+1+i})", f"=COUNTIFS({filt},{dd_promo},M{cur+1+i},{dd_left},1)", f"=IF(J{cur+1+i}=0,0,K{cur+1+i}/J{cur+1+i})", code]
            for i, (lbl, code) in enumerate([("Not promoted", 0), ("Promoted", 1)])
        ],
    )
    ws_calc.range(f"L{pr_s}:L{pr_e}").number_format = "0.0%"

    type_labels = [
        str(lt["underused"]["label"]),
        str(lt["burned_out"]["label"]),
        str(lt["satisfied_high_performer"]["label"]),
        str(lt["other"]["label"]),
    ]
    lt_s = cur + 1
    lt_e = lt_s + len(type_labels) - 1
    lt_tot = lt_e + 1
    lt_rows = [
        [
            lbl,
            f"=COUNTIFS({filt},{dd_type},I{lt_s+i},{dd_left},1)",
            f"=IF($J${lt_tot}=0,0,J{lt_s+i}/$J${lt_tot})",
            f"=COUNTIFS({filt},{dd_type},I{lt_s+i},{dd_left},0)",
            f"=IF((J{lt_s+i}+L{lt_s+i})=0,0,J{lt_s+i}/(J{lt_s+i}+L{lt_s+i}))",
        ]
        for i, lbl in enumerate(type_labels)
    ] + [[
        "Total",
        f"=SUM(J{lt_s}:J{lt_e})",
        f"=IF(J{lt_tot}=0,0,SUM(K{lt_s}:K{lt_e}))",
        f"=SUM(L{lt_s}:L{lt_e})",
        f"=IF((J{lt_tot}+L{lt_tot})=0,0,J{lt_tot}/(J{lt_tot}+L{lt_tot}))",
    ]]
    write_table(["Leaver Type", "Leavers", "Share of Leavers", "Current (Same Pattern)", "Attrition Rate"], lt_rows)
    ws_calc.range(f"K{lt_s}:K{lt_tot}").number_format = "0.0%"
    ws_calc.range(f"M{lt_s}:M{lt_tot}").number_format = "0.0%"

    # Scatter XY data in P:W (all leavers, unfiltered)
    scatter_ranges: list[tuple[str, str, str]] = []
    sc_col = 16
    for lbl in type_labels:
        pts = [[r["satisfaction_level"], r["last_evaluation"]] for r in data.rows if r["left"] == 1 and r["leaver_type"] == lbl]
        ws_calc.range((1, sc_col)).value = [[f"{lbl} - Sat", f"{lbl} - Eval"]]
        ws_calc.range((1, sc_col), (1, sc_col + 1)).color = primary
        ws_calc.range((1, sc_col), (1, sc_col + 1)).font.color = (255, 255, 255)
        ws_calc.range((1, sc_col), (1, sc_col + 1)).font.bold = True
        if pts:
            ws_calc.range((2, sc_col)).value = pts
            c1 = get_column_letter(sc_col)
            c2 = get_column_letter(sc_col + 1)
            scatter_ranges.append((lbl, f"{c1}2:{c1}{1+len(pts)}", f"{c2}2:{c2}{1+len(pts)}"))
        sc_col += 2

    ws_calc.range("A:B").column_width = 24
    ws_calc.range("I:M").column_width = 18

    # --- 3. Dashboard Sheet (Eye-Catchy Modern Executive Layout) ---
    api = ws_dash.api
    ws_dash.api.Activate()
    win = ws_dash.api.Parent.Windows(1)
    win.DisplayGridlines = False
    win.Zoom = 100

    # Shift row indices down by +3 in slicer mode to hold a spacious 5-row horizontal slicer ribbon
    off = 3 if use_slicers else 0
    max_r = 74 + off
    ws_dash.range(f"A1:R{max_r}").color = surface
    ws_dash.range("A1:R" + str(max_r)).font.name = font_name
    ws_dash.range("A:A").column_width = 2.0
    ws_dash.range("B:J").column_width = 10.2
    ws_dash.range("K:Q").column_width = 10.6
    ws_dash.range("R:R").column_width = 2.0

    # Explicit row heights
    ws_dash.range("1:1").row_height = 10
    ws_dash.range("2:2").row_height = 38
    ws_dash.range("3:3").row_height = 24
    ws_dash.range("4:4").row_height = 8
    if use_slicers:
        # Slicer ribbon rows 5-9 (~120 pt tall so all 4 rows of dept buttons fit comfortably!)
        for rr in range(5, 10):
            ws_dash.range(f"{rr}:{rr}").row_height = 24
        ws_dash.range("10:10").row_height = 10
    else:
        ws_dash.range("5:5").row_height = 15
        ws_dash.range("6:6").row_height = 25
        ws_dash.range("7:7").row_height = 10

    kpi_r = 8 + off
    sec1_r = 12 + off
    ch1_top = 13 + off
    ch1_bot = 24 + off
    ch2_top = 26 + off
    ch2_bot = 37 + off
    pb_r = 38 + off
    sec2_r = 39 + off
    lt_hdr_r = 40 + off
    sec3_r = 56 + off
    ch3_top = 57 + off
    ch3_bot = 70 + off
    note_r = 72 + off

    ws_dash.range(f"{kpi_r}:{kpi_r}").row_height = 18
    ws_dash.range(f"{kpi_r+1}:{kpi_r+1}").row_height = 35
    ws_dash.range(f"{kpi_r+2}:{kpi_r+2}").row_height = 17
    ws_dash.range(f"{kpi_r+3}:{kpi_r+3}").row_height = 12
    ws_dash.range(f"{sec1_r}:{sec1_r}").row_height = 22
    for rr in list(range(ch1_top, ch1_bot + 1)) + list(range(ch2_top, ch2_bot + 1)):
        ws_dash.range(f"{rr}:{rr}").row_height = 17
    ws_dash.range(f"{ch1_bot+1}:{ch1_bot+1}").row_height = 10
    ws_dash.range(f"{pb_r}:{pb_r}").row_height = 8
    ws_dash.range(f"{sec2_r}:{sec2_r}").row_height = 22
    ws_dash.range(f"{lt_hdr_r}:{lt_hdr_r}").row_height = 26
    for rr in range(lt_hdr_r + 1, lt_hdr_r + 6):
        ws_dash.range(f"{rr}:{rr}").row_height = 21
    ws_dash.range(f"{lt_hdr_r+6}:{lt_hdr_r+6}").row_height = 10
    ws_dash.range(f"{lt_hdr_r+7}:{lt_hdr_r+7}").row_height = 19
    for rr in range(lt_hdr_r + 8, lt_hdr_r + 12):
        ws_dash.range(f"{rr}:{rr}").row_height = 17
    for rr in range(lt_hdr_r + 12, sec3_r):
        ws_dash.range(f"{rr}:{rr}").row_height = 12
    ws_dash.range(f"{sec3_r}:{sec3_r}").row_height = 22
    for rr in range(ch3_top, ch3_bot + 1):
        ws_dash.range(f"{rr}:{rr}").row_height = 17.5
    ws_dash.range(f"{note_r-1}:{note_r-1}").row_height = 10
    ws_dash.range(f"{note_r}:{note_r}").row_height = 30
    ws_dash.range(f"{note_r+1}:{note_r+1}").row_height = 10

    # --- Hero Title Banner & Live Subtitle ---
    ws_dash.range("B2:Q2").merge()
    ws_dash.range("B2").value = "HR Attrition Dashboard"
    ws_dash.range("B2:Q2").color = primary
    ws_dash.range("B2").font.name = font_name
    ws_dash.range("B2").font.size = 20
    ws_dash.range("B2").font.bold = True
    ws_dash.range("B2").font.color = (255, 255, 255)
    ws_dash.range("B2").api.VerticalAlignment = -4108  # xlCenter
    ws_dash.range("B2").api.IndentLevel = 1

    # Sleek bright bottom stripe beneath hero banner
    accent_bar = ws_dash.range("B2:Q2").api.Borders(9)
    accent_bar.LineStyle = 1
    accent_bar.Weight = 4
    accent_bar.Color = _bgr_int(theme.get("accent_teal", theme.get("primary_mid", theme["primary"])))

    ws_dash.range("B3:Q3").merge()
    ws_dash.range("B3").formula = f"={cs}!$B$24"
    ws_dash.range("B3:Q3").color = note_bg
    ws_dash.range("B3").font.name = font_name
    ws_dash.range("B3").font.size = 11
    ws_dash.range("B3").font.bold = True
    ws_dash.range("B3").font.color = primary
    ws_dash.range("B3").api.VerticalAlignment = -4108
    ws_dash.range("B3").api.IndentLevel = 1
    b3_bot = ws_dash.range("B3:Q3").api.Borders(9)
    b3_bot.LineStyle = 1
    b3_bot.Weight = 2
    b3_bot.Color = border_bgr

    # --- Filter Controls: Native Excel Slicers OR Dropdowns ---
    if use_slicers and tbl_obj is not None:
        slicer_style = _ensure_slicer_style(wb, "HRDashSlicerStyle", theme)
        gutter = 6.0

        def place_slicer(field_name: str, sl_name: str, caption: str, c_start: str, c_end: str, ncols: int, right_gap: float = gutter) -> None:
            left_pt = ws_dash.range(f"{c_start}5").left
            top_pt = ws_dash.range(f"{c_start}5").top
            right_edge = ws_dash.range(f"{c_end}5").left + ws_dash.range(f"{c_end}5").width
            width_pt = right_edge - left_pt - right_gap
            height_pt = ws_dash.range("5:9").height
            sc = wb.api.SlicerCaches.Add2(tbl_obj, field_name)
            sl = sc.Slicers.Add(
                SlicerDestination=ws_dash.api,
                Name=sl_name,
                Caption=caption,
                Top=top_pt,
                Left=left_pt,
                Width=width_pt,
                Height=height_pt,
            )
            sl.NumberOfColumns = ncols
            sl.DisplayHeader = True
            sl.RowHeight = 18.0
            try:
                sl.Style = slicer_style
            except Exception:
                pass

        dept_cols = 3 if len(data.departments) > 8 else 2
        yrs_cols = 4 if len(data.years) > 6 else 2
        place_slicer("department", "Slicer_HR_Dept", "Department", "B", "G", dept_cols)
        place_slicer("salary", "Slicer_HR_Salary", "Salary", "H", "J", 1)
        place_slicer("time_spend_company", "Slicer_HR_Years", "Years at Company", "K", "N", yrs_cols)
        place_slicer("repeated_label", "Slicer_HR_Repeated", "Repeated Rows", "O", "Q", 1, right_gap=0.0)
    else:
        f_specs = [
            ("B5:E5", "B6:E6", "B6", "DEPARTMENT", "All", f"={cs}!$D$2:$D${len(dept_opts)+1}"),
            ("F5:I5", "F6:I6", "F6", "SALARY", "All", f"={cs}!$E$2:$E${len(sal_opts)+1}"),
            ("J5:M5", "J6:M6", "J6", "YEARS AT COMPANY", "All", f"={cs}!$F$2:$F${len(yr_opts)+1}"),
            ("N5:Q5", "N6:Q6", "N6", "REPEATED ROWS", "Count every row", f"={cs}!$G$2:$G$3"),
        ]
        for lbl_rng, box_rng, cell_addr, lbl, default, dv_src in f_specs:
            ws_dash.range(lbl_rng).merge()
            ws_dash.range(lbl_rng.split(":")[0]).value = lbl
            ws_dash.range(lbl_rng.split(":")[0]).font.size = 8.5
            ws_dash.range(lbl_rng.split(":")[0]).font.bold = True
            ws_dash.range(lbl_rng.split(":")[0]).font.color = text_muted
            ws_dash.range(box_rng).merge()
            ws_dash.range(box_rng).color = filter_bg
            _apply_com_box_border(ws_dash.range(box_rng), _bgr_int(theme.get("primary_mid", theme["primary"])))
            ws_dash.range(cell_addr).value = default
            ws_dash.range(cell_addr).font.bold = True
            dv = ws_dash.range(cell_addr).api.Validation
            dv.Delete()
            dv.Add(Type=3, AlertStyle=1, Operator=1, Formula1=dv_src)

    # --- Four Headline KPI Cards with Vibrant Accent Stripes ---
    kpi_specs = [
        ("B", "E", "ATTRITION RATE", f"={cs}!$B$19", "0.0%", 22, "Leavers ÷ total employees"),
        ("F", "I", "EMPLOYEES WHO LEFT", f"={cs}!$B$17", "#,##0", 22, f'="of "&TEXT({cs}!$B$16,"#,##0")&" employees"'),
        ("J", "M", "AVG SATISFACTION (L vs S)", f'=IF({cs}!$B$20="","—",TEXT({cs}!$B$20,"0.00"))&" vs "&IF({cs}!$B$21="","—",TEXT({cs}!$B$21,"0.00"))', "@", 18, "Leavers vs stayers (0–1 scale)"),
        ("N", "Q", "AVG MONTHLY HOURS (L vs S)", f'=IF({cs}!$B$22="","—",TEXT({cs}!$B$22,"0"))&" vs "&IF({cs}!$B$23="","—",TEXT({cs}!$B$23,"0"))', "@", 18, "Leavers vs stayers (hours/mo)"),
    ]
    for i, (c1, c2, lbl, fml, nfmt, vsz, cap) in enumerate(kpi_specs):
        acc_hex = card_accent_hexes[i]
        acc_rgb = _rgb_int(acc_hex)
        acc_bgr = _bgr_int(acc_hex)
        card_rng = ws_dash.range(f"{c1}{kpi_r}:{c2}{kpi_r+2}")
        card_rng.color = card_bg
        _apply_com_box_border(card_rng, border_bgr, top_bgr=acc_bgr)

        ws_dash.range(f"{c1}{kpi_r}:{c2}{kpi_r}").merge()
        ws_dash.range(f"{c1}{kpi_r+1}:{c2}{kpi_r+1}").merge()
        ws_dash.range(f"{c1}{kpi_r+2}:{c2}{kpi_r+2}").merge()

        c_lbl = ws_dash.range(f"{c1}{kpi_r}")
        c_lbl.value = lbl
        c_lbl.font.size = 8.5
        c_lbl.font.bold = True
        c_lbl.font.color = text_muted
        c_lbl.api.VerticalAlignment = -4107  # xlBottom
        c_lbl.api.IndentLevel = 1

        c_val = ws_dash.range(f"{c1}{kpi_r+1}")
        c_val.formula = fml
        c_val.number_format = nfmt
        c_val.font.size = vsz
        c_val.font.bold = True
        c_val.font.color = acc_rgb if i == 0 else primary
        c_val.api.VerticalAlignment = -4108  # xlCenter
        c_val.api.IndentLevel = 1

        c_cap = ws_dash.range(f"{c1}{kpi_r+2}")
        c_cap.formula = cap if str(cap).startswith("=") else f'="{cap}"'
        c_cap.font.size = 8.5
        c_cap.font.color = text_muted
        c_cap.api.VerticalAlignment = -4160  # xlTop
        c_cap.api.IndentLevel = 1

    def com_section_heading(row: int, text: str) -> None:
        rng = ws_dash.range(f"B{row}:Q{row}")
        rng.merge()
        cell = ws_dash.range(f"B{row}")
        cell.value = text
        cell.font.size = 11
        cell.font.bold = True
        cell.font.color = primary
        cell.api.VerticalAlignment = -4108
        bot = rng.api.Borders(9)
        bot.LineStyle = 1
        bot.Weight = 3
        bot.Color = primary_bgr

    def box_geom(c_start: str, c_end: str, r_start: int, r_end: int, right_gap: float = 0.0) -> tuple[float, float, float, float]:
        left_pt = ws_dash.range(f"{c_start}{r_start}").left
        top_pt = ws_dash.range(f"{c_start}{r_start}").top
        right_pt = ws_dash.range(f"{c_end}{r_start}").left + ws_dash.range(f"{c_end}{r_start}").width
        bot_pt = ws_dash.range(f"{c_start}{r_end}").top + ws_dash.range(f"{c_start}{r_end}").height
        return left_pt, top_pt, right_pt - left_pt - right_gap, bot_pt - top_pt

    def add_bar_chart(
        chart_type: int,
        title: str,
        x_rng: str,
        y_rng: str,
        geom: tuple[float, float, float, float],
        lbl_fmt: str = "0.0%",
        gap_width: int = 75,
        bar_color_bgr: int | None = None,
    ) -> None:
        l_pt, t_pt, w_pt, h_pt = geom
        co = api.ChartObjects().Add(l_pt, t_pt, w_pt, h_pt)
        ch = co.Chart
        ch.ChartType = chart_type
        ch.HasLegend = False
        ser = ch.SeriesCollection().NewSeries()
        ser.Name = title
        ser.XValues = ws_calc.range(x_rng).api
        ser.Values = ws_calc.range(y_rng).api
        ser.Format.Fill.Solid()
        ser.Format.Fill.ForeColor.RGB = bar_color_bgr if bar_color_bgr is not None else bar_bgr
        ser.Format.Line.Visible = False
        ch.ChartGroups(1).GapWidth = gap_width
        ser.HasDataLabels = True
        dls = ser.DataLabels()
        dls.NumberFormat = lbl_fmt
        dls.Font.Name = font_name
        dls.Font.Size = 8
        dls.Font.Bold = True
        dls.Font.Color = _bgr_int(theme["text_dark"])
        try:
            dls.Position = 2  # xlLabelPositionOutsideEnd
        except Exception:
            pass
        _style_com_chart(co, theme, title, is_scatter=False)
        ch.Axes(2).MinimumScale = 0
        ch.Axes(2).TickLabels.NumberFormat = "0%"

    # --- Section 1: Why They Leave ---
    com_section_heading(sec1_r, "WHY THEY LEAVE")
    add_bar_chart(51, "Attrition Rate by Number of Projects", f"I{p_s}:I{p_e}", f"L{p_s}:L{p_e}", box_geom("B", "I", ch1_top, ch1_bot, right_gap=8.0))
    add_bar_chart(51, "Attrition Rate by Monthly Hours", f"I{h_s}:I{h_e}", f"L{h_s}:L{h_e}", box_geom("J", "Q", ch1_top, ch1_bot))
    add_bar_chart(51, "Attrition Rate by Satisfaction Level", f"I{s_s}:I{s_e}", f"L{s_s}:L{s_e}", box_geom("B", "I", ch2_top, ch2_bot, right_gap=8.0))
    add_bar_chart(51, "Attrition Rate by Years at Company", f"I{y_s}:I{y_e}", f"L{y_s}:L{y_e}", box_geom("J", "Q", ch2_top, ch2_bot))

    # Clean horizontal page break between Page 1 and Page 2
    api.HPageBreaks.Add(Before=ws_dash.range(f"A{sec2_r}").api)

    # --- Section 2: Types of Leavers ---
    com_section_heading(sec2_r, "TYPES OF LEAVERS")
    sc_geom = box_geom("B", "J", lt_hdr_r, lt_hdr_r + 14, right_gap=10.0)
    co_sc = api.ChartObjects().Add(*sc_geom)
    ch_sc = co_sc.Chart
    ch_sc.ChartType = -4169  # xlXYScatter
    for lbl, x_local, y_local in scatter_ranges:
        ser = ch_sc.SeriesCollection().NewSeries()
        ser.Name = lbl
        ser.XValues = ws_calc.range(x_local).api
        ser.Values = ws_calc.range(y_local).api
        color_bgr = _bgr_int(theme.get("scatter_colors", {}).get(lbl, theme["primary"]))
        ser.MarkerStyle = 8  # xlMarkerStyleCircle
        ser.MarkerSize = 5
        ser.MarkerBackgroundColor = color_bgr
        ser.MarkerForegroundColor = color_bgr
        ser.Format.Line.Visible = False
    _style_com_chart(co_sc, theme, "Satisfaction vs Evaluation (All Leavers — Unfiltered)", is_scatter=True)
    ch_sc.Axes(1).MinimumScale = 0.0
    ch_sc.Axes(1).MaximumScale = 1.0
    ch_sc.Axes(1).TickLabels.NumberFormat = "0.0"
    ch_sc.Axes(1).HasTitle = True
    ch_sc.Axes(1).AxisTitle.Text = "Satisfaction Level"
    ch_sc.Axes(1).AxisTitle.Format.TextFrame2.TextRange.Font.Size = 8.5
    ch_sc.Axes(1).AxisTitle.Format.TextFrame2.TextRange.Font.Bold = True
    ch_sc.Axes(1).AxisTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = _bgr_int(theme["text_muted"])
    ch_sc.Axes(2).MinimumScale = 0.3
    ch_sc.Axes(2).MaximumScale = 1.0
    ch_sc.Axes(2).TickLabels.NumberFormat = "0.0"
    ch_sc.Axes(2).HasTitle = True
    ch_sc.Axes(2).AxisTitle.Text = "Last Evaluation"
    ch_sc.Axes(2).AxisTitle.Format.TextFrame2.TextRange.Font.Size = 8.5
    ch_sc.Axes(2).AxisTitle.Format.TextFrame2.TextRange.Font.Bold = True
    ch_sc.Axes(2).AxisTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = _bgr_int(theme["text_muted"])
    ch_sc.HasLegend = True
    ch_sc.Legend.Position = -4107  # xlBottom
    ch_sc.Legend.IncludeInLayout = True
    ch_sc.Legend.Font.Name = font_name
    ch_sc.Legend.Font.Size = 8

    # Types of Leavers summary table (K:Q)
    ws_dash.range(f"K{lt_hdr_r}:M{lt_hdr_r}").merge()
    ws_dash.range(f"K{lt_hdr_r}").value = "Leaver Type"
    ws_dash.range(f"N{lt_hdr_r}:Q{lt_hdr_r}").value = [["Leavers", "Share", "Current*", "Attrition"]]
    hdr_t = ws_dash.range(f"K{lt_hdr_r}:Q{lt_hdr_r}")
    hdr_t.color = primary
    hdr_t.font.color = (255, 255, 255)
    hdr_t.font.bold = True
    hdr_t.font.size = 9
    hdr_t.api.VerticalAlignment = -4108
    ws_dash.range(f"K{lt_hdr_r}").api.IndentLevel = 1
    ws_dash.range(f"N{lt_hdr_r}:Q{lt_hdr_r}").api.HorizontalAlignment = -4152  # xlRight

    for i in range(5):
        dst_r = lt_hdr_r + 1 + i
        src_r = lt_s + i
        ws_dash.range(f"K{dst_r}:M{dst_r}").merge()
        ws_dash.range(f"K{dst_r}").formula = f"={cs}!$I${src_r}"
        ws_dash.range(f"N{dst_r}:Q{dst_r}").formula = [[f"={cs}!$J${src_r}", f"={cs}!$K${src_r}", f"={cs}!$L${src_r}", f"={cs}!$M${src_r}"]]
        row_rng = ws_dash.range(f"K{dst_r}:Q{dst_r}")
        row_rng.font.size = 9
        row_rng.api.VerticalAlignment = -4108
        ws_dash.range(f"K{dst_r}").api.IndentLevel = 1
        ws_dash.range(f"K{dst_r}").font.bold = True
        ws_dash.range(f"N{dst_r}").number_format = "#,##0"
        ws_dash.range(f"O{dst_r}").number_format = "0.0%"
        ws_dash.range(f"P{dst_r}").number_format = "#,##0"
        ws_dash.range(f"Q{dst_r}").number_format = "0.0%"
        ws_dash.range(f"N{dst_r}:Q{dst_r}").api.HorizontalAlignment = -4152
        if i == 4:
            row_rng.color = primary_light
            row_rng.font.bold = True
            row_rng.font.color = primary
            _apply_com_box_border(row_rng, primary_bgr, top_bgr=primary_bgr)
        else:
            row_rng.color = card_bg if i % 2 == 0 else (248, 250, 252)
            _apply_com_box_border(row_rng, border_bgr)

    # Pattern Rules Legend Box
    rk_hdr = lt_hdr_r + 7
    ws_dash.range(f"K{rk_hdr}:Q{rk_hdr}").merge()
    ws_dash.range(f"K{rk_hdr}:Q{rk_hdr}").color = note_bg
    _apply_com_box_border(ws_dash.range(f"K{rk_hdr}:Q{rk_hdr}"), border_bgr)
    ws_dash.range(f"K{rk_hdr}").value = "Pattern Rules (in order; *Current = stayers in pattern)"
    ws_dash.range(f"K{rk_hdr}").font.size = 8
    ws_dash.range(f"K{rk_hdr}").font.bold = True
    ws_dash.range(f"K{rk_hdr}").font.color = primary
    ws_dash.range(f"K{rk_hdr}").api.VerticalAlignment = -4108
    ws_dash.range(f"K{rk_hdr}").api.IndentLevel = 1

    rule_fmls = [
        f'="1. {lt["underused"]["label"]}: "&{cs}!$B$8&" projects & eval ≤ "&TEXT({cs}!$B$9,"0.00")',
        f'="2. {lt["burned_out"]["label"]}: "&{cs}!$B$10&"+ projects & satisfaction ≤ "&TEXT({cs}!$B$11,"0.00")',
        f'="3. {lt["satisfied_high_performer"]["label"]}: sat ≥ "&TEXT({cs}!$B$12,"0.00")&" & eval ≥ "&TEXT({cs}!$B$13,"0.00")',
        f'="4. {lt["other"]["label"]}: all remaining employees"',
    ]
    for idx, rfml in enumerate(rule_fmls):
        rr = rk_hdr + 1 + idx
        ws_dash.range(f"K{rr}:Q{rr}").merge()
        ws_dash.range(f"K{rr}:Q{rr}").color = card_bg
        _apply_com_box_border(ws_dash.range(f"K{rr}:Q{rr}"), border_bgr)
        ws_dash.range(f"K{rr}").formula = rfml
        ws_dash.range(f"K{rr}").font.size = 8
        ws_dash.range(f"K{rr}").font.color = text_muted
        ws_dash.range(f"K{rr}").api.VerticalAlignment = -4108
        ws_dash.range(f"K{rr}").api.IndentLevel = 1

    # --- Section 3: Where They Leave ---
    com_section_heading(sec3_r, "WHERE THEY LEAVE")
    add_bar_chart(57, "Attrition Rate by Department (Highest First)", f"J{ds_s}:J{ds_e}", f"M{ds_s}:M{ds_e}", box_geom("B", "I", ch3_top, ch3_bot, right_gap=8.0), gap_width=55)
    add_bar_chart(51, "Attrition by Salary", f"I{sal_s}:I{sal_e}", f"L{sal_s}:L{sal_e}", box_geom("J", "M", ch3_top, ch3_bot, right_gap=8.0))
    add_bar_chart(51, "Attrition by Promotion", f"I{pr_s}:I{pr_e}", f"L{pr_s}:L{pr_e}", box_geom("N", "Q", ch3_top, ch3_bot))

    # --- Data Quality Note Banner ---
    note_rng = ws_dash.range(f"B{note_r}:Q{note_r}")
    note_rng.merge()
    note_rng.color = note_bg
    _apply_com_box_border(note_rng, border_bgr, left_bgr=primary_bgr)
    nc = ws_dash.range(f"B{note_r}")
    nc.formula = (
        f'="Data quality note (all employees, unfiltered): "&TEXT({cs}!$B$28,"#,##0")'
        f'&" repeated rows detected out of "&TEXT({cs}!$B$27,"#,##0")'
        f'&" total rows.   Attrition counting every row: "&TEXT({cs}!$B$30,"0.0%")'
        f'&"   |   Without repeated rows: "&TEXT({cs}!$B$31,"0.0%")&"."'
    )
    nc.font.color = text_dark
    nc.font.size = 9.5
    nc.api.VerticalAlignment = -4108
    nc.api.IndentLevel = 1

    # --- Landscape Print Setup ---
    ps = api.PageSetup
    ps.Orientation = 2  # xlLandscape
    ps.PaperSize = 1  # xlPaperLetter
    ps.Zoom = False
    ps.FitToPagesWide = 1
    ps.FitToPagesTall = False
    ps.LeftMargin = 22
    ps.RightMargin = 22
    ps.TopMargin = 22
    ps.BottomMargin = 22
    ps.CenterHorizontally = True
    ps.PrintArea = f"B2:Q{note_r}"


# ---------------------------------------------------------------------------
# Single-File Pipeline
# ---------------------------------------------------------------------------


def process_workbook(input_path: Path, output_path: Path, config: dict[str, Any]) -> str:
    """Process one .xlsx workbook. Returns the engine used ('openpyxl' or 'xlwings')."""
    if not input_path.exists():
        raise DashboardError(f"Input file not found: {input_path}")
    if input_path.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise DashboardError(f"Unsupported file type '{input_path.suffix}'. Please provide an .xlsx file.")

    filter_mode = str(config.get("filter_mode", "slicers")).strip().lower()
    if filter_mode not in {"slicers", "dropdowns"}:
        raise DashboardError(f"Invalid filter_mode '{filter_mode}'. Use 'slicers' or 'dropdowns'.")

    gen_names = set(get_generated_sheet_names(config))
    inspection = inspect_workbook_objects(input_path, gen_names)
    data = detect_and_prepare_data(input_path, config)

    if filter_mode == "slicers":
        if not is_excel_available():
            raise ProtectedWorkbookError(
                "Slicer mode requires installed Microsoft Excel and xlwings. "
                "Install them, or run with --dropdowns (or set filter_mode: dropdowns in config.yaml)."
            )
        build_with_xlwings(input_path, output_path, data, config, filter_mode="slicers")
        engine = "xlwings (slicers)"
    elif inspection.has_protected_objects:
        items = ", ".join(inspection.issues)
        LOG.info("Detected existing objects (%s) in '%s'; switching to Excel/xlwings.", items, input_path.name)
        if not is_excel_available():
            raise ProtectedWorkbookError(
                f"Cannot safely process '{input_path.name}' with openpyxl because these existing "
                f"items on your original sheets would be lost: {items}. "
                f"Install xlwings and Microsoft Excel to preserve them."
            )
        build_with_xlwings(input_path, output_path, data, config, filter_mode="dropdowns")
        engine = "xlwings"
    else:
        build_with_openpyxl(input_path, output_path, data, config)
        engine = "openpyxl"

    LOG.info(
        "Created '%s' (%s rows, %s leavers, %s repeated) using %s.",
        output_path,
        f"{len(data.rows):,}",
        f"{data.leaver_count:,}",
        f"{data.repeated_count:,}",
        engine,
    )
    return engine


def is_candidate_excel_file(path: Path) -> bool:
    name = path.name
    if name.startswith("~$") or name.startswith("."):
        return False
    return path.is_file() and path.suffix.lower() in {".xlsx", ".xlsm"}


def wait_until_file_ready(
    path: Path,
    poll_interval: float = 0.5,
    stable_checks: int = 2,
    max_wait_seconds: float = 60.0,
) -> bool:
    """Wait until a newly copied .xlsx file stops growing and is a readable zip archive."""
    deadline = time.monotonic() + max_wait_seconds
    last_size = -1
    stable_count = 0

    while time.monotonic() < deadline:
        if not path.exists():
            time.sleep(poll_interval)
            continue
        try:
            size = path.stat().st_size
        except OSError:
            time.sleep(poll_interval)
            continue

        if size > 0 and size == last_size:
            stable_count += 1
        else:
            stable_count = 0
            last_size = size

        if stable_count >= stable_checks:
            try:
                with path.open("rb") as fh:
                    fh.read(4)
                if zipfile.is_zipfile(path):
                    with zipfile.ZipFile(path, "r") as zf:
                        if "xl/workbook.xml" in zf.namelist():
                            return True
            except (OSError, zipfile.BadZipFile):
                pass
        time.sleep(poll_interval)
    return False


def process_all_in_input(config: dict[str, Any], base_dir: Path) -> int:
    input_dir = base_dir / config["paths"]["input_dir"]
    output_dir = base_dir / config["paths"]["output_dir"]
    input_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    files = sorted(p for p in input_dir.iterdir() if is_candidate_excel_file(p))
    if not files:
        LOG.info("No .xlsx files found in '%s'. Place a file there and re-run.", input_dir)
        return 0

    errors = 0
    for fpath in files:
        out_path = output_dir / fpath.name
        try:
            process_workbook(fpath, out_path, config)
        except DashboardError as exc:
            LOG.error("FAILED '%s': %s", fpath.name, exc)
            errors += 1
        except Exception as exc:  # pragma: no cover - defensive log
            LOG.exception("Unexpected error processing '%s': %s", fpath.name, exc)
            errors += 1
    return 1 if errors else 0


class _ExcelWatchHandler(FileSystemEventHandler):
    def __init__(self, config: dict[str, Any], output_dir: Path) -> None:
        super().__init__()
        self.config = config
        self.output_dir = output_dir
        self._in_progress: set[Path] = set()
        watch_cfg = config.get("watch", {})
        self.poll = float(watch_cfg.get("poll_interval_seconds", 0.5))
        self.stable = int(watch_cfg.get("stable_checks", 2))
        self.max_wait = float(watch_cfg.get("max_wait_seconds", 60))

    def _handle(self, raw_path: str | bytes) -> None:
        path = Path(os.fsdecode(raw_path))
        if path.name.startswith("~$") or path.name.startswith("."):
            return
        if path.suffix.lower() not in {".xlsx", ".xlsm"}:
            return
        resolved = path.resolve()
        if resolved in self._in_progress:
            return
        self._in_progress.add(resolved)
        try:
            LOG.info("Detected '%s'; waiting for copy to complete...", path.name)
            if not wait_until_file_ready(path, self.poll, self.stable, self.max_wait):
                LOG.warning("Timed out waiting for '%s' to become readable.", path.name)
                return
            out_path = self.output_dir / path.name
            process_workbook(path, out_path, self.config)
        except DashboardError as exc:
            LOG.error("FAILED '%s': %s", path.name, exc)
        except Exception as exc:
            LOG.exception("Unexpected error processing '%s': %s", path.name, exc)
        finally:
            self._in_progress.discard(resolved)

    def on_created(self, event: Any) -> None:
        if not event.is_directory:
            self._handle(event.src_path)

    def on_moved(self, event: Any) -> None:
        if not event.is_directory:
            self._handle(event.dest_path)


def watch_input_folder(config: dict[str, Any], base_dir: Path) -> None:
    if Observer is None:
        raise DashboardError("The 'watchdog' package is required for --watch mode. Run: pip install watchdog")

    input_dir = base_dir / config["paths"]["input_dir"]
    output_dir = base_dir / config["paths"]["output_dir"]
    input_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    if config.get("watch", {}).get("scan_existing_on_start", False):
        process_all_in_input(config, base_dir)

    handler = _ExcelWatchHandler(config, output_dir)
    observer = Observer()
    observer.schedule(handler, str(input_dir), recursive=False)
    observer.start()
    LOG.info("Watching '%s' for new .xlsx files (press Ctrl+C to stop)...", input_dir)
    try:
        while True:
            time.sleep(0.5)
    except KeyboardInterrupt:
        LOG.info("Stopping watcher...")
    finally:
        observer.stop()
        observer.join()


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Add a native, formula-driven HR attrition dashboard to Excel files in input/."
    )
    parser.add_argument(
        "--watch",
        action="store_true",
        help="Watch the input folder and process new .xlsx files as they arrive.",
    )
    mode_group = parser.add_mutually_exclusive_group()
    mode_group.add_argument(
        "--slicers",
        action="store_true",
        help="Use clickable native Excel slicers (requires installed Microsoft Excel).",
    )
    mode_group.add_argument(
        "--dropdowns",
        action="store_true",
        help="Use data-validation dropdown cells instead of slicers.",
    )
    parser.add_argument(
        "--config",
        default="config.yaml",
        help="Path to config.yaml (default: config.yaml).",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s", datefmt="%H:%M:%S")
    args = parse_args(argv)
    config_path = Path(args.config).resolve()
    base_dir = config_path.parent
    try:
        config = load_config(config_path)
        if args.slicers:
            config["filter_mode"] = "slicers"
        elif args.dropdowns:
            config["filter_mode"] = "dropdowns"
        if args.watch:
            watch_input_folder(config, base_dir)
            return 0
        return process_all_in_input(config, base_dir)
    except DashboardError as exc:
        LOG.error("%s", exc)
        return 1


if __name__ == "__main__":
    sys.exit(main())

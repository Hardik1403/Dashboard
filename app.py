#!/usr/bin/env python3
"""Streamlit Web UI for Universal Excel Auto-Dashboard Generator.

Run with:
    streamlit run app.py
"""

from __future__ import annotations

import re
import tempfile
from pathlib import Path
from typing import Any

import pandas as pd
import plotly.express as px
import streamlit as st

import importlib
import make_dashboard as hr_mod
import universal_dashboard as ud

# Ensure Streamlit hot-reloads pick up newly added helpers if the server was already running
if not hasattr(ud, "auto_detect_theme"):
    ud = importlib.reload(ud)

ROOT = Path(__file__).resolve().parent
CONFIG_PATH = ROOT / "config.yaml"
OUTPUT_DIR = ROOT / "output"

st.set_page_config(
    page_title="Auto Excel Dashboard Generator",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Clean modern CSS matching the Excel theme
st.markdown(
    """
    <style>
    .hero-box {
        background: linear-gradient(120deg, #1E3A8A 0%, #2563EB 65%, #0EA5E9 100%);
        padding: 1.4rem 1.8rem;
        border-radius: 14px;
        color: white;
        margin-bottom: 1.2rem;
        box-shadow: 0 4px 18px rgba(30, 58, 138, 0.18);
    }
    .hero-box h1 { margin: 0; font-size: 1.85rem; font-weight: 700; color: white; }
    .hero-box p { margin: 0.35rem 0 0 0; font-size: 0.98rem; color: #E0F2FE; }
    .kpi-card {
        background: white;
        border-radius: 12px;
        padding: 0.95rem 1.1rem;
        border: 1px solid #E2E8F0;
        border-top: 4px solid #2563EB;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.04);
    }
    .kpi-label { font-size: 0.72rem; font-weight: 700; letter-spacing: 0.05em; color: #64748B; text-transform: uppercase; }
    .kpi-value { font-size: 1.65rem; font-weight: 700; color: #1E3A8A; margin-top: 0.2rem; }
    .kpi-sub { font-size: 0.78rem; color: #64748B; margin-top: 0.15rem; }
    .swatch { display: inline-block; width: 12px; height: 12px; border-radius: 3px; margin-right: 4px; vertical-align: middle; }
    </style>
    """,
    unsafe_allow_html=True,
)

# Remove static top hero box so dynamic hero_slot renders cleanly per dataset
def _nice_title_from_filename(filename: str) -> str:
    stem = Path(filename).stem
    stem = re.sub(r"[_\-]+", " ", stem).strip()
    return f"{stem} Dashboard" if "dashboard" not in stem.lower() else stem


def _format_num(val: float | int | None, is_pct: bool = False) -> str:
    if val is None or pd.isna(val):
        return "—"
    if is_pct:
        return f"{val * 100:.1f}%"
    if abs(val) >= 1_000_000:
        return f"{val / 1_000_000:.2f}M"
    if abs(val) >= 1_000:
        return f"{val:,.0f}"
    if float(val).is_integer():
        return f"{int(val):,}"
    return f"{val:,.2f}"


# Load HR config if available (for specialized auto-detection)
hr_config: dict[str, Any] | None = None
if CONFIG_PATH.exists():
    try:
        hr_config = hr_mod.load_config(CONFIG_PATH)
    except Exception:
        hr_config = None

excel_ready = hr_mod.is_excel_available()

# --- Sidebar: Upload & Global Appearance ---
with st.sidebar:
    st.header("1. Upload File")
    uploaded = st.file_uploader(
        "Drop any Excel or CSV file",
        type=["xlsx", "xlsm", "csv"],
        help="Your original file is never modified.",
    )

    st.divider()
    st.header("2. Dashboard Style")
    theme_choices = ["✨ Auto-Match (Creative)"] + list(ud.THEMES.keys())
    if "shuffled_theme" not in st.session_state:
        st.session_state["shuffled_theme"] = None

    selected_theme_opt = st.selectbox(
        "Colour Theme",
        theme_choices,
        index=0,
        help="Auto-Match picks a fresh creative palette tailored to your data (Sales, Finance, HR, Marketing, Education, Healthcare, Ops, Tech, or unique hash for custom files).",
    )
    if st.button("🎲 Surprise Me (Shuffle Theme)", use_container_width=True):
        import random
        pool = list(ud.THEMES.keys())
        cur = st.session_state.get("shuffled_theme")
        choices = [t for t in pool if t != cur] or pool
        st.session_state["shuffled_theme"] = random.choice(choices)
    if selected_theme_opt != "✨ Auto-Match (Creative)":
        st.session_state["shuffled_theme"] = None

    filter_choices = ["Native Excel Slicers (Interactive)", "Data-Validation Dropdowns (Portable)"]
    default_filter_idx = 0 if excel_ready else 1
    filter_choice = st.radio(
        "Filter Style",
        filter_choices,
        index=default_filter_idx,
        help="Slicers create clickable button filters in Excel (requires installed Microsoft Excel). Dropdowns work everywhere.",
    )
    filter_mode = "slicers" if filter_choice.startswith("Native") else "dropdowns"
    if filter_mode == "slicers" and not excel_ready:
        st.warning("Microsoft Excel/xlwings was not detected — switch to Dropdowns mode to build without Excel.")

    st.divider()
    st.caption("Finished workbooks are also saved automatically to the `output/` folder.")

# Placeholder for dynamic hero header (rendered once theme is resolved below)
hero_slot = st.empty()
swatch_slot = st.sidebar.empty()

def _render_hero(theme_dict: dict[str, Any], emoji: str = "📊", heading: str = "Universal Excel Auto-Dashboard", badge: str = "") -> None:
    badge_html = (
        f'<span style="background:rgba(255,255,255,0.2);padding:0.2rem 0.65rem;border-radius:999px;'
        f'font-size:0.78rem;margin-left:0.6rem;vertical-align:middle;">{badge}</span>'
        if badge else ""
    )
    hero_slot.markdown(
        f'<div class="hero-box" style="background:linear-gradient(120deg, #{theme_dict["primary"]} 0%, '
        f'#{theme_dict["primary_mid"]} 65%, #{theme_dict["accent_3"]} 100%);">'
        f'<h1>{emoji} {heading}{badge_html}</h1>'
        f'<p>Upload <b>any</b> Excel (.xlsx / .xlsm) or CSV file of <b>any</b> title — get a live, creatively styled native Excel dashboard while keeping your original sheets untouched.</p>'
        f'</div>',
        unsafe_allow_html=True,
    )

def _render_swatches(t_name: str, theme_dict: dict[str, Any], domain_note: str = "") -> None:
    extra = f" · {domain_note}" if domain_note else ""
    swatch_slot.markdown(
        f'<span class="swatch" style="background:#{theme_dict["primary"]}"></span>'
        f'<span class="swatch" style="background:#{theme_dict["primary_mid"]}"></span>'
        f'<span class="swatch" style="background:#{theme_dict["accent_1"]}"></span>'
        f'<span class="swatch" style="background:#{theme_dict["accent_3"]}"></span>'
        f'<span class="swatch" style="background:#{theme_dict["accent_4"]}"></span> '
        f'<span style="font-size:0.82rem;color:#475569;"><b>{t_name}</b>{extra}</span>',
        unsafe_allow_html=True,
    )

# --- Empty State ---
if uploaded is None:
    default_t = st.session_state.get("shuffled_theme") or "Royal Indigo"
    _render_hero(ud.THEMES[default_t], "📊", "Universal Excel Auto-Dashboard")
    _render_swatches(default_t, ud.THEMES[default_t], "Auto-matches your data")
    c1, c2, c3 = st.columns(3)
    with c1:
        st.info("**Any Spreadsheet Works**\n\nSales reports, finance trackers, marketing funnels, inventory, HR rosters, survey data, student marks — any headers, any size.")
    with c2:
        st.success("**100% Native Excel**\n\nReal editable Excel charts, live `COUNTIFS` / `SUMIFS` / `AVERAGEIFS` formulas, and clickable slicers. Zero macros, zero Microsoft 365 functions.")
    with c3:
        st.warning("**Original Data Protected**\n\nYour original sheets stay completely untouched (even charts, images, pivot tables, and macros are preserved via Excel).")
    st.markdown("👈 **Upload a file in the sidebar to begin.**")
    st.stop()

# Save uploaded file to a temp path keyed by filename + byte length so reruns stay fast
tmp_dir = Path(tempfile.gettempdir()) / "auto_dash_uploads"
tmp_dir.mkdir(parents=True, exist_ok=True)
safe_name = Path(uploaded.name).name
uploaded_bytes = uploaded.getvalue()
src_path = tmp_dir / safe_name
if (not src_path.exists()) or (src_path.stat().st_size != len(uploaded_bytes)):
    src_path.write_bytes(uploaded_bytes)

# --- Sheet & Header Selection ---
try:
    sheets_info = ud.list_candidate_sheets(src_path)
except Exception as exc:
    st.error(f"Could not read `{safe_name}`: {exc}")
    st.stop()

if not sheets_info:
    st.error("This workbook has no readable data sheets.")
    st.stop()

sheet_names = [s[0] for s in sheets_info]
best_sheet_idx = int(max(range(len(sheets_info)), key=lambda i: sheets_info[i][1] * max(sheets_info[i][2], 1)))

col_sh, col_hdr, col_title = st.columns([1.2, 0.7, 2.1])
with col_sh:
    chosen_sheet = st.selectbox("Data Sheet", sheet_names, index=best_sheet_idx)
with col_hdr:
    auto_hdr = ud.detect_best_header_row(src_path, chosen_sheet)
    header_row = int(st.number_input("Header Row", min_value=1, max_value=50, value=auto_hdr, step=1))
with col_title:
    dash_title = st.text_input("Dashboard Title", value=_nice_title_from_filename(safe_name))

try:
    profile = ud.profile_sheet(src_path, chosen_sheet, header_row, hr_config=hr_config)
except Exception as exc:
    st.error(f"Could not analyze sheet `{chosen_sheet}`: {exc}")
    st.stop()

if len(profile.df) == 0:
    st.error("The selected sheet & header row produced 0 data rows. Try adjusting the Header Row number.")
    st.stop()

# Resolve creative per-dataset theme dynamically!
auto_t_name, domain_label, domain_emoji = ud.auto_detect_theme(dash_title, list(profile.df.columns))
if st.session_state.get("shuffled_theme"):
    theme_name = st.session_state["shuffled_theme"]
    theme_badge = f"{theme_name} (Shuffled)"
elif selected_theme_opt == "✨ Auto-Match (Creative)":
    theme_name = auto_t_name
    theme_badge = f"{domain_label} · {theme_name}"
else:
    theme_name = selected_theme_opt
    theme_badge = theme_name
theme = ud.THEMES[theme_name]
_render_hero(theme, domain_emoji, dash_title or "Universal Excel Auto-Dashboard", theme_badge)
_render_swatches(theme_name, theme, domain_label if selected_theme_opt == "✨ Auto-Match (Creative)" else "")

# Offer specialized HR mode automatically ONLY when file matches the HR schema
builder_mode = "Universal Auto-Dashboard"
if profile.is_hr_attrition and hr_config is not None:
    st.success("Detected **HR Attrition** columns! You can use the specialized HR Attrition Dashboard or the Universal Auto-Dashboard.")
    builder_mode = st.radio(
        "Dashboard Template",
        ["Specialized HR Attrition Dashboard", "Universal Auto-Dashboard"],
        horizontal=True,
    )

# --- Summary Badges ---
m1, m2, m3, m4, m5 = st.columns(5)
m1.metric("Rows", f"{len(profile.df):,}")
m2.metric("Columns", f"{len(profile.df.columns)}")
m3.metric("Numeric Measures", f"{len(profile.measures)}")
m4.metric("Categories / Slicers", f"{len(profile.categories)}")
m5.metric("Exact Duplicates", f"{profile.duplicate_count:,}")

with st.expander("Preview Data & Detected Column Types", expanded=False):
    st.caption(
        f"**Measures:** {', '.join(profile.measures) or 'None'}  |  "
        f"**Categories:** {', '.join(profile.categories) or 'None'}  |  "
        f"**Dates:** {', '.join(profile.dates) or 'None'}  |  "
        f"**Binary Flags:** {', '.join(profile.flags) or 'None'}"
    )
    st.dataframe(profile.df.head(20), use_container_width=True)

# --- Customize Universal Plan ---
plan: ud.DashboardPlan | None = None
if builder_mode == "Universal Auto-Dashboard":
    dplan = ud.default_plan(profile, dash_title, filter_mode=filter_mode, theme_name=theme_name)
    st.subheader("Customize Your Dashboard")
    st.caption("Smart defaults are pre-selected — tweak anything below or jump straight to **Generate Excel Dashboard**.")

    c_left, c_right = st.columns(2)
    with c_left:
        all_slicer_opts = list(dict.fromkeys(profile.categories + profile.flags))
        slicer_cols = st.multiselect(
            "Clickable Slicers / Filters (up to 4)",
            options=all_slicer_opts,
            default=[c for c in dplan.slicer_cols if c in all_slicer_opts][:4],
            max_selections=4,
            help="Adding fewer than 4 automatically includes a Duplicate Rows filter if duplicates exist.",
        )

        chart_cats = st.multiselect(
            "Breakdown Charts (up to 4; first is sorted highest-first)",
            options=all_slicer_opts,
            default=[c for c in dplan.chart_categories if c in all_slicer_opts][:4],
            max_selections=4,
        )

        date_options = ["(None)"] + profile.dates
        date_idx = date_options.index(dplan.date_col) if dplan.date_col in date_options else 0
        date_pick = st.selectbox("Date Column (for monthly trend chart)", date_options, index=date_idx)
        date_col = None if date_pick == "(None)" else date_pick

    with c_right:
        measure_opts = ["(None)"] + profile.measures
        agg_opts = ["SUM", "AVERAGE", "COUNT"]

        def kpi_picker(label: str, default_col: str | None, default_agg: str, key_prefix: str) -> tuple[str | None, str]:
            a, b = st.columns([2, 1])
            with a:
                idx = measure_opts.index(default_col) if default_col in measure_opts else 0
                picked = st.selectbox(label, measure_opts, index=idx, key=f"{key_prefix}_col")
            with b:
                aidx = agg_opts.index(default_agg) if default_agg in agg_opts else 0
                agg = st.selectbox("Calc", agg_opts, index=aidx, key=f"{key_prefix}_agg")
            return (None if picked == "(None)" else picked), agg

        p_m, p_a = kpi_picker("Primary KPI (also powers charts)", dplan.primary_measure, dplan.primary_agg, "kpi1")
        s_m, s_a = kpi_picker("Secondary KPI", dplan.secondary_measure, dplan.secondary_agg, "kpi2")
        t_m, t_a = kpi_picker("Tertiary KPI", dplan.tertiary_measure, dplan.tertiary_agg, "kpi3")

    plan = ud.DashboardPlan(
        title=dash_title.strip() or "Excel Auto Dashboard",
        sheet_name=chosen_sheet,
        header_row=header_row,
        slicer_cols=slicer_cols,
        primary_measure=p_m,
        primary_agg=p_a,
        secondary_measure=s_m,
        secondary_agg=s_a,
        tertiary_measure=t_m,
        tertiary_agg=t_a,
        chart_categories=chart_cats,
        date_col=date_col,
        filter_mode=filter_mode,
        theme_name=theme_name,
    )

    # --- Live In-App Visual Preview (matches the Excel dashboard!) ---
    st.divider()
    st.subheader("Live Preview")
    kcols = st.columns(4)
    kpi_preview: list[tuple[str, str, str, str]] = [
        ("TOTAL RECORDS", f"{len(profile.df):,}", f"of {len(profile.df):,} rows", theme["accent_1"]),
    ]
    for col_m, agg_m, acc_key in [(p_m, p_a, "accent_2"), (s_m, s_a, "accent_3"), (t_m, t_a, "accent_4")]:
        if col_m and col_m in profile.df.columns:
            ser = pd.to_numeric(profile.df[col_m], errors="coerce").dropna()
            val = ser.sum() if agg_m == "SUM" else (ser.mean() if agg_m == "AVERAGE" else ser.count())
            is_pct = ud._is_pct_metric(col_m, profile, agg_m)
            lbl = f"{'AVG' if agg_m == 'AVERAGE' else ('TOTAL' if agg_m == 'SUM' else 'COUNT')} {col_m}"
            kpi_preview.append((lbl, _format_num(val, is_pct), f"{agg_m.title()} of {col_m}", theme[acc_key]))
        else:
            kpi_preview.append(("UNIQUE ROWS", f"{len(profile.df) - profile.duplicate_count:,}", "No exact duplicate", theme[acc_key]))

    for col_ui, (lbl, val_txt, sub_txt, acc_hex) in zip(kcols, kpi_preview):
        col_ui.markdown(
            f'<div class="kpi-card" style="border-top-color:#{acc_hex}">'
            f'<div class="kpi-label">{lbl}</div>'
            f'<div class="kpi-value" style="color:#{theme["primary"]}">{val_txt}</div>'
            f'<div class="kpi-sub">{sub_txt}</div>'
            f"</div>",
            unsafe_allow_html=True,
        )

    # Show rich interactive preview charts (Ranked Bar + Donut + Accent Column + Trend!)
    if chart_cats:
        st.write("")
        accent_hexes = [theme["primary_mid"], theme["accent_3"], theme["accent_4"], theme["accent_1"]]
        slice_hexes = [f"#{theme['primary']}", f"#{theme['primary_mid']}", f"#{theme['accent_3']}", f"#{theme['accent_4']}", f"#{theme['accent_1']}"]
        preview_cats = chart_cats[:4]
        for row_start in range(0, len(preview_cats), 2):
            row_cats = preview_cats[row_start : row_start + 2]
            pcols = st.columns(len(row_cats))
            for local_i, cat in enumerate(row_cats):
                idx = row_start + local_i
                tmp_df = profile.df.copy()
                if p_m and p_m in tmp_df.columns:
                    tmp_df[p_m] = pd.to_numeric(tmp_df[p_m], errors="coerce")
                    grouped = (
                        tmp_df.groupby(cat, dropna=True)[p_m]
                        .agg("sum" if p_a == "SUM" else ("mean" if p_a == "AVERAGE" else "count"))
                        .sort_values(ascending=False)
                        .head(10)
                        .reset_index()
                    )
                    y_col = p_m
                    y_title = f"{p_a.title()} {p_m}"
                else:
                    grouped = tmp_df[cat].value_counts().head(10).reset_index()
                    grouped.columns = [cat, "Count"]
                    y_col = "Count"
                    y_title = "Count"

                use_donut = (idx == 1 and 2 <= len(grouped) <= 5 and p_a in ("SUM", "COUNT"))
                if use_donut:
                    fig = px.pie(
                        grouped,
                        names=cat,
                        values=y_col,
                        hole=0.55,
                        title=f"{y_title} by {cat}",
                        color_discrete_sequence=slice_hexes,
                    )
                    fig.update_traces(textposition="inside", textinfo="percent")
                else:
                    fig = px.bar(
                        grouped,
                        x=y_col if idx in (0, 3) else cat,
                        y=cat if idx in (0, 3) else y_col,
                        orientation="h" if idx in (0, 3) else "v",
                        title=f"{y_title} by {cat}",
                        color_discrete_sequence=[f"#{accent_hexes[idx % len(accent_hexes)]}"],
                    )
                    if idx in (0, 3):
                        fig.update_yaxes(autorange="reversed")
                fig.update_layout(height=300, margin=dict(l=10, r=10, t=42, b=10), plot_bgcolor="white", paper_bgcolor="white")
                pcols[local_i].plotly_chart(fig, use_container_width=True)

        if date_col and date_col in profile.df.columns:
            dt_df = profile.df.copy()
            dt_df["_period"] = pd.to_datetime(dt_df[date_col], errors="coerce").dt.strftime("%Y-%m")
            dt_df = dt_df.dropna(subset=["_period"])
            if dt_df["_period"].nunique() >= 2:
                if p_m and p_m in dt_df.columns:
                    dt_df[p_m] = pd.to_numeric(dt_df[p_m], errors="coerce")
                    t_grp = dt_df.groupby("_period")[p_m].agg("sum" if p_a == "SUM" else ("mean" if p_a == "AVERAGE" else "count")).reset_index()
                    ty = p_m
                else:
                    t_grp = dt_df.groupby("_period").size().reset_index(name="Count")
                    ty = "Count"
                fig_t = px.area(t_grp.sort_values("_period"), x="_period", y=ty, markers=True, title=f"{ty} Trend Over Time", color_discrete_sequence=[f"#{theme['primary_mid']}"])
                fig_t.update_layout(height=280, margin=dict(l=10, r=10, t=40, b=10), plot_bgcolor="white", paper_bgcolor="white", xaxis_title="")
                st.plotly_chart(fig_t, use_container_width=True)

# --- Generate & Download Excel Dashboard ---
st.divider()
gen_btn = st.button("🚀 Generate Excel Dashboard", type="primary", use_container_width=True)

# Track generated workbook in session_state so download button stays visible across reruns
state_key = "generated_file_info"
if gen_btn:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    out_ext = ".xlsx" if src_path.suffix.lower() == ".csv" else src_path.suffix
    out_name = f"{Path(safe_name).stem}{out_ext}"
    out_path = OUTPUT_DIR / out_name

    with st.spinner("Building your native Excel dashboard (formulas, charts, and slicers)..."):
        try:
            if builder_mode == "Specialized HR Attrition Dashboard" and hr_config is not None:
                run_cfg = dict(hr_config)
                run_cfg["filter_mode"] = filter_mode
                merged_theme = dict(hr_config["theme"])
                merged_theme.update({
                    "primary": theme["primary"],
                    "primary_mid": theme["primary_mid"],
                    "primary_light": theme["primary_light"],
                    "accent_teal": theme["accent_3"],
                    "accent_coral": theme["accent_1"],
                    "accent_indigo": theme["accent_4"],
                    "surface": theme["surface"],
                    "note_bg": theme["note_bg"],
                    "filter_bg": theme["filter_bg"],
                })
                run_cfg["theme"] = merged_theme
                engine = hr_mod.process_workbook(src_path, out_path, run_cfg)
            else:
                assert plan is not None
                engine = ud.generate_universal_dashboard(src_path, out_path, profile, plan)
            st.session_state[state_key] = {
                "path": str(out_path),
                "name": out_name,
                "engine": engine,
                "title": dash_title,
                "bytes": out_path.read_bytes(),
            }
        except Exception as exc:
            st.error(f"Could not generate dashboard: {exc}")
            st.stop()

if state_key in st.session_state:
    info = st.session_state[state_key]
    st.success(f"Dashboard **`{info['title']}`** created using **{info['engine']}** and saved to `output/{info['name']}`!")
    st.download_button(
        label=f"⬇️ Download {info['name']}",
        data=info["bytes"],
        file_name=info["name"],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

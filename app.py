"""
لوحة تقارير الإنتاج  -  Production Reporting Dashboard (Arabic, RTL)
===================================================================

A Streamlit app that analyses an uploaded production Excel workbook and offers:

* four analysis tabs (Executive summary, Performance, Workers, Data table),
* global sidebar filters that drive every tab and every export,
* a styled, right-to-left multi-sheet Excel export (xlsxwriter),
* a multi-page Arabic PDF report (fpdf2 + text shaping) with Plotly charts
  rendered to PNG via kaleido, and
* a personal PDF / Excel report for every worker, plus a ZIP of all of them.

Run:  streamlit run app.py

Internally every column has a fixed English name (the COL_xxx constants) so the
code stays readable; DISPLAY_NAMES translates them to Arabic for the screen,
the Excel file and the PDF. To adapt the app to another workbook, edit the
"COLUMN CONFIGURATION" block only.
"""

from __future__ import annotations

import hashlib
import io
import logging
import os
import re
import tempfile
import zipfile
from datetime import date, datetime, timedelta

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import plotly.io as pio
import streamlit as st
from fpdf import FPDF
from fpdf.enums import XPos, YPos

logging.getLogger("fontTools").setLevel(logging.ERROR)   # silence font-subsetting chatter in the PDF step

# =============================================================================
# 1. COLUMN CONFIGURATION
# =============================================================================
COL_DATE = "Date"                         # required - production date
COL_MACHINE = "Machine_ID"                # required - machine identifier
COL_PRODUCED = "Total_Produced"           # required - quantity produced
COL_SHIFT = "Shift"                       # optional - shift name
COL_OPERATOR = "Operator"                 # optional - worker name
COL_DEFECTS = "Defects"                   # optional - rejected quantity
COL_EFFICIENCY = "Efficiency_Percentage"  # optional - 0-100 (or 0-1, auto-detected)
COL_IDEAL = "Ideal_Output"                # optional - target output; weights efficiency
COL_CATEGORY = "Product_Type"             # optional - product type filter + chart
COL_NOTES = "Notes"                       # optional - downtime / issue reason
COL_STATUS = "Attendance"                 # derived - worker attendance per shift (see ATTENDANCE below)
COL_BRAND = "Brand"                       # optional - machine brand

# A machine is identified by its number AND its brand together ("102 - LONATI GE"),
# so the same number used for two brands stays two machines. Set False to use the number alone.
MACHINE_INCLUDES_BRAND = True

# Headers in the uploaded file -> internal names. Pre-filled for the EBLA
# daily production workbook.
COLUMN_ALIASES: dict[str, str] = {
    "التاريخ": COL_DATE,
    "رقم المكنة": COL_MACHINE,
    "الماركة": COL_BRAND,
    "الإجمالي": COL_PRODUCED,           # daily total (replaced by per-shift values, see below)
    "نسبة الإنتاج": COL_EFFICIENCY,     # total / ideal
    "الإنتاج المثالي": COL_IDEAL,
    "النوع": COL_CATEGORY,              # رجالي / نسائي / ولادي / بيبي
    "ملاحظات": COL_NOTES,
    "الوردية": COL_SHIFT,               # for files that already have one row per shift
    "العامل": COL_OPERATOR,
    "العيوب": COL_DEFECTS,
}

# "Wide" shift layout: one quantity column (and one worker column) per shift.
# When present, every row is split into one row per shift:
#   * Total_Produced <- that shift's quantity
#   * Operator       <- that shift's worker
#   * Ideal_Output   <- the row's ideal output x SHIFT_TARGET_SHARE (equal split by default)
#   * Efficiency     <- shift quantity / shift ideal
WIDE_SHIFT_COLUMNS: dict[str, tuple[str, str | None]] = {
    "صباحي": ("العدد صباحي", "العامل الصباحي"),
    "مسائي": ("العدد مسائي", "العامل المسائي"),
}
# Share of the daily ideal output per shift. Equal split confirmed for the
# EBLA workbook; e.g. {"صباحي": 7/15, "مسائي": 8/15} for unequal shift lengths.
SHIFT_TARGET_SHARE: dict[str, float] = {}

REQUIRED_COLUMNS = [COL_DATE, COL_MACHINE, COL_PRODUCED]
OPTIONAL_COLUMNS = [COL_SHIFT, COL_OPERATOR, COL_DEFECTS, COL_EFFICIENCY, COL_IDEAL,
                    COL_CATEGORY, COL_NOTES]

# Columns the app derives itself
COL_GOOD = "Good_Units"
COL_DEFECT_RATE = "Defect_Rate_Pct"

# Arabic labels for every internal / derived column (screen, Excel, PDF).
DISPLAY_NAMES: dict[str, str] = {
    COL_DATE: "التاريخ", COL_MACHINE: "المكنة", COL_BRAND: "الماركة", COL_SHIFT: "الوردية",
    COL_OPERATOR: "العامل", COL_PRODUCED: "الإنتاج", COL_IDEAL: "الإنتاج المثالي",
    COL_EFFICIENCY: "نسبة الإنتاج %", COL_CATEGORY: "النوع", COL_NOTES: "ملاحظات",
    COL_DEFECTS: "العيوب", COL_DEFECT_RATE: "نسبة العيوب %", COL_GOOD: "الكمية السليمة",
    "Shortfall": "النقص عن المستهدف", "Machine_Days": "عدد المرات (مكنة في يوم)",
    "Issue_Days": "عدد الأيام",
    "Machines": "عدد المكنات", "Days": "أيام العمل", "Shifts_Worked": "عدد الورديات",
    "Avg_Per_Shift": "متوسط الإنتاج للوردية", "Rank": "الترتيب", "Shifts": "الورديات",
    COL_STATUS: "الحضور", "Absent_Days": "أيام الغياب", "Late_Days": "أيام التأخير",
    "Idle_Shifts": "حضور بدون إنتاج", "Attendance_Pct": "نسبة الحضور %",
    "Scheduled": "الورديات المسجلة", "Day_Notes": "ملاحظات على مكناته",
}
UNSPECIFIED = "غير محدد"

# Attendance. The sheet keeps the worker's name on his machines even on days he
# is absent, so attendance is judged per worker-shift from his total output on
# all his machines plus the notes logged on them:
#   output 0 + an absence note             -> غائب (absent)
#   output 0 without an absence note       -> حاضر - بدون إنتاج (he came, but breakdowns /
#                                             no yarn / no order stopped his machines)
#   output > 0 + a lateness note for shift  -> متأخر (late)
# Present, late and present-without-output shifts all count as working days.
# Absent and present-without-output shifts are left out of the worker's
# production ratio, ranking and averages (the reason is shown instead);
# factory totals still include the lost output.
ABSENCE_KEYWORDS = ["غياب"]
LATE_KEYWORDS = ["تأخير"]
# Notes are logged per machine-day and shared by both shifts; these words tie a
# note to one shift (e.g. "تأخير عامل نهاري" concerns the morning worker only).
SHIFT_HINTS = {"صباحي": ["نهاري", "صباح"], "مسائي": ["مسائي", "ليلي"]}
STATUS_PRESENT, STATUS_LATE, STATUS_ABSENT, STATUS_IDLE = "حاضر", "متأخر", "غائب", "حاضر - بدون إنتاج"
WORKING = [STATUS_PRESENT, STATUS_LATE]                 # shifts that count in the production ratio
ATTENDED = WORKING + [STATUS_IDLE]                      # shifts that count as working days

EFFICIENCY_TARGET = 85.0   # % - reference line on efficiency charts
TOP_N_MACHINES = 15        # bars shown in the per-machine charts
REPORT_TITLE = "تقرير أداء الإنتاج"
COMPANY_NAME = "إدارة الإنتاج"

# =============================================================================
# 2. VISUAL DESIGN TOKENS (shared by the UI, the Excel file and the PDF)
# =============================================================================
# Categorical slots in fixed order - colour follows the entity, never its rank.
PALETTE = ["#2a78d6", "#eb6834", "#1baf7a", "#eda100",
           "#e87ba4", "#008300", "#6250d6", "#e34948"]
SEQUENTIAL_BLUE = ["#cde2fb", "#9ec5f4", "#6da7ec", "#3987e5",
                   "#256abf", "#184f95", "#0d366b"]
NAVY = "#1F3864"        # header / banner colour (Excel + PDF)
INK = "#0b0b0b"
INK_SECONDARY = "#52514e"
INK_MUTED = "#898781"
GRID = "#e1e0d9"
GOOD = "#006300"
BAD = "#d03b3b"
FONT_STACK = "Tajawal, 'Segoe UI', Tahoma, sans-serif"

st.set_page_config(page_title="لوحة تقارير الإنتاج", page_icon="🏭", layout="wide")

# Right-to-left layout + Arabic font for the whole Streamlit page. Charts and
# the data grid stay left-to-right (time axes and numeric grids read L->R).
RTL_CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Tajawal:wght@400;500;700&display=swap');
html, body, .stApp, button, input, textarea, select,
[data-testid="stMarkdownContainer"], [data-testid="stMetric"], [data-baseweb="tab"] {
    font-family: 'Tajawal', 'Segoe UI', Tahoma, sans-serif !important;
}
.stApp { direction: rtl; }
[data-testid="stMarkdownContainer"], [data-testid="stCaptionContainer"],
[data-testid="stMetric"], [data-testid="stWidgetLabel"], h1, h2, h3, h4, p, li, label {
    text-align: right;
}
[data-testid="stPlotlyChart"], [data-testid="stDataFrame"], [data-testid="stDateInput"] input {
    direction: ltr;
}
[data-testid="stMetricDelta"] { direction: ltr; justify-content: flex-end; }
</style>
"""


def ar(name: str) -> str:
    """Arabic display name for an internal column name."""
    return DISPLAY_NAMES.get(name, name)


def to_display(df: pd.DataFrame) -> pd.DataFrame:
    return df.rename(columns=DISPLAY_NAMES)


# =============================================================================
# 3. DATA LOADING & PREPARATION
# =============================================================================
def _known_headers() -> set[str]:
    wide = {c for pair in WIDE_SHIFT_COLUMNS.values() for c in pair if c}
    return set(REQUIRED_COLUMNS + OPTIONAL_COLUMNS) | set(COLUMN_ALIASES) | wide


def _detect_header_row(raw: pd.DataFrame) -> int:
    """First row containing >= 2 known column names (sheets often have a title block)."""
    known = _known_headers()
    for idx, row in raw.iterrows():
        cells = {str(v).strip() for v in row.tolist() if pd.notna(v)}
        if len(cells & known) >= 2:
            return int(idx)
    return 0


def _clean_id(series: pd.Series) -> pd.Series:
    """Normalise IDs so 1, 1.0 and '1 ' all become the string '1'."""
    num = pd.to_numeric(series, errors="coerce")
    if num.notna().all() and (num % 1 == 0).all():
        return num.astype("Int64").astype(str)
    return series.astype(str).str.strip()


def _clean_text(series: pd.Series) -> pd.Series:
    """Strip spaces; empty strings become missing."""
    s = series.astype("string").str.strip().str.replace(r"\s+", " ", regex=True)
    return s.where(s.notna() & (s != ""), None)


def natural_sorted(values) -> list[str]:
    """Sort IDs by their leading number when there is one (2 before 10, '9 - KJ' before '10 - BUSI')."""
    def key(v):
        m = re.match(r"\s*(\d+(?:\.\d+)?)(.*)", str(v))
        return (0, float(m.group(1)), m.group(2)) if m else (1, 0.0, str(v))
    return sorted(values, key=key)


def _melt_wide_shifts(df: pd.DataFrame) -> pd.DataFrame:
    """Split one-row-per-machine-day (per-shift columns) into one row per shift."""
    present = {s: cols for s, cols in WIDE_SHIFT_COLUMNS.items() if cols[0] in df.columns}
    if not present or COL_SHIFT in df.columns:
        return df
    wide_cols = [c for cols in present.values() for c in cols if c and c in df.columns]
    base = df.drop(columns=wide_cols + [c for c in (COL_PRODUCED, COL_EFFICIENCY) if c in df.columns])
    n = len(present)
    ideal = pd.to_numeric(df[COL_IDEAL], errors="coerce") if COL_IDEAL in df.columns else None
    parts = []
    for shift, (qty_col, worker_col) in present.items():
        part = base.copy()
        part[COL_SHIFT] = shift
        part[COL_PRODUCED] = pd.to_numeric(df[qty_col], errors="coerce").fillna(0)
        if worker_col and worker_col in df.columns:
            part[COL_OPERATOR] = df[worker_col]
        if ideal is not None:
            part[COL_IDEAL] = ideal * SHIFT_TARGET_SHARE.get(shift, 1 / n)
            part[COL_EFFICIENCY] = np.where(part[COL_IDEAL] > 0,
                                            part[COL_PRODUCED] / part[COL_IDEAL] * 100, np.nan)
        parts.append(part)
    out = pd.concat(parts, ignore_index=True)
    lead = [c for c in (COL_DATE, COL_MACHINE, COL_SHIFT, COL_OPERATOR, COL_PRODUCED,
                        COL_IDEAL, COL_EFFICIENCY, COL_CATEGORY, COL_NOTES) if c in out.columns]
    return out[lead + [c for c in out.columns if c not in lead]]


def _note_matches(notes: pd.Series, keywords: list[str], shifts: pd.Series) -> pd.Series:
    """True where a note contains a keyword and is not tied to a different shift."""
    text = notes.astype("string").fillna("")
    hit = text.str.contains("|".join(map(re.escape, keywords)), regex=True)
    elsewhere = pd.Series(False, index=notes.index)
    for shift, hints in SHIFT_HINTS.items():
        mentions = text.str.contains("|".join(map(re.escape, hints)), regex=True)
        elsewhere |= mentions & (shifts != shift)
    return (hit & ~elsewhere).astype(bool)


def _attendance(df: pd.DataFrame, schema: dict) -> pd.Series:
    """Attendance status per row, decided per worker-shift (see ATTENDANCE above)."""
    keys = [COL_OPERATOR, COL_DATE, COL_SHIFT]
    has = df[COL_OPERATOR].notna()
    tmp = df.loc[has, keys + [COL_PRODUCED]].copy()
    if schema["notes"]:
        tmp["_abs"] = _note_matches(df.loc[has, COL_NOTES], ABSENCE_KEYWORDS, df.loc[has, COL_SHIFT])
        tmp["_late"] = _note_matches(df.loc[has, COL_NOTES], LATE_KEYWORDS, df.loc[has, COL_SHIFT])
    else:
        tmp["_abs"] = tmp["_late"] = False
    g = tmp.groupby(keys)
    total = g[COL_PRODUCED].transform("sum")
    absent_note = g["_abs"].transform("any")
    late_note = g["_late"].transform("any")
    status = np.select([(total == 0) & absent_note, total == 0, late_note],
                       [STATUS_ABSENT, STATUS_IDLE, STATUS_LATE], STATUS_PRESENT)
    out = pd.Series(None, index=df.index, dtype="object")
    out.loc[has] = status
    return out


def working_rows(df: pd.DataFrame) -> pd.DataFrame:
    """Rows from shifts the worker actually worked (present or late)."""
    return df[df[COL_STATUS].isin(WORKING)] if COL_STATUS in df.columns else df


def day_notes(wdf: pd.DataFrame) -> pd.Series:
    """Notes logged on a worker's machines, per date (unique, in order) - the 'reason' of a day."""
    if COL_NOTES not in wdf.columns:
        return pd.Series(dtype="object")
    return (wdf.dropna(subset=[COL_NOTES]).groupby(COL_DATE)[COL_NOTES]
               .agg(lambda s: "، ".join(dict.fromkeys(s))))


def _short_dates(dates) -> str:
    ds = sorted(pd.to_datetime(pd.Series(list(dates))).unique())
    text = "، ".join(f"{d:%d/%m}" for d in ds[:12])
    return text + ("…" if len(ds) > 12 else "")


@st.cache_data(show_spinner=False)
def list_sheets(file_bytes: bytes) -> list[str]:
    return pd.ExcelFile(io.BytesIO(file_bytes)).sheet_names


@st.cache_data(show_spinner="جارٍ قراءة الملف…")
def load_data(file_bytes: bytes, sheet: str) -> tuple[pd.DataFrame, dict]:
    """Read one sheet, map it onto the internal schema and derive metrics.

    Returns (dataframe, schema); schema flags which optional columns exist so
    every chart / KPI can degrade gracefully instead of crashing.
    """
    raw = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet, header=None, nrows=30)
    header_row = _detect_header_row(raw)
    df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet, header=header_row)
    df.columns = [str(c).strip() for c in df.columns]
    df = df.rename(columns=COLUMN_ALIASES)
    df = df.loc[:, ~df.columns.str.startswith("Unnamed")]
    df = df.loc[:, ~df.columns.duplicated()]
    df = _melt_wide_shifts(df)

    missing = [ar(c) for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        found = "، ".join(map(str, df.columns)) or "لم يتم العثور على صف عناوين في أول 30 صفاً"
        raise ValueError(f"أعمدة مطلوبة غير موجودة: {'، '.join(missing)}. الأعمدة الموجودة: {found}. "
                         "عدّل COLUMN_ALIASES في أعلى ملف app.py لربط أسماء أعمدتك.")

    df[COL_DATE] = pd.to_datetime(df[COL_DATE], errors="coerce")
    df = df.dropna(subset=[COL_DATE]).copy()
    df[COL_DATE] = df[COL_DATE].dt.normalize()
    df[COL_MACHINE] = _clean_id(df[COL_MACHINE])
    if MACHINE_INCLUDES_BRAND and COL_BRAND in df.columns:
        # machine identity = number + brand, e.g. "102 - LONATI GE"
        brand = _clean_text(df[COL_BRAND])
        df[COL_BRAND] = brand
        df[COL_MACHINE] = (df[COL_MACHINE].astype(str) + " - " + brand).where(brand.notna(), df[COL_MACHINE])
        df[COL_MACHINE] = df[COL_MACHINE].astype(str)
    df[COL_PRODUCED] = pd.to_numeric(df[COL_PRODUCED], errors="coerce").fillna(0)

    schema = {"shift": COL_SHIFT in df.columns,
              "defects": COL_DEFECTS in df.columns,
              "efficiency": COL_EFFICIENCY in df.columns,
              "ideal": COL_IDEAL in df.columns and COL_EFFICIENCY in df.columns,
              "category": COL_CATEGORY in df.columns,
              "notes": COL_NOTES in df.columns,
              "operator": COL_OPERATOR in df.columns}

    if schema["shift"]:
        df[COL_SHIFT] = df[COL_SHIFT].fillna(UNSPECIFIED).astype(str).str.strip()
    else:
        df[COL_SHIFT] = "كل الورديات"
    if schema["operator"]:
        df[COL_OPERATOR] = _clean_text(df[COL_OPERATOR])
        schema["operator"] = bool(df[COL_OPERATOR].notna().any())
    if schema["defects"]:
        df[COL_DEFECTS] = pd.to_numeric(df[COL_DEFECTS], errors="coerce").fillna(0)
        df[COL_GOOD] = df[COL_PRODUCED] - df[COL_DEFECTS]
        df[COL_DEFECT_RATE] = np.where(df[COL_PRODUCED] > 0,
                                       df[COL_DEFECTS] / df[COL_PRODUCED] * 100, np.nan)
    if schema["efficiency"]:
        eff = pd.to_numeric(df[COL_EFFICIENCY], errors="coerce")
        if eff.dropna().quantile(0.95) <= 1.5:     # accept 0-1 ratios and 0-100 %
            eff = eff * 100
        df[COL_EFFICIENCY] = eff
    if schema["ideal"]:
        df[COL_IDEAL] = pd.to_numeric(df[COL_IDEAL], errors="coerce")
    if schema["category"]:
        df[COL_CATEGORY] = _clean_text(df[COL_CATEGORY]).fillna(UNSPECIFIED).astype(str)
    if schema["notes"]:
        df[COL_NOTES] = _clean_text(df[COL_NOTES])
    if schema["operator"]:
        df[COL_STATUS] = _attendance(df, schema)
        # put the status right after the worker's name
        cols = list(df.columns)
        cols.remove(COL_STATUS)
        cols.insert(cols.index(COL_OPERATOR) + 1, COL_STATUS)
        df = df[cols]

    # Pass-through columns such as size or barcode mix numbers and text (e.g. 12 and
    # "36-40"); store those as text so tables and exports never choke on them.
    for c in df.columns:
        if df[c].dtype == object and df[c].dropna().map(type).nunique() > 1:
            df[c] = _clean_text(df[c].map(lambda v: v if pd.isna(v) else str(v)))

    rank = {m: i for i, m in enumerate(natural_sorted(df[COL_MACHINE].unique()))}
    df = (df.assign(_rank=df[COL_MACHINE].map(rank))
            .sort_values([COL_DATE, "_rank"], kind="stable")
            .drop(columns="_rank").reset_index(drop=True))
    return df, schema


def make_sample_data(days: int = 60, machines: int = 12, seed: int = 7) -> pd.DataFrame:
    """Synthetic data with Arabic headers (demo + downloadable template)."""
    rng = np.random.default_rng(seed)
    start = pd.Timestamp(date.today()) - pd.Timedelta(days=days)
    shifts = {"صباحي": 1.0, "مسائي": 0.94, "ليلي": 0.86}
    names = ["أحمد", "محمد", "خالد", "سامر", "علي", "يوسف", "حسن", "عمر", "ماهر"]
    rows = []
    for d in pd.date_range(start, periods=days, freq="D"):
        if d.day_of_week == 4:          # Friday off
            continue
        for m in range(1, machines + 1):
            base = 420 + 25 * (m % 5)
            for s_idx, (shift, factor) in enumerate(shifts.items()):
                eff = float(np.clip(rng.normal(89 * factor + (m % 4) * 2 - 2, 6), 35, 99.5))
                produced = int(base * eff / 100 * rng.uniform(0.9, 1.1))
                defects = int(produced * np.clip(rng.normal(0.025 / factor, 0.01), 0, 0.12))
                rows.append({"التاريخ": d, "رقم المكنة": f"M-{m:02d}", "الوردية": shift,
                             "العامل": names[(m - 1) // 4 + 3 * s_idx],
                             "الإجمالي": produced, "العيوب": defects,
                             "نسبة الإنتاج": round(eff, 1),
                             "النوع": ("رجالي", "نسائي", "ولادي")[m % 3]})
    return pd.DataFrame(rows)


def apply_filters(df: pd.DataFrame, start: date, end: date, machines: list[str],
                  shifts: list[str], categories: list[str] | None = None) -> pd.DataFrame:
    mask = df[COL_DATE].between(pd.Timestamp(start), pd.Timestamp(end))
    if machines:
        mask &= df[COL_MACHINE].isin(machines)
    if shifts:
        mask &= df[COL_SHIFT].isin(shifts)
    if categories:
        mask &= df[COL_CATEGORY].isin(categories)
    return df.loc[mask]


# =============================================================================
# 4. AGGREGATION & KPIs
# =============================================================================
def summarize(df: pd.DataFrame, by, schema: dict) -> pd.DataFrame:
    """Aggregate output / target / defects / efficiency per group.

    Efficiency is output-weighted (sum produced / sum ideal) when an ideal-output
    column exists; otherwise it is the plain mean of the records.
    """
    keys = [by] if isinstance(by, str) else list(by)
    cols = [COL_PRODUCED] + ([COL_IDEAL] if schema.get("ideal") else [])
    out = df.groupby(keys, as_index=False)[cols].sum()
    if schema["defects"]:
        d = df.groupby(keys, as_index=False)[COL_DEFECTS].sum()
        out = out.merge(d, on=keys, how="left")
        out[COL_DEFECT_RATE] = np.where(out[COL_PRODUCED] > 0,
                                        out[COL_DEFECTS] / out[COL_PRODUCED] * 100, np.nan)
    if schema["efficiency"]:
        if schema.get("ideal"):
            valid = df[df[COL_IDEAL] > 0]
            e = valid.groupby(keys, as_index=False)[[COL_PRODUCED, COL_IDEAL]].sum()
            e[COL_EFFICIENCY] = e[COL_PRODUCED] / e[COL_IDEAL] * 100
            out = out.merge(e[keys + [COL_EFFICIENCY]], on=keys, how="left")
        else:
            e = df.groupby(keys, as_index=False)[COL_EFFICIENCY].mean()
            out = out.merge(e, on=keys, how="left")
    return out


def team_efficiency(df: pd.DataFrame, schema: dict) -> float:
    """Production ratio of all workers over the shifts they actually worked."""
    return overall_efficiency(working_rows(df.dropna(subset=[COL_OPERATOR])), schema)


def overall_efficiency(df: pd.DataFrame, schema: dict) -> float:
    if not schema["efficiency"] or df.empty:
        return np.nan
    if schema.get("ideal"):
        valid = df[df[COL_IDEAL] > 0]
        den = valid[COL_IDEAL].sum()
        return float(valid[COL_PRODUCED].sum() / den * 100) if den else np.nan
    return float(df[COL_EFFICIENCY].mean())


def issue_counts(df: pd.DataFrame) -> pd.DataFrame:
    """Logged issues per reason, counted once per machine-day (notes repeat on shift rows)."""
    notes = df.dropna(subset=[COL_NOTES]).drop_duplicates([COL_DATE, COL_MACHINE, COL_NOTES])
    out = notes.groupby(COL_NOTES, as_index=False).agg(
        Machine_Days=(COL_MACHINE, "size"),          # occurrences: one machine on one day = 1
        Machines=(COL_MACHINE, "nunique"),           # how many different machines
        Issue_Days=(COL_DATE, "nunique"))            # on how many different days
    return out.sort_values("Machine_Days", ascending=False)


def worker_summary(df: pd.DataFrame, schema: dict) -> pd.DataFrame:
    """One row per worker: attendance, output, target, production ratio and rank.

    Output, ratio, averages and rank use only the shifts the worker actually
    worked; absences are counted separately so they don't masquerade as 0% shifts.
    """
    d = df.dropna(subset=[COL_OPERATOR])
    if d.empty:
        return pd.DataFrame()
    work = working_rows(d)
    shifts = d.drop_duplicates([COL_OPERATOR, COL_DATE, COL_SHIFT])
    att = shifts.groupby(COL_OPERATOR, as_index=False).agg(
        Shifts=(COL_SHIFT, lambda s: "، ".join(sorted(s.unique()))),
        Scheduled=(COL_STATUS, "size"),
        Shifts_Worked=(COL_STATUS, lambda s: int(s.isin(WORKING).sum())),
        Absent_Days=(COL_STATUS, lambda s: int((s == STATUS_ABSENT).sum())),
        Late_Days=(COL_STATUS, lambda s: int((s == STATUS_LATE).sum())),
        Idle_Shifts=(COL_STATUS, lambda s: int((s == STATUS_IDLE).sum())))
    # Working days include "present - no output" shifts (he came; something else stopped him)
    days = (d[d[COL_STATUS].isin(ATTENDED)].groupby(COL_OPERATOR, as_index=False).agg(Days=(COL_DATE, "nunique"))
              .merge(work.groupby(COL_OPERATOR, as_index=False).agg(Machines=(COL_MACHINE, "nunique")),
                     on=COL_OPERATOR, how="left"))
    out = (att.merge(summarize(work, COL_OPERATOR, schema), on=COL_OPERATOR, how="left")
              .merge(days, on=COL_OPERATOR, how="left"))
    out[["Days", "Machines"]] = out[["Days", "Machines"]].fillna(0).astype(int)
    out[COL_PRODUCED] = out[COL_PRODUCED].fillna(0)
    out["Attendance_Pct"] = (out["Scheduled"] - out["Absent_Days"]) / out["Scheduled"] * 100
    out["Avg_Per_Shift"] = out[COL_PRODUCED] / out["Shifts_Worked"].replace(0, np.nan)
    if schema["ideal"]:
        out["Shortfall"] = (out[COL_IDEAL] - out[COL_PRODUCED]).clip(lower=0)
    key = COL_EFFICIENCY if schema["efficiency"] else COL_PRODUCED
    out["Rank"] = out[key].rank(ascending=False, method="min").astype("Int64")
    order = ["Rank", COL_OPERATOR, "Shifts", "Days", "Absent_Days", "Late_Days", "Attendance_Pct",
             "Machines", COL_PRODUCED, COL_IDEAL, COL_EFFICIENCY, "Shortfall", "Avg_Per_Shift",
             "Shifts_Worked", "Scheduled", COL_DEFECTS, COL_DEFECT_RATE]
    if out["Idle_Shifts"].any():
        order.insert(order.index("Attendance_Pct"), "Idle_Shifts")
    return out[[c for c in order if c in out.columns]].sort_values(["Rank", COL_OPERATOR])


def compute_kpis(df: pd.DataFrame, schema: dict) -> dict:
    produced = float(df[COL_PRODUCED].sum())
    days = df[COL_DATE].nunique()
    k = {"produced": produced,
         "machines": df.loc[df[COL_PRODUCED] > 0, COL_MACHINE].nunique(),
         "days": days,
         "avg_daily": produced / days if days else np.nan,
         "defects": np.nan, "defect_rate": np.nan, "efficiency": overall_efficiency(df, schema)}
    if schema["defects"]:
        k["defects"] = float(df[COL_DEFECTS].sum())
        k["defect_rate"] = k["defects"] / produced * 100 if produced else np.nan
    if schema["ideal"]:
        k["shortfall"] = max(float(df[COL_IDEAL].sum()) - produced, 0)
    if schema["notes"]:
        k["issues"] = int(issue_counts(df)["Machine_Days"].sum())
    if schema["operator"]:
        sh = df.dropna(subset=[COL_OPERATOR]).drop_duplicates([COL_OPERATOR, COL_DATE, COL_SHIFT])
        k["absences"] = int((sh[COL_STATUS] == STATUS_ABSENT).sum())
    return k


def _fmt_num(v: float, decimals: int = 0) -> str:
    return "—" if pd.isna(v) else f"{v:,.{decimals}f}"


def _fmt_pct(v: float, decimals: int = 1) -> str:
    return "—" if pd.isna(v) else f"{v:.{decimals}f}%"


def _card(label, value, delta=None, good=None, help_text="", note=""):
    """A KPI card shared by st.metric, the Excel summary and the PDF."""
    return dict(label=label, value=value, delta=delta, good=good, help=help_text, note=note)


def build_kpi_cards(cur: dict, prev: dict | None, schema: dict) -> list[dict]:
    """KPI cards; deltas compare with the preceding period of equal length."""
    def delta(key, higher_is_better=True, pts=False):
        if not prev or pd.isna(cur.get(key, np.nan)) or pd.isna(prev.get(key, np.nan)):
            return None, None
        if pts:
            d = cur[key] - prev[key]
            text = f"{d:+.1f} نقطة"
        else:
            if prev[key] == 0:
                return None, None
            d = (cur[key] - prev[key]) / prev[key] * 100
            text = f"{d:+.1f}%"
        return text, (None if abs(d) < 1e-9 else (d > 0) == higher_is_better)

    def card(label, value, dl, help_text):
        text, good = dl
        note = f"{text} مقارنة بالفترة السابقة" if text else "لا توجد فترة سابقة للمقارنة"
        return _card(label, value, text, good, help_text, note)

    cards = [card("إجمالي الإنتاج", _fmt_num(cur["produced"]), delta("produced"),
                  "مجموع الإنتاج في الفترة المحددة."),
             card("متوسط الإنتاج اليومي", _fmt_num(cur["avg_daily"]), delta("avg_daily"),
                  "إجمالي الإنتاج ÷ عدد أيام الإنتاج.")]
    if schema["efficiency"]:
        cards.append(card("نسبة الإنتاج", _fmt_pct(cur["efficiency"]),
                          delta("efficiency", pts=True),
                          "إجمالي الإنتاج ÷ إجمالي الإنتاج المثالي." if schema["ideal"]
                          else "متوسط نسبة الإنتاج."))
    if schema["ideal"]:
        cards.append(card("النقص عن المستهدف", _fmt_num(cur["shortfall"]),
                          delta("shortfall", higher_is_better=False),
                          "الإنتاج المثالي ناقص الإنتاج الفعلي."))
    if schema["defects"]:
        cards += [card("إجمالي العيوب", _fmt_num(cur["defects"]),
                       delta("defects", higher_is_better=False), "مجموع القطع المعيبة."),
                  card("نسبة العيوب", _fmt_pct(cur["defect_rate"], 2),
                       delta("defect_rate", higher_is_better=False, pts=True), "العيوب ÷ الإنتاج.")]
    if schema["notes"]:
        cards.append(card("المشاكل المسجلة", _fmt_num(cur["issues"]),
                          delta("issues", higher_is_better=False),
                          "عدد المرات التي سُجلت فيها ملاحظة أو سبب توقف: كل مكنة في كل يوم = مرة واحدة، "
                          "لذلك قد يتجاوز الرقم عدد أيام الشهر."))
    if schema["operator"] and schema["notes"]:
        cards.append(card("ورديات الغياب", _fmt_num(cur["absences"]),
                          delta("absences", higher_is_better=False),
                          "ورديات سُجل فيها العامل غائباً (إنتاج صفر مع ملاحظة غياب)."))
    cards.append(card("المكنات العاملة", _fmt_num(cur["machines"]), (None, None),
                      "عدد المكنات التي سجلت إنتاجاً في الفترة."))
    return cards


def build_worker_cards(row: pd.Series, ws: pd.DataFrame, team_eff: float, schema: dict,
                       wdf: pd.DataFrame) -> list[dict]:
    """KPI cards for one worker, compared with the team average (working shifts only)."""
    team_avg_shift = ws[COL_PRODUCED].sum() / ws["Shifts_Worked"].sum()
    cards = [_card("إجمالي الإنتاج", _fmt_num(row[COL_PRODUCED]),
                   help_text="مجموع إنتاج العامل على كل مكناته.", note=f"خلال {row['Days']} يوم عمل")]
    if schema["efficiency"]:
        d = round(row[COL_EFFICIENCY] - team_eff, 1) + 0.0     # + 0.0 turns -0.0 into 0.0
        text = None if pd.isna(d) else f"{d:+.1f} نقطة"
        cards.append(_card("نسبة الإنتاج", _fmt_pct(row[COL_EFFICIENCY]), text,
                           None if pd.isna(d) else d >= 0,
                           f"متوسط الفريق {_fmt_pct(team_eff)}",
                           f"{text} عن متوسط الفريق ({_fmt_pct(team_eff)})" if text else ""))
    cards.append(_card("الترتيب بين العمال", f"{row['Rank']} من {len(ws)}",
                       help_text="حسب نسبة الإنتاج" if schema["efficiency"] else "حسب الإنتاج",
                       note="1 = الأفضل"))
    d = (row["Avg_Per_Shift"] - team_avg_shift) / team_avg_shift * 100 if team_avg_shift else np.nan
    text = None if pd.isna(d) else f"{d:+.1f}%"
    cards.append(_card("متوسط الإنتاج للوردية", _fmt_num(row["Avg_Per_Shift"], 1), text,
                       None if pd.isna(d) else d >= 0, f"متوسط الفريق {team_avg_shift:,.1f}",
                       f"{text} عن متوسط الفريق ({team_avg_shift:,.1f})" if text else ""))
    cards.append(_card("أيام العمل", _fmt_num(row["Days"]),
                       help_text="الورديات التي حضرها العامل (بما فيها الحضور بدون إنتاج لسبب آخر).",
                       note=f"من أصل {row['Scheduled']} وردية مسجلة باسمه"
                            + (f" · منها {row['Idle_Shifts']} بدون إنتاج" if row.get("Idle_Shifts", 0)
                               else f" · {row['Machines']} مكنة")))
    absent_dates = wdf.loc[wdf[COL_STATUS] == STATUS_ABSENT, COL_DATE].unique()
    late = int(row["Late_Days"])
    cards.append(_card("أيام الغياب", _fmt_num(row["Absent_Days"]), None,
                       False if row["Absent_Days"] else True,
                       "ورديات مسجلة باسمه بإنتاج صفر مع ملاحظة غياب. لا تدخل في نسبة الإنتاج.",
                       (_short_dates(absent_dates) if len(absent_dates) else "لا يوجد غياب")
                       + (f" · تأخير {late}" if late else "")))
    return cards


def build_insights(df: pd.DataFrame, schema: dict) -> list[str]:
    """Plain-language highlights for the summary tab and the PDF."""
    if df.empty:
        return []
    out = []
    by_m = df.groupby(COL_MACHINE)[COL_PRODUCED].sum().sort_values(ascending=False)
    out.append(f"أعلى مكنة إنتاجاً: {by_m.index[0]} بإنتاج {by_m.iloc[0]:,.0f} "
               f"({by_m.iloc[0] / by_m.sum() * 100:.1f}% من الإجمالي).")
    daily = df.groupby(COL_DATE)[COL_PRODUCED].sum()
    out.append(f"أفضل يوم إنتاج: {daily.idxmax():%d/%m/%Y} ({daily.max():,.0f})، "
               f"وأدنى يوم: {daily.idxmin():%d/%m/%Y} ({daily.min():,.0f}).")
    if schema["defects"]:
        g = summarize(df, COL_MACHINE, schema).dropna(subset=[COL_DEFECT_RATE])
        if not g.empty:
            top = g.sort_values(COL_DEFECT_RATE, ascending=False).iloc[0]
            out.append(f"أعلى نسبة عيوب: المكنة {top[COL_MACHINE]} بنسبة {top[COL_DEFECT_RATE]:.2f}% "
                       f"(المتوسط العام {df[COL_DEFECTS].sum() / df[COL_PRODUCED].sum() * 100:.2f}%).")
    if schema["efficiency"] and schema["shift"]:
        s = (summarize(df, COL_SHIFT, schema).set_index(COL_SHIFT)[COL_EFFICIENCY]
             .dropna().sort_values(ascending=False))
        if len(s) > 1:
            out.append(f"الوردية الأعلى كفاءة: {s.index[0]} ({s.iloc[0]:.1f}%)، "
                       f"والأدنى: {s.index[-1]} ({s.iloc[-1]:.1f}%).")
    if schema["efficiency"]:
        m_eff = summarize(df, COL_MACHINE, schema)[COL_EFFICIENCY].dropna()
        out.append(f"{(m_eff < EFFICIENCY_TARGET).sum()} من أصل {len(m_eff)} مكنة نسبة إنتاجها "
                   f"أقل من الهدف {EFFICIENCY_TARGET:.0f}%.")
    if schema["operator"] and schema["efficiency"]:
        ws = worker_summary(df, schema).dropna(subset=[COL_EFFICIENCY])
        if len(ws) > 1:
            out.append(f"أعلى عامل في نسبة الإنتاج: {ws.iloc[0][COL_OPERATOR]} "
                       f"({ws.iloc[0][COL_EFFICIENCY]:.1f}%)، والأدنى: {ws.iloc[-1][COL_OPERATOR]} "
                       f"({ws.iloc[-1][COL_EFFICIENCY]:.1f}%).")
    if schema["operator"]:
        ws_all = worker_summary(df, schema)
        if not ws_all.empty and ws_all["Absent_Days"].sum():
            top = ws_all[ws_all["Absent_Days"] > 0].sort_values("Absent_Days", ascending=False).head(3)
            names = "، ".join(f"{r[COL_OPERATOR]} ({r['Absent_Days']})" for _, r in top.iterrows())
            out.append(f"ورديات غياب العمال: {ws_all['Absent_Days'].sum()}، والأكثر غياباً: {names}.")
    if schema["category"]:
        c = df.groupby(COL_CATEGORY)[COL_PRODUCED].sum().sort_values(ascending=False)
        if len(c) > 1 and c.sum():
            out.append(f"النوع الأكثر إنتاجاً: {c.index[0]} ({c.iloc[0] / c.sum() * 100:.1f}% من الإنتاج).")
    if schema["notes"]:
        issues = issue_counts(df)
        if not issues.empty:
            top = issues.iloc[0]
            out.append(f"المشكلة الأكثر تكراراً: {top[COL_NOTES]}، سُجلت {top['Machine_Days']:,} مرة "
                       f"على {top['Machines']} مكنة مختلفة خلال {top['Issue_Days']} يوماً "
                       f"(بمعدل {top['Machine_Days'] / top['Issue_Days']:.0f} مكنات في اليوم).")
    return out


def build_worker_insights(wdf: pd.DataFrame, schema: dict, team_eff: float) -> list[str]:
    """Personal highlights for one worker."""
    out = []
    if wdf.empty:
        return out
    shifts = wdf.drop_duplicates([COL_DATE, COL_SHIFT])
    absent = shifts.loc[shifts[COL_STATUS] == STATUS_ABSENT, COL_DATE]
    late = shifts.loc[shifts[COL_STATUS] == STATUS_LATE, COL_DATE]
    idle = shifts.loc[shifts[COL_STATUS] == STATUS_IDLE, COL_DATE]
    worked = shifts[COL_STATUS].isin(ATTENDED).sum()
    line = f"الحضور: {worked} وردية من أصل {len(shifts)}"
    line += f"، الغياب {len(absent)} ({_short_dates(absent)})" if len(absent) else "، بدون غياب"
    if len(late):
        line += f"، التأخير {len(late)} ({_short_dates(late)})"
    out.append(line + ".")
    if len(idle):
        reasons = day_notes(wdf)
        parts = [f"{d:%d/%m} ({reasons.get(d, 'السبب غير مذكور')})" for d in sorted(idle.unique())]
        out.append(f"حضور بدون إنتاج لسبب غير الغياب ({len(idle)}): " + "؛ ".join(parts)
                   + ". تُحسب أيام عمل ولا تدخل في نسبة الإنتاج.")
    wdf = working_rows(wdf)          # everything below: only the shifts actually worked
    if wdf.empty:
        return out
    if schema["efficiency"] and not pd.isna(team_eff):
        eff = overall_efficiency(wdf, schema)
        word = "أعلى من" if eff >= team_eff else "أقل من"
        out.append(f"نسبة إنتاجك {eff:.1f}%، وهي {word} متوسط الفريق ({team_eff:.1f}%).")
    if schema["efficiency"] and schema["shift"]:
        s = summarize(wdf, COL_SHIFT, schema).dropna(subset=[COL_EFFICIENCY])
        if len(s) > 1:
            parts = "، ".join(f"{r[COL_SHIFT]}: {r[COL_EFFICIENCY]:.1f}%" for _, r in s.iterrows())
            out.append(f"نسبة إنتاجك حسب الوردية — {parts}.")
    if schema["efficiency"]:
        m = summarize(wdf, COL_MACHINE, schema)
        shifts_on = wdf.drop_duplicates([COL_DATE, COL_SHIFT, COL_MACHINE]).groupby(COL_MACHINE).size()
        m = m[m[COL_MACHINE].map(shifts_on) >= 3].dropna(subset=[COL_EFFICIENCY])
        if len(m) > 1:
            best = m.loc[m[COL_EFFICIENCY].idxmax()]
            worst = m.loc[m[COL_EFFICIENCY].idxmin()]
            # an Arabic word between the brand and the number keeps right-to-left order intact
            out.append(f"أفضل أداء على المكنة {best[COL_MACHINE]} بنسبة {best[COL_EFFICIENCY]:.1f}%، "
                       f"والأضعف على المكنة {worst[COL_MACHINE]} بنسبة {worst[COL_EFFICIENCY]:.1f}%.")
    daily = wdf.groupby(COL_DATE)[COL_PRODUCED].sum()
    if len(daily):
        out.append(f"أفضل يوم: {daily.idxmax():%d/%m/%Y} بإنتاج {daily.max():,.1f}.")
    if schema["notes"]:
        issues = issue_counts(wdf)
        if not issues.empty:
            top = issues.iloc[0]
            out.append(f"أكثر ملاحظة سُجلت على مكناتك: {top[COL_NOTES]} ({top['Machine_Days']} مرة).")
    return out


# =============================================================================
# 5. CHARTS  (one builder used by the dashboard and the PDFs)
# =============================================================================
def _style(fig: go.Figure, title: str, height: int = 380) -> go.Figure:
    fig.update_layout(
        title=dict(text=title, x=1, xanchor="right", font=dict(size=16)),   # RTL: title on the right
        height=height, margin=dict(l=10, r=10, t=60, b=10),
        font=dict(family=FONT_STACK, size=13),
        legend=dict(orientation="h", yanchor="bottom", y=1.0, xanchor="left", x=0, title=None),
        hoverlabel=dict(font_family=FONT_STACK), bargap=0.25,
    )
    fig.update_xaxes(showgrid=False, title=None)
    fig.update_yaxes(gridcolor=GRID, gridwidth=1, zeroline=False, ticklabelstandoff=6)
    return fig


def shift_color_map(all_shifts: list[str]) -> dict[str, str]:
    """Fixed colour per shift from the FULL dataset so filtering never repaints."""
    return {s: PALETTE[i % len(PALETTE)] for i, s in enumerate(sorted(all_shifts))}


def _hbar(df: pd.DataFrame, x: str, y: str, color: str, title: str, text_fmt: str,
          hover: str, custom: np.ndarray | None = None, suffix: str = "") -> go.Figure:
    fig = go.Figure(go.Bar(x=df[x], y=df[y], orientation="h", marker_color=color,
                           text=df[x], texttemplate=text_fmt, textposition="outside",
                           cliponaxis=False, customdata=custom, hovertemplate=hover + "<extra></extra>"))
    fig.update_yaxes(type="category")
    fig.update_xaxes(showgrid=True, gridcolor=GRID, ticksuffix=suffix)
    return _style(fig, title, max(300, 26 * len(df) + 100))


def build_charts(df: pd.DataFrame, schema: dict, colors: dict[str, str]) -> dict[str, go.Figure]:
    charts: dict[str, go.Figure] = {}
    if df.empty:
        return charts

    # Daily output + 7-day rolling average (single y-axis)
    daily = summarize(df, COL_DATE, schema)
    daily["Rolling_7d"] = daily[COL_PRODUCED].rolling(7, min_periods=1).mean()
    fig = go.Figure()
    fig.add_bar(x=daily[COL_DATE], y=daily[COL_PRODUCED], name="الإنتاج اليومي", marker_color="#9ec5f4",
                hovertemplate="%{x|%d/%m/%Y}<br>الإنتاج %{y:,.0f}<extra></extra>")
    fig.add_scatter(x=daily[COL_DATE], y=daily["Rolling_7d"], name="متوسط 7 أيام", mode="lines",
                    line=dict(color=PALETTE[0], width=2.5),
                    hovertemplate="%{x|%d/%m/%Y}<br>متوسط 7 أيام %{y:,.0f}<extra></extra>")
    fig.update_xaxes(tickformat="%d/%m")
    charts["trend"] = _style(fig, "الإنتاج اليومي مع متوسط 7 أيام")

    if schema["efficiency"]:
        fig = go.Figure()
        fig.add_scatter(x=daily[COL_DATE], y=daily[COL_EFFICIENCY], mode="lines+markers",
                        line=dict(color=PALETTE[0], width=2), marker=dict(size=6), showlegend=False,
                        hovertemplate="%{x|%d/%m/%Y}<br>%{y:.1f}%<extra></extra>")
        fig.add_hline(y=EFFICIENCY_TARGET, line=dict(color=INK_MUTED, dash="dash", width=1),
                      annotation_text=f"الهدف {EFFICIENCY_TARGET:.0f}%", annotation_position="top right",
                      annotation_font_color=INK_SECONDARY)
        fig.update_yaxes(ticksuffix="%")
        fig.update_xaxes(tickformat="%d/%m")
        charts["efficiency_trend"] = _style(fig, "نسبة الإنتاج اليومية", 320)

    by_m = (summarize(df, COL_MACHINE, schema).nlargest(TOP_N_MACHINES, COL_PRODUCED)
              .sort_values(COL_PRODUCED))
    charts["by_machine"] = _hbar(by_m, COL_PRODUCED, COL_MACHINE, PALETTE[0],
                                 f"الإنتاج حسب المكنة (أعلى {len(by_m)})", "%{text:,.0f}",
                                 "المكنة %{y}<br>الإنتاج %{x:,.0f}")

    if schema["shift"]:
        by_s = summarize(df, COL_SHIFT, schema)
        fig = go.Figure(go.Bar(x=by_s[COL_SHIFT], y=by_s[COL_PRODUCED], text=by_s[COL_PRODUCED],
                               marker_color=[colors.get(s, PALETTE[0]) for s in by_s[COL_SHIFT]],
                               texttemplate="%{text:,.0f}", textposition="outside", cliponaxis=False,
                               hovertemplate="%{x}<br>الإنتاج %{y:,.0f}<extra></extra>"))
        charts["by_shift"] = _style(fig, "الإنتاج حسب الوردية", 340)
        fig = go.Figure(go.Pie(labels=by_s[COL_SHIFT], values=by_s[COL_PRODUCED], hole=0.55, sort=False,
                               marker=dict(colors=[colors.get(s, PALETTE[0]) for s in by_s[COL_SHIFT]],
                                           line=dict(color="#ffffff", width=2)),
                               textinfo="label+percent",
                               hovertemplate="%{label}<br>%{value:,.0f} (%{percent})<extra></extra>"))
        charts["shift_share"] = _style(fig, "توزيع الإنتاج على الورديات", 340)

    if schema["defects"]:
        g = summarize(df, COL_MACHINE, schema).dropna(subset=[COL_DEFECT_RATE])
        g = g.nlargest(TOP_N_MACHINES, COL_DEFECT_RATE).sort_values(COL_DEFECT_RATE)
        charts["defect_rate"] = _hbar(g, COL_DEFECT_RATE, COL_MACHINE, PALETTE[1],
                                      "أعلى نسب العيوب حسب المكنة", "%{text:.2f}%",
                                      "المكنة %{y}<br>نسبة العيوب %{x:.2f}%", suffix="%")

    if schema["operator"]:
        ws = worker_summary(df, schema)
        if not ws.empty:
            charts["workers"] = worker_leaderboard(ws, schema, team_efficiency(df, schema))

    if schema["category"]:
        cat = summarize(df, COL_CATEGORY, schema)
        cat = cat[cat[COL_PRODUCED] > 0].sort_values(COL_PRODUCED)
        if not cat.empty:
            charts["by_category"] = _hbar(cat, COL_PRODUCED, COL_CATEGORY, PALETTE[2],
                                          "الإنتاج حسب نوع المنتج", "%{text:,.0f}",
                                          "%{y}<br>الإنتاج %{x:,.0f}")

    if schema["notes"]:
        issues = issue_counts(df).sort_values("Machine_Days")
        if not issues.empty:
            charts["issues"] = _hbar(issues, "Machine_Days", COL_NOTES, PALETTE[7],
                                     "المشاكل المسجلة حسب السبب (عدد المرات)", "%{text:,}",
                                     "%{y}<br>%{x:,} مرة · %{customdata[0]} مكنة · خلال %{customdata[1]} يوم",
                                     issues[["Machines", "Issue_Days"]].to_numpy())

    # Target vs actual per machine (when targets exist) - otherwise efficiency vs output
    if schema["ideal"]:
        tv = summarize(df[df[COL_IDEAL] > 0], COL_MACHINE, schema)
        if len(tv) > 1:
            hi = float(max(tv[COL_IDEAL].max(), tv[COL_PRODUCED].max())) * 1.05
            fig = go.Figure()
            fig.add_scatter(x=[0, hi], y=[0, hi], mode="lines", name="على المستهدف",
                            line=dict(color=INK_MUTED, dash="dash", width=1), hoverinfo="skip")
            fig.add_scatter(x=tv[COL_IDEAL], y=tv[COL_PRODUCED], mode="markers", name="مكنة",
                            marker=dict(size=9, color=PALETTE[0], opacity=0.75,
                                        line=dict(color="#ffffff", width=1)),
                            customdata=tv[[COL_MACHINE, COL_EFFICIENCY]].to_numpy(),
                            hovertemplate="المكنة %{customdata[0]}<br>المستهدف %{x:,.0f} · "
                                          "الفعلي %{y:,.0f}<br>نسبة الإنتاج %{customdata[1]:.1f}%"
                                          "<extra></extra>")
            fig.update_xaxes(title="الإنتاج المثالي (المستهدف)", showgrid=True, gridcolor=GRID)
            fig.update_yaxes(title="الإنتاج الفعلي")
            charts["scatter"] = _style(fig, "المستهدف مقابل الفعلي لكل مكنة (تحت الخط = أقل من المستهدف)", 420)
    elif schema["efficiency"]:
        sc = df.dropna(subset=[COL_EFFICIENCY])
        if len(sc) > 2:
            sc = sc.sample(min(len(sc), 5000), random_state=1)
            fig = px.scatter(sc, x=COL_EFFICIENCY, y=COL_PRODUCED, color=COL_SHIFT,
                             color_discrete_map=colors, opacity=0.6)
            fig.update_traces(marker=dict(size=8, line=dict(color="#ffffff", width=1)))
            slope, intercept = np.polyfit(sc[COL_EFFICIENCY], sc[COL_PRODUCED], 1)
            xs = np.linspace(sc[COL_EFFICIENCY].min(), sc[COL_EFFICIENCY].max(), 50)
            fig.add_scatter(x=xs, y=slope * xs + intercept, mode="lines", name="الاتجاه",
                            line=dict(color=INK_SECONDARY, width=2, dash="dot"), hoverinfo="skip")
            r = sc[COL_EFFICIENCY].corr(sc[COL_PRODUCED])
            fig.update_xaxes(ticksuffix="%", title="نسبة الإنتاج")
            fig.update_yaxes(title="الإنتاج")
            charts["scatter"] = _style(fig, f"نسبة الإنتاج مقابل الإنتاج (معامل الارتباط {r:.2f})", 400)

    if schema["efficiency"]:
        top = df.groupby(COL_MACHINE)[COL_PRODUCED].sum().nlargest(30).index
        hm = (summarize(df[df[COL_MACHINE].isin(top)], [COL_MACHINE, COL_DATE], schema)
              .pivot(index=COL_MACHINE, columns=COL_DATE, values=COL_EFFICIENCY))
        hm = hm.reindex(natural_sorted(hm.index))
        fig = go.Figure(go.Heatmap(z=hm.values, x=hm.columns, y=hm.index.astype(str),
                                   colorscale=SEQUENTIAL_BLUE, xgap=1, ygap=1,
                                   colorbar=dict(title="%", ticksuffix="%", thickness=12),
                                   hovertemplate="المكنة %{y} · %{x|%d/%m}<br>%{z:.1f}%<extra></extra>"))
        fig.update_yaxes(type="category", autorange="reversed", showgrid=False)
        fig.update_xaxes(tickformat="%d/%m")
        charts["heatmap"] = _style(fig, "خريطة نسبة الإنتاج (المكنة × اليوم)", max(340, 20 * len(hm) + 110))
    return charts


def worker_leaderboard(ws: pd.DataFrame, schema: dict, team_eff: float,
                       highlight: str | None = None) -> go.Figure:
    """All workers ranked; the selected worker is highlighted."""
    metric = COL_EFFICIENCY if schema["efficiency"] else COL_PRODUCED
    data = ws.dropna(subset=[metric]).sort_values(metric)
    colors = [PALETTE[1] if w == highlight else PALETTE[0] for w in data[COL_OPERATOR]]
    is_pct = metric == COL_EFFICIENCY
    fig = go.Figure(go.Bar(x=data[metric], y=data[COL_OPERATOR], orientation="h", marker_color=colors,
                           text=data[metric], texttemplate="%{text:.1f}%" if is_pct else "%{text:,.0f}",
                           textposition="outside", cliponaxis=False,
                           customdata=data[[COL_PRODUCED, "Days", "Absent_Days"]].to_numpy(),
                           hovertemplate="%{y}<br>" + ("نسبة الإنتاج %{x:.1f}%" if is_pct else "الإنتاج %{x:,.0f}")
                                         + "<br>الإنتاج %{customdata[0]:,.0f} · %{customdata[1]} يوم عمل"
                                           " · غياب %{customdata[2]}<extra></extra>"))
    if is_pct and not pd.isna(team_eff):
        fig.add_vline(x=team_eff, line=dict(color=INK_MUTED, dash="dash", width=1),
                      annotation_text=f"متوسط الفريق {team_eff:.1f}%", annotation_position="top")
        fig.update_xaxes(ticksuffix="%")
    fig.update_yaxes(type="category")
    fig.update_xaxes(showgrid=True, gridcolor=GRID)
    title = "ترتيب العمال حسب نسبة الإنتاج" if is_pct else "ترتيب العمال حسب الإنتاج"
    return _style(fig, title, max(320, 24 * len(data) + 110))


def build_worker_charts(wdf: pd.DataFrame, schema: dict) -> dict[str, go.Figure]:
    """Charts for one worker's personal page / PDF."""
    charts: dict[str, go.Figure] = {}
    if wdf.empty:
        return charts
    daily = summarize(wdf, COL_DATE, schema)
    # One status per day (worst wins if a day has several shifts)
    order = {STATUS_ABSENT: 0, STATUS_IDLE: 1, STATUS_LATE: 2, STATUS_PRESENT: 3}
    status = wdf.groupby(COL_DATE)[COL_STATUS].agg(lambda s: min(s, key=lambda v: order.get(v, 9)))
    daily["_status"] = daily[COL_DATE].map(status)
    fig = go.Figure()
    for name, color in ((STATUS_PRESENT, PALETTE[0]), (STATUS_LATE, PALETTE[3])):
        part = daily[daily["_status"] == name]
        if len(part):
            # explicit width: a single-bar trace on a date axis would otherwise be ~1 ms wide
            fig.add_bar(x=part[COL_DATE], y=part[COL_PRODUCED], name=f"الإنتاج ({name})", marker_color=color,
                        width=86_400_000 * 0.75,
                        hovertemplate="%{x|%d/%m/%Y}<br>" + name + " · الإنتاج %{y:,.1f}<extra></extra>")
    for name, symbol, color in ((STATUS_ABSENT, "x", BAD), (STATUS_IDLE, "circle-open", INK_MUTED)):
        part = daily[daily["_status"] == name]
        if len(part):
            fig.add_scatter(x=part[COL_DATE], y=[0] * len(part), mode="markers+text", name=name,
                            text=[name] * len(part), textposition="top center",
                            textfont=dict(color=color, size=11),
                            marker=dict(symbol=symbol, size=12, color=color, line=dict(width=2, color=color)),
                            hovertemplate="%{x|%d/%m/%Y}<br>" + name + "<extra></extra>")
    fig.update_layout(barmode="overlay")
    if schema["ideal"]:
        fig.add_scatter(x=daily[COL_DATE], y=daily[COL_IDEAL], name="المستهدف", mode="lines+markers",
                        line=dict(color=PALETTE[1], width=2, dash="dot"), marker=dict(size=6),
                        hovertemplate="%{x|%d/%m/%Y}<br>المستهدف %{y:,.1f}<extra></extra>")
    fig.update_xaxes(tickformat="%d/%m")
    charts["w_daily"] = _style(fig, "الإنتاج اليومي مقابل المستهدف", 360)

    wdf = working_rows(wdf)          # machines / types / notes: only shifts actually worked
    if wdf.empty:
        return charts
    m = summarize(wdf, COL_MACHINE, schema).sort_values(COL_PRODUCED)
    custom = m[[COL_EFFICIENCY]].to_numpy() if schema["efficiency"] else None
    hover = "المكنة %{y}<br>الإنتاج %{x:,.1f}" + ("<br>نسبة الإنتاج %{customdata[0]:.1f}%"
                                                  if schema["efficiency"] else "")
    charts["w_machines"] = _hbar(m, COL_PRODUCED, COL_MACHINE, PALETTE[2], "الإنتاج حسب المكنة",
                                 "%{text:,.1f}", hover, custom)
    if schema["category"]:
        c = summarize(wdf, COL_CATEGORY, schema)
        c = c[c[COL_PRODUCED] > 0]
        if len(c) > 1:
            fig = go.Figure(go.Pie(labels=c[COL_CATEGORY], values=c[COL_PRODUCED], hole=0.55,
                                   marker=dict(colors=PALETTE[:len(c)], line=dict(color="#ffffff", width=2)),
                                   textinfo="label+percent",
                                   hovertemplate="%{label}<br>%{value:,.1f} (%{percent})<extra></extra>"))
            charts["w_types"] = _style(fig, "توزيع الإنتاج حسب نوع المنتج", 340)
    if schema["notes"]:
        iss = issue_counts(wdf).sort_values("Machine_Days")
        if not iss.empty:
            charts["w_issues"] = _hbar(iss, "Machine_Days", COL_NOTES, PALETTE[7],
                                       "الملاحظات المسجلة على مكنات العامل", "%{text:,}",
                                       "%{y}<br>%{x:,} مرة")
    return charts


def worker_daily_table(wdf: pd.DataFrame, schema: dict) -> pd.DataFrame:
    """Per-day summary for one worker: attendance, shift, machines, output, target, ratio.

    Absent / no-output days keep their row (so the gap is visible) but show no ratio.
    """
    t = summarize(wdf, COL_DATE, schema)
    extra = wdf.groupby(COL_DATE, as_index=False).agg(
        **{COL_STATUS: (COL_STATUS, lambda s: "، ".join(sorted(s.unique())))},
        Shifts=(COL_SHIFT, lambda s: "، ".join(sorted(s.unique()))), Machines=(COL_MACHINE, "nunique"))
    t = t.merge(extra, on=COL_DATE)
    if COL_EFFICIENCY in t.columns:
        worked = set(working_rows(wdf)[COL_DATE])
        t.loc[~t[COL_DATE].isin(worked), COL_EFFICIENCY] = np.nan
    t["Day_Notes"] = t[COL_DATE].map(day_notes(wdf)).fillna("")
    order = [COL_DATE, COL_STATUS, "Shifts", "Machines", COL_PRODUCED, COL_IDEAL, COL_EFFICIENCY, "Day_Notes"]
    return t[[c for c in order if c in t.columns]]


def worker_machine_table(wdf: pd.DataFrame, schema: dict) -> pd.DataFrame:
    """Per-machine results over the shifts the worker actually worked."""
    wdf = working_rows(wdf)
    t = summarize(wdf, COL_MACHINE, schema)
    shifts = (wdf.drop_duplicates([COL_DATE, COL_SHIFT, COL_MACHINE])
                 .groupby(COL_MACHINE, as_index=False).size().rename(columns={"size": "Shifts_Worked"}))
    t = t.merge(shifts, on=COL_MACHINE).sort_values(COL_PRODUCED, ascending=False)
    order = [COL_MACHINE, "Shifts_Worked", COL_PRODUCED, COL_IDEAL, COL_EFFICIENCY]
    return t[[c for c in order if c in t.columns]]


# =============================================================================
# 6. EXCEL EXPORT  (pandas ExcelWriter + xlsxwriter, right-to-left sheets)
# =============================================================================
PCT_FORMATS = {COL_EFFICIENCY: '0.0"%"', COL_DEFECT_RATE: '0.00"%"', "Avg_Per_Shift": "#,##0.0"}


def _excel_formats(wb) -> dict:
    """All cell styles in one place. Light grey borders, navy header with white bold text."""
    border = {"border": 1, "border_color": "#D9D9D9"}
    base = {"font_name": "Arial", "font_size": 10, "valign": "vcenter", "reading_order": 2}
    f = lambda **kw: wb.add_format({**base, **kw})          # noqa: E731
    return {
        "title": f(bold=True, font_size=16, font_color=NAVY),
        "subtitle": f(italic=True, font_color="#595959"),
        "header": f(bold=True, font_color="#FFFFFF", bg_color=NAVY, align="center",
                    text_wrap=True, **border),
        "body": f(),
        "border": wb.add_format(border),
        "zebra": wb.add_format({**border, "bg_color": "#F2F5FA"}),
        "kpi_label": f(bold=True, font_color="#FFFFFF", bg_color=NAVY, **border),
        "kpi_value": f(bold=True, font_size=13, align="center", **border),
        "kpi_good": f(font_color=GOOD, align="center", **border),
        "kpi_bad": f(font_color=BAD, align="center", **border),
        "kpi_neutral": f(font_color="#595959", align="center", **border),
        "meta_key": f(bold=True, font_color="#595959"),
        "text": f(),
    }


def _excel_widths(df: pd.DataFrame) -> list[int]:
    """Auto-fit: longest of header / sampled cell text, clamped to 10..50 characters."""
    widths = []
    sample = df.head(2000)
    for col in df.columns:
        header = len(ar(str(col)))
        if pd.api.types.is_datetime64_any_dtype(df[col]):
            widths.append(max(12, header + 2))
            continue
        lengths = sample[col].map(lambda v: len(f"{v:,.2f}") if isinstance(v, float) else len(str(v)))
        longest = int(lengths.max()) if len(lengths) else 0
        widths.append(min(50, max(10, longest, header) + 2))
    return widths


def _write_table(writer: pd.ExcelWriter, df: pd.DataFrame, sheet: str, title: str,
                 fmts: dict, col_formats: dict[str, str] | None = None) -> None:
    """Write `df` to `sheet` as a styled, right-to-left table.

    Layout: row 0 = title, row 2 = Arabic header, data from row 3.
      * header: bold white text on navy, centred, wrapped;
      * body: light-grey borders + zebra stripes via two conditional formats
        (fast for any number of rows - no per-cell writes);
      * per-column number formats; frozen header; autofilter; sheet shown RTL.
    """
    wb = writer.book
    start_row = 2
    df.to_excel(writer, sheet_name=sheet, index=False, header=False, startrow=start_row + 1)
    ws = writer.sheets[sheet]
    ws.right_to_left()                                  # Arabic sheet direction
    ws.write(0, 0, title, fmts["title"])
    ws.set_row(0, 24)
    for c, name in enumerate(df.columns):
        ws.write(start_row, c, ar(str(name)), fmts["header"])
    ws.set_row(start_row, 30)

    col_formats = {**PCT_FORMATS, **(col_formats or {})}
    for c, (name, width) in enumerate(zip(df.columns, _excel_widths(df))):
        num_fmt = col_formats.get(name)
        if num_fmt is None and pd.api.types.is_datetime64_any_dtype(df[name]):
            num_fmt = "dd/mm/yyyy"
        elif num_fmt is None and pd.api.types.is_integer_dtype(df[name]):
            num_fmt = "#,##0"
        elif num_fmt is None and pd.api.types.is_float_dtype(df[name]):
            num_fmt = "#,##0.0#"
        fmt = (wb.add_format({"num_format": num_fmt, "font_name": "Arial", "font_size": 10,
                              "valign": "vcenter", "align": "center"}) if num_fmt else fmts["body"])
        ws.set_column(c, c, width, fmt)

    if len(df):
        last_row, last_col = start_row + len(df), len(df.columns) - 1
        ws.conditional_format(start_row + 1, 0, last_row, last_col,
                              {"type": "formula", "criteria": "=MOD(ROW(),2)=0", "format": fmts["zebra"]})
        ws.conditional_format(start_row + 1, 0, last_row, last_col,
                              {"type": "formula", "criteria": "=MOD(ROW(),2)=1", "format": fmts["border"]})
        ws.autofilter(start_row, 0, last_row, last_col)
    ws.freeze_panes(start_row + 1, 0)
    ws.hide_gridlines(2)


def _write_summary_sheet(writer, fmts: dict, sheet: str, title: str,
                         meta_pairs: list[tuple[str, str]], cards: list[dict], insights: list[str]):
    """Cover sheet: title, metadata, KPI block (label / value / comparison), insights."""
    wb = writer.book
    ws = wb.add_worksheet(sheet)
    writer.sheets[sheet] = ws
    ws.right_to_left()
    ws.hide_gridlines(2)
    ws.set_column(0, 0, 26)
    ws.set_column(1, 1, 24)
    ws.set_column(2, 2, 34)
    ws.write(0, 0, title, fmts["title"])
    ws.write(1, 0, f"تاريخ الإنشاء {datetime.now():%d/%m/%Y %H:%M}", fmts["subtitle"])
    row = 3
    for key, val in meta_pairs:
        ws.write(row, 0, key, fmts["meta_key"])
        ws.write(row, 1, val, fmts["text"])
        row += 1
    row += 1
    for c, h in enumerate(["المؤشر", "القيمة", "المقارنة"]):
        ws.write(row, c, h, fmts["header"])
    row += 1
    for card in cards:
        ws.set_row(row, 22)
        ws.write(row, 0, card["label"], fmts["kpi_label"])
        ws.write(row, 1, card["value"], fmts["kpi_value"])
        style = {True: "kpi_good", False: "kpi_bad"}.get(card["good"], "kpi_neutral")
        ws.write(row, 2, card["note"] or "—", fmts[style])
        row += 1
    row += 1
    ws.write(row, 0, "أبرز الملاحظات", fmts["title"])
    for line in insights:
        row += 1
        ws.write(row, 0, f"•  {line}", fmts["text"])


def _xlsx_writer(buf: io.BytesIO) -> pd.ExcelWriter:
    return pd.ExcelWriter(buf, engine="xlsxwriter",
                          engine_kwargs={"options": {"nan_inf_to_errors": True}})


@st.cache_data(show_spinner="جارٍ إنشاء ملف Excel…")
def build_excel(df: pd.DataFrame, schema: dict, cards: list[dict], meta: dict) -> bytes:
    """Styled multi-sheet .xlsx (in memory) for the filtered data.

    Everything is written to a BytesIO buffer - nothing touches the disk -
    and st.download_button streams the bytes straight to the browser.
    """
    buf = io.BytesIO()
    with _xlsx_writer(buf) as writer:
        wb = writer.book
        fmts = _excel_formats(wb)
        _write_summary_sheet(writer, fmts, "الملخص", REPORT_TITLE,
                             [("الملف", meta["file"]), ("الفترة", meta["period"]),
                              ("الفلاتر", meta["filters"]), ("عدد السجلات", f"{len(df):,}")],
                             cards, meta["insights"])

        _write_table(writer, df, "بيانات الإنتاج", "سجلات الإنتاج (بعد الفلترة)", fmts)

        daily = summarize(df, COL_DATE, schema)
        _write_table(writer, daily, "ملخص يومي", "الإجمالي اليومي", fmts)
        if len(daily) > 1:
            # Native Excel line chart next to the daily table
            chart = wb.add_chart({"type": "line"})
            chart.add_series({"name": "الإنتاج",
                              "categories": ["ملخص يومي", 3, 0, 2 + len(daily), 0],
                              "values": ["ملخص يومي", 3, 1, 2 + len(daily), 1],
                              "line": {"color": PALETTE[0], "width": 2.25}})
            chart.set_title({"name": "الإنتاج اليومي", "name_font": {"size": 12, "color": NAVY}})
            chart.set_legend({"none": True})
            chart.set_y_axis({"num_format": "#,##0",
                              "major_gridlines": {"visible": True, "line": {"color": "#D9D9D9"}}})
            chart.set_x_axis({"date_axis": True, "num_format": "dd/mm"})
            chart.set_size({"width": 760, "height": 340})
            writer.sheets["ملخص يومي"].insert_chart(2, len(daily.columns) + 1, chart)

        _write_table(writer, summarize(df, COL_MACHINE, schema).sort_values(COL_PRODUCED, ascending=False),
                     "حسب المكنة", "الإجمالي لكل مكنة", fmts)
        if schema["operator"]:
            ws_ = worker_summary(df, schema)
            if not ws_.empty:
                _write_table(writer, ws_, "العمال", "ترتيب العمال", fmts)
        if schema["shift"]:
            _write_table(writer, summarize(df, COL_SHIFT, schema), "حسب الوردية", "الإجمالي لكل وردية", fmts)
        if schema["category"]:
            _write_table(writer, summarize(df, COL_CATEGORY, schema).sort_values(COL_PRODUCED, ascending=False),
                         "حسب النوع", "الإجمالي لكل نوع منتج", fmts)
        if schema["notes"]:
            iss = issue_counts(df)
            if not iss.empty:
                _write_table(writer, iss, "المشاكل", "المشاكل المسجلة (كل مكنة في كل يوم = مرة)", fmts)
    return buf.getvalue()


@st.cache_data(show_spinner="جارٍ إنشاء ملف Excel للعامل…")
def build_worker_excel(name: str, wdf: pd.DataFrame, schema: dict, cards: list[dict],
                       insights: list[str], facts: list[tuple[str, str]]) -> bytes:
    """Personal workbook: summary (incl. attendance), per-machine, per-day and every raw record."""
    buf = io.BytesIO()
    with _xlsx_writer(buf) as writer:
        fmts = _excel_formats(writer.book)
        _write_summary_sheet(writer, fmts, "ملخص العامل", f"تقرير العامل: {name}", facts, cards, insights)
        _write_table(writer, worker_machine_table(wdf, schema), "حسب المكنة", "الأداء على كل مكنة", fmts)
        _write_table(writer, worker_daily_table(wdf, schema), "حسب اليوم", "الأداء اليومي", fmts)
        _write_table(writer, wdf.drop(columns=[COL_OPERATOR]), "السجلات", "كل سجلات العامل", fmts)
    return buf.getvalue()


# =============================================================================
# 7. PDF EXPORT  (fpdf2 right-to-left layout + kaleido chart snapshots)
# =============================================================================
# Arabic needs a Unicode TTF plus text shaping (uharfbuzz) so letters join and
# lines run right-to-left. Put your own fonts in ./fonts/ (Regular.ttf + Bold.ttf)
# to override the system ones.
_HERE = os.path.dirname(os.path.abspath(__file__))
FONT_CANDIDATES = [
    (os.path.join(_HERE, "fonts", "Regular.ttf"), os.path.join(_HERE, "fonts", "Bold.ttf")),
    ("C:/Windows/Fonts/segoeui.ttf", "C:/Windows/Fonts/segoeuib.ttf"),
    ("C:/Windows/Fonts/arial.ttf", "C:/Windows/Fonts/arialbd.ttf"),
    ("C:/Windows/Fonts/tahoma.ttf", "C:/Windows/Fonts/tahomabd.ttf"),
    ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
    ("/Library/Fonts/Arial Unicode.ttf", "/Library/Fonts/Arial Unicode.ttf"),
]


def _hex_to_rgb(h: str) -> tuple[int, int, int]:
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def _img_size(fig: go.Figure) -> tuple[int, int]:
    """Pixel size used when snapshotting a figure (width fixed, height from the chart)."""
    return 1200, max(520, int((fig.layout.height or 400) * 1.35))


class ReportPDF(FPDF):
    """A4 portrait, right-to-left report: navy banner, running header/footer."""

    def __init__(self, title: str, subtitle: str):
        super().__init__(orientation="P", unit="mm", format="A4")
        self.report_title = title
        self.report_subtitle = subtitle
        self.set_margins(15, 18, 15)
        self.set_auto_page_break(auto=True, margin=18)
        self.unicode = self._register_fonts()

    def _register_fonts(self) -> bool:
        for regular, bold in FONT_CANDIDATES:
            if os.path.exists(regular) and os.path.exists(bold):
                try:
                    self.add_font("Body", "", regular)
                    self.add_font("Body", "B", bold)
                    self.family_name = "Body"
                    try:   # joins Arabic letters and applies the bidi algorithm
                        self.set_text_shaping(True)
                    except Exception:
                        pass
                    return True
                except Exception:
                    continue
        self.family_name = "Helvetica"
        return False

    def txt(self, s) -> str:
        s = str(s)
        if self.unicode:
            return s
        return s.encode("latin-1", "replace").decode("latin-1")   # core-font fallback

    def font(self, size: float, bold: bool = False, color: str = INK):
        self.set_font(self.family_name, "B" if bold else "", size)
        self.set_text_color(*_hex_to_rgb(color))

    @property
    def right(self) -> float:
        return self.w - self.r_margin

    # fpdf2 calls header()/footer() automatically on every page.
    def header(self):
        if self.page_no() == 1:
            self.set_fill_color(*_hex_to_rgb(NAVY))
            self.rect(0, 0, self.w, 42, style="F")
            self.set_xy(self.l_margin, 11)
            self.font(22, bold=True, color="#FFFFFF")
            self.cell(self.epw, 11, self.txt(self.report_title), align="R",
                      new_x=XPos.LMARGIN, new_y=YPos.NEXT)
            self.font(10.5, color="#C9D6EE")
            self.cell(self.epw, 7, self.txt(self.report_subtitle), align="R",
                      new_x=XPos.LMARGIN, new_y=YPos.NEXT)
            self.set_y(50)
        else:
            self.font(8.5, color=INK_MUTED)
            self.set_xy(self.l_margin, 8)
            self.cell(self.epw, 5, self.txt(self.report_title), align="R")
            self.set_xy(self.l_margin, 8)
            self.cell(self.epw, 5, self.txt(COMPANY_NAME), align="L")
            self.set_draw_color(*_hex_to_rgb(GRID))
            self.line(self.l_margin, 14, self.right, 14)
            self.set_y(20)

    def footer(self):
        self.set_y(-12)
        self.set_draw_color(*_hex_to_rgb(GRID))
        self.line(self.l_margin, self.get_y() - 1, self.right, self.get_y() - 1)
        self.font(8, color=INK_MUTED)
        y = self.get_y()
        self.cell(self.epw, 6, self.txt(f"تاريخ الإنشاء {datetime.now():%d/%m/%Y %H:%M}"), align="R")
        self.set_xy(self.l_margin, y)
        self.cell(self.epw, 6, self.txt(f"صفحة {self.page_no()}"), align="L")

    # ---- building blocks (all mirrored for right-to-left reading) ----------
    def section_title(self, text: str):
        if self.get_y() > self.h - 50:
            self.add_page()
        self.ln(3)
        self.font(13, bold=True, color=NAVY)
        self.cell(self.epw, 8, self.txt(text), align="R", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        self.set_draw_color(*_hex_to_rgb(PALETTE[0]))
        self.set_line_width(0.6)
        self.line(self.right - 20, self.get_y(), self.right, self.get_y())
        self.set_line_width(0.2)
        self.ln(4)

    def key_values(self, pairs: list[tuple[str, str]], key_w: float = 32):
        for k, v in pairs:
            y = self.get_y()
            self.font(9.5, bold=True, color=INK_SECONDARY)
            self.set_xy(self.right - key_w, y)
            self.cell(key_w, 6, self.txt(k), align="R")
            self.font(9.5, color=INK)
            self.set_xy(self.l_margin, y)
            self.multi_cell(self.epw - key_w - 2, 6, self.txt(v), align="R",
                            new_x=XPos.LMARGIN, new_y=YPos.NEXT)

    def kpi_grid(self, cards: list[dict], cols: int | None = None):
        """Rounded KPI cards laid out right-to-left: label, big value, coloured note."""
        cols = cols or (4 if len(cards) > 6 else 3)
        gap, card_h = 4, 26
        card_w = (self.epw - gap * (cols - 1)) / cols
        y0 = self.get_y()
        if y0 + card_h * ((len(cards) + cols - 1) // cols) > self.h - 25:
            self.add_page()
            y0 = self.get_y()
        for i, card in enumerate(cards):
            r, c = divmod(i, cols)
            x = self.right - (c + 1) * card_w - c * gap        # first card on the right
            y = y0 + r * (card_h + gap)
            self.set_fill_color(247, 248, 251)
            self.set_draw_color(*_hex_to_rgb(GRID))
            self.rect(x, y, card_w, card_h, style="DF", round_corners=True, corner_radius=2.5)
            self.set_fill_color(*_hex_to_rgb(PALETTE[0]))
            self.rect(x + card_w - 1.2, y + 4, 1.2, card_h - 8, style="F")   # accent strip (right)
            self.set_xy(x + 2, y + 3)
            self.font(8.5, color=INK_SECONDARY)
            self.cell(card_w - 6, 5, self.txt(card["label"]), align="R")
            self.set_xy(x + 2, y + 9)
            self.font(17, bold=True, color=INK)
            self.cell(card_w - 6, 9, self.txt(card["value"]), align="R")
            self.set_xy(x + 2, y + 19)
            self.font(7.5, color={True: GOOD, False: BAD}.get(card["good"], INK_MUTED))
            self.cell(card_w - 6, 4, self.txt(card["note"]), align="R")
        rows = (len(cards) + cols - 1) // cols
        self.set_y(y0 + rows * (card_h + gap) + 2)

    def bullet_list(self, items: list[str]):
        self.font(10, color=INK)
        for item in items:
            y = self.get_y()
            self.set_xy(self.right - 5, y)
            self.cell(5, 6, self.txt("•"), align="R")
            self.set_xy(self.l_margin, y)
            self.multi_cell(self.epw - 6, 6, self.txt(item), align="R",
                            new_x=XPos.LMARGIN, new_y=YPos.NEXT)
            self.ln(0.5)

    def table(self, df: pd.DataFrame, formats: dict | None = None, first_w: float = 40):
        """Navy header + zebra rows; first column on the right; header repeats on new pages."""
        formats = formats or {}
        cols = list(df.columns)
        rest = (self.epw - first_w) / max(1, len(cols) - 1)
        widths = [first_w] + [rest] * (len(cols) - 1)

        def draw_header():
            self.set_fill_color(*_hex_to_rgb(NAVY))
            self.font(8.5, bold=True, color="#FFFFFF")
            self.set_x(self.l_margin)
            for name, w in reversed(list(zip(cols, widths))):          # RTL column order
                self.cell(w, 8, self.txt(ar(str(name))), fill=True, align="C")
            self.ln()

        draw_header()
        self.set_draw_color(*_hex_to_rgb(GRID))
        for i, (_, row) in enumerate(df.iterrows()):
            if self.get_y() > self.h - 25:
                self.add_page()
                draw_header()
            self.set_fill_color(*((242, 245, 250) if i % 2 else (255, 255, 255)))
            self.font(8.5, color=INK)
            self.set_x(self.l_margin)
            for name, w in reversed(list(zip(cols, widths))):
                v = row[name]
                f = formats.get(name)
                text = (f(v) if f else (f"{v:%d/%m/%Y}" if isinstance(v, pd.Timestamp)
                                        else ("—" if pd.isna(v) else str(v))))
                self.cell(w, 7, self.txt(text), border="B", fill=True,
                          align="R" if f is None and not isinstance(v, (int, float, np.number)) else "C")
            self.ln()

    def chart(self, path: str, fig: go.Figure, heading: str | None = None, new_page: bool = False):
        """Embed a chart PNG at full content width, breaking the page when it won't fit."""
        w_px, h_px = _img_size(fig)
        img_h = self.epw * h_px / w_px
        if new_page or self.get_y() + img_h + 16 > self.h - 18:
            self.add_page()
        self.section_title(heading or fig.layout.title.text or "")
        self.image(path, x=self.l_margin, w=self.epw)
        self.ln(4)


TABLE_FORMATS = {COL_PRODUCED: _fmt_num, COL_IDEAL: _fmt_num, COL_DEFECTS: _fmt_num,
                 COL_EFFICIENCY: _fmt_pct, COL_DEFECT_RATE: lambda v: _fmt_pct(v, 2),
                 "Shortfall": _fmt_num, "Avg_Per_Shift": lambda v: _fmt_num(v, 1),
                 "Days": _fmt_num, "Shifts_Worked": _fmt_num, "Machines": _fmt_num,
                 "Rank": lambda v: "—" if pd.isna(v) else str(v),
                 "Absent_Days": _fmt_num, "Late_Days": _fmt_num, "Idle_Shifts": _fmt_num,
                 "Scheduled": _fmt_num, "Attendance_Pct": lambda v: _fmt_pct(v, 0)}


def _pdf_ready(fig: go.Figure) -> go.Figure:
    """Print copy: white background, dark ink, no title (the PDF prints it as a heading)."""
    f = go.Figure(fig)
    f.update_layout(template="plotly_white", paper_bgcolor="#ffffff", plot_bgcolor="#ffffff",
                    font=dict(family="Segoe UI, Tahoma, Arial", size=14, color=INK), title_text="",
                    margin=dict(l=20, r=30, t=50, b=30))
    return f


def render_chart_images(items: list[tuple[str, go.Figure]], out_dir: str) -> tuple[dict[str, str], str | None]:
    """Snapshot Plotly figures to PNG files with kaleido.

    * PNGs go to a TemporaryDirectory owned by the caller and are deleted once
      the PDF is assembled.
    * `pio.write_images` (plotly >= 6.1) renders the whole batch with ONE
      headless-browser session - essential for the all-workers ZIP (dozens of
      charts). Falls back to per-figure `write_image` otherwise.
    * kaleido v1 drives a local Chrome; if none is installed run `plotly_get_chrome`.
      Failures are reported, never fatal - the PDF is still built.
    """
    keys = [k for k, _ in items]
    files = [os.path.join(out_dir, f"{i:03d}.png") for i in range(len(items))]
    printable = [_pdf_ready(f) for _, f in items]
    sizes = [_img_size(f) for _, f in items]
    error = None
    try:
        if hasattr(pio, "write_images"):
            pio.write_images(printable, files, format="png", scale=2,
                             width=[w for w, _ in sizes], height=[h for _, h in sizes])
        else:
            raise RuntimeError("batch export unavailable")
    except Exception:
        for fig, path, (w, h) in zip(printable, files, sizes):
            try:
                fig.write_image(path, format="png", width=w, height=h, scale=2)
            except Exception as exc:
                error = f"{type(exc).__name__}: {exc}"
    return {k: p for k, p in zip(keys, files) if os.path.exists(p)}, error


CHART_ORDER = ["trend", "efficiency_trend", "by_machine", "defect_rate", "issues", "workers",
               "by_shift", "shift_share", "by_category", "scatter", "heatmap"]
WORKER_CHART_ORDER = ["w_daily", "w_machines", "w_types", "w_issues"]


def build_pdf(df: pd.DataFrame, schema: dict, cards: list[dict], figs: dict[str, go.Figure],
              meta: dict) -> tuple[bytes, str | None]:
    """Main report: cover (scope, KPIs, insights) -> charts -> machine & worker tables."""
    pdf = ReportPDF(REPORT_TITLE, f"{COMPANY_NAME}  ·  {meta['period']}  ·  "
                                  f"تاريخ التقرير {date.today():%d/%m/%Y}")
    pdf.add_page()
    pdf.section_title("نطاق التقرير")
    pdf.key_values([("الملف", meta["file"]), ("الفترة", meta["period"]),
                    ("الفلاتر", meta["filters"]), ("عدد السجلات", f"{len(df):,}")])
    pdf.section_title("مؤشرات الأداء الرئيسية")
    pdf.kpi_grid(cards)
    if meta["insights"]:
        pdf.section_title("أبرز الملاحظات")
        pdf.bullet_list(meta["insights"])

    with tempfile.TemporaryDirectory(prefix="prod_report_") as tmp:
        items = [(k, figs[k]) for k in CHART_ORDER if k in figs]
        images, chart_error = render_chart_images(items, tmp)
        first = True
        for key, fig in items:
            if key in images:
                pdf.chart(images[key], fig, new_page=first)
                first = False
        if chart_error and not images:
            pdf.add_page()
            pdf.section_title("الرسوم البيانية")
            pdf.font(10, color=BAD)
            pdf.multi_cell(0, 6, pdf.txt("تعذر رسم المخططات (يحتاج kaleido إلى متصفح Chrome - شغّل "
                                         "plotly_get_chrome). التفاصيل: " + chart_error), align="R")
        # leaving the `with` block deletes every temporary PNG

    league = summarize(df, COL_MACHINE, schema).sort_values(COL_PRODUCED, ascending=False).head(25)
    pdf.add_page()
    pdf.section_title(f"ترتيب المكنات (أعلى {len(league)} حسب الإنتاج)")
    pdf.table(league, TABLE_FORMATS, first_w=42)

    if schema["operator"]:
        ws = worker_summary(df, schema)
        if not ws.empty:
            cols = [c for c in ["Rank", COL_OPERATOR, "Days", "Absent_Days", "Late_Days", COL_PRODUCED,
                                COL_EFFICIENCY, "Avg_Per_Shift"] if c in ws.columns]
            pdf.add_page()
            pdf.section_title("ترتيب العمال")
            pdf.table(ws[cols], TABLE_FORMATS, first_w=16)
    return bytes(pdf.output()), chart_error


def _worker_pdf(name: str, b: dict, schema: dict, images: dict[str, str], period: str) -> bytes:
    """Personal report for one worker (chart images already rendered)."""
    pdf = ReportPDF(f"تقرير العامل: {name}",
                    f"{COMPANY_NAME}  ·  {period}  ·  تاريخ التقرير {date.today():%d/%m/%Y}")
    pdf.add_page()
    pdf.section_title("بيانات العامل")
    pdf.key_values(b["facts"])
    pdf.section_title("مؤشرات الأداء")
    pdf.kpi_grid(b["cards"])
    if b["insights"]:
        pdf.section_title("ملخص الأداء")
        pdf.bullet_list(b["insights"])
    first = True
    for key in WORKER_CHART_ORDER:
        if key in images:
            pdf.chart(images[key], b["figs"][key], new_page=first)
            first = False
    pdf.add_page()
    pdf.section_title("الأداء على كل مكنة (أيام الحضور فقط)")
    pdf.table(worker_machine_table(b["wdf"], schema), TABLE_FORMATS, first_w=42)
    pdf.section_title("الأداء اليومي")
    # notes are too long for fixed-width PDF cells; the reasons are listed in the summary above
    pdf.table(worker_daily_table(b["wdf"], schema).drop(columns=["Day_Notes"]), TABLE_FORMATS, first_w=26)
    return bytes(pdf.output())


def worker_facts(name: str, wdf: pd.DataFrame, row: pd.Series, period: str) -> list[tuple[str, str]]:
    """Header facts for a worker report: period, shifts, attendance and machines."""
    shifts = wdf.drop_duplicates([COL_DATE, COL_SHIFT])

    def dates_of(status):
        d = shifts.loc[shifts[COL_STATUS] == status, COL_DATE]
        return f"{len(d)} ({_short_dates(d)})" if len(d) else "لا يوجد"

    return [("الاسم", name), ("الفترة", period),
            ("الورديات", "، ".join(sorted(wdf[COL_SHIFT].unique()))),
            ("أيام العمل", f"{row['Days']} من أصل {row['Scheduled']} وردية مسجلة باسمه "
                           f"(نسبة الحضور {row['Attendance_Pct']:.0f}%)"),
            ("أيام الغياب", dates_of(STATUS_ABSENT)),
            ("أيام التأخير", dates_of(STATUS_LATE)),
            ("حضور بدون إنتاج", dates_of(STATUS_IDLE)),
            ("المكنات", machines_text(working_rows(wdf)))]


def machines_text(wdf: pd.DataFrame) -> str:
    """Machines grouped by brand: '90، 91، 92 من ماركة LONATI GE؛ 7، 8 من ماركة SOSSAN'."""
    if wdf.empty:
        return "—"
    if COL_BRAND not in wdf.columns or not MACHINE_INCLUDES_BRAND:
        return "، ".join(natural_sorted(wdf[COL_MACHINE].unique()))
    pairs = wdf[[COL_MACHINE, COL_BRAND]].drop_duplicates()
    parts = []
    for brand, g in sorted(pairs.groupby(COL_BRAND), key=lambda kv: -len(kv[1])):
        nums = natural_sorted(g[COL_MACHINE].str.split(" - ").str[0].unique())
        parts.append(f"{'، '.join(nums)} من ماركة {brand}")
    return "؛ ".join(parts)


def _worker_bundle(df: pd.DataFrame, schema: dict, name: str, ws: pd.DataFrame,
                   team_eff: float, period: str) -> dict:
    """Everything one worker's report needs: rows, facts, cards, insights, charts."""
    wdf = df[df[COL_OPERATOR] == name]
    row = ws.set_index(COL_OPERATOR).loc[name].copy()
    row[COL_OPERATOR] = name
    return {"wdf": wdf, "row": row,
            "facts": worker_facts(name, wdf, row, period),
            "cards": build_worker_cards(row, ws, team_eff, schema, wdf),
            "insights": build_worker_insights(wdf, schema, team_eff),
            "figs": build_worker_charts(wdf, schema)}


def build_worker_pdf(df: pd.DataFrame, schema: dict, name: str, period: str) -> tuple[bytes, str | None]:
    ws = worker_summary(df, schema)
    b = _worker_bundle(df, schema, name, ws, team_efficiency(df, schema), period)
    with tempfile.TemporaryDirectory(prefix="worker_report_") as tmp:
        images, err = render_chart_images([(k, b["figs"][k]) for k in WORKER_CHART_ORDER if k in b["figs"]], tmp)
        return _worker_pdf(name, b, schema, images, period), err


def build_all_workers_zip(df: pd.DataFrame, schema: dict, period: str,
                          progress=None) -> tuple[bytes, str | None]:
    """ZIP with one PDF per worker. All charts are rendered in a single kaleido batch."""
    ws = worker_summary(df, schema)
    team_eff = team_efficiency(df, schema)
    bundles = {n: _worker_bundle(df, schema, n, ws, team_eff, period) for n in ws[COL_OPERATOR]}
    items = [(f"{n}|{k}", b["figs"][k]) for n, b in bundles.items()
             for k in WORKER_CHART_ORDER if k in b["figs"]]
    buf = io.BytesIO()
    with tempfile.TemporaryDirectory(prefix="workers_zip_") as tmp:
        if progress:
            progress(0.05, "جارٍ رسم المخططات…")
        images, err = render_chart_images(items, tmp)
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for i, (n, b) in enumerate(bundles.items()):
                own = {k: images[f"{n}|{k}"] for k in b["figs"] if f"{n}|{k}" in images}
                zf.writestr(f"تقرير_{n}.pdf", _worker_pdf(n, b, schema, own, period))
                if progress:
                    progress(0.3 + 0.7 * (i + 1) / len(bundles), f"تقرير {n}")
    return buf.getvalue(), err


# =============================================================================
# 8. STREAMLIT UI
# =============================================================================
def sidebar_upload() -> tuple[bytes | None, str]:
    st.sidebar.title("🏭 لوحة تقارير الإنتاج")
    up = st.sidebar.file_uploader("ارفع ملف الإنتاج (Excel)", type=["xlsx", "xls"],
                                  help="اسحب ملفاً جديداً في أي وقت وسيُعاد حساب كل شيء.")
    if up is not None:
        st.session_state.pop("use_demo", None)
        return up.getvalue(), up.name
    if st.session_state.get("use_demo"):
        # Build the demo once per session: xlsx bytes embed a timestamp, so
        # regenerating would change the file signature and wipe caches each rerun.
        if "demo_bytes" not in st.session_state:
            buf = io.BytesIO()
            make_sample_data().to_excel(buf, index=False, sheet_name="الإنتاج")
            st.session_state["demo_bytes"] = buf.getvalue()
        return st.session_state["demo_bytes"], "بيانات_تجريبية.xlsx"
    return None, ""


def reset_on_new_file(file_bytes: bytes) -> str:
    """New upload -> clear st.cache_data and every generated report.

    The file's MD5 is the dataset signature; widget keys embed it too, so the
    filters are re-created with defaults matching the new data.
    """
    sig = hashlib.md5(file_bytes).hexdigest()
    if st.session_state.get("file_sig") != sig:
        st.cache_data.clear()
        st.session_state.pop("built", None)
        st.session_state["file_sig"] = sig
    return sig


def on_demand_download(container, key: str, sig: str, build_label: str, download_label: str,
                       builder, file_name: str, mime: str, spinner: str):
    """Slow reports (PDF/ZIP) are built on click and cached against `sig`
    (file + filters + selection); afterwards the button turns into a download."""
    store = st.session_state.setdefault("built", {})
    entry = store.get(key)
    if not entry or entry[0] != sig:
        if container.button(build_label, key=f"btn_{key}", width="stretch"):
            with st.spinner(spinner):
                data, err = builder()
            store[key] = (sig, data, err)
            st.rerun()
        return
    container.download_button(download_label, entry[1], file_name=file_name, mime=mime,
                              width="stretch", type="primary", key=f"dl_{key}")
    if entry[2]:
        container.warning(f"تعذر رسم بعض المخططات: {entry[2][:200]}")


def landing_page():
    st.title("لوحة تقارير الإنتاج")
    st.markdown("ارفع ملف Excel من الشريط الجانبي لعرض اللوحة والتقارير.")
    c1, c2 = st.columns([3, 2])
    with c1:
        st.subheader("الأعمدة المتوقعة في الملف")
        wide = [(f"{q} / {w}", f"كمية وعامل الوردية {s}") for s, (q, w) in WIDE_SHIFT_COLUMNS.items()]
        rows = [("التاريخ", "مطلوب"), ("رقم المكنة", "مطلوب"), ("الماركة", "اختياري (تُدمج مع رقم المكنة)"),
                ("الإجمالي (أو أعمدة الورديات)", "مطلوب")] + [(a, "اختياري") for a, _ in wide] + [
            ("الإنتاج المثالي", "اختياري"), ("نسبة الإنتاج", "اختياري"), ("النوع", "اختياري"),
            ("ملاحظات", "اختياري"), ("الوردية / العامل / العيوب", "اختياري")]
        st.dataframe(pd.DataFrame(rows, columns=["العمود", "الحالة"]), hide_index=True, width="stretch")
        st.caption("يُكتشف صف العناوين تلقائياً حتى لو كان تحت عنوان الجدول. "
                   "لأسماء أعمدة مختلفة عدّل COLUMN_ALIASES في أعلى ملف app.py.")
    with c2:
        st.subheader("لا يوجد ملف بعد؟")
        if st.button("جرّب ببيانات تجريبية", type="primary", width="stretch"):
            st.session_state["use_demo"] = True
            st.rerun()
        buf = io.BytesIO()
        make_sample_data().to_excel(buf, index=False, sheet_name="الإنتاج")
        st.download_button("تحميل نموذج ملف (.xlsx)", buf.getvalue(), "نموذج_الإنتاج.xlsx",
                           width="stretch",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def render_metrics(cards: list[dict], per_row: int | None = None):
    per_row = per_row or (4 if len(cards) > 6 else 3)
    cols = []
    for _ in range(0, len(cards), per_row):     # rows of 3 so values never truncate
        cols += st.columns(per_row)
    for col, card in zip(cols, cards):
        if card["delta"] is None:
            color = "off"
        else:   # Streamlit colours by sign; "inverse" flips it for lower-is-better metrics
            positive = not card["delta"].startswith("-")
            color = "normal" if card["good"] is None or card["good"] == positive else "inverse"
        col.metric(card["label"], card["value"], card["delta"], delta_color=color,
                   help=card["help"] or None, border=True)


def column_config(df: pd.DataFrame, schema: dict) -> dict:
    """Arabic column configs for st.dataframe (keys are the displayed Arabic names)."""
    whole = bool((df[COL_PRODUCED] % 1 == 0).all()) if COL_PRODUCED in df else True
    cfg = {ar(COL_DATE): st.column_config.DateColumn(ar(COL_DATE), format="DD/MM/YYYY"),
           ar(COL_PRODUCED): st.column_config.NumberColumn(ar(COL_PRODUCED), format="%d" if whole else "%.1f"),
           ar(COL_IDEAL): st.column_config.NumberColumn(ar(COL_IDEAL), format="%.1f"),
           ar("Avg_Per_Shift"): st.column_config.NumberColumn(ar("Avg_Per_Shift"), format="%.1f"),
           ar("Shortfall"): st.column_config.NumberColumn(ar("Shortfall"), format="%.1f"),
           ar("Attendance_Pct"): st.column_config.NumberColumn(ar("Attendance_Pct"), format="%.0f%%")}
    if schema["efficiency"]:
        cfg[ar(COL_EFFICIENCY)] = st.column_config.ProgressColumn(
            ar(COL_EFFICIENCY), format="%.1f%%", min_value=0, max_value=100)
    if schema["defects"]:
        cfg[ar(COL_DEFECT_RATE)] = st.column_config.NumberColumn(ar(COL_DEFECT_RATE), format="%.2f%%")
    return cfg


def workers_tab(df: pd.DataFrame, schema: dict, sig: str, period: str, plot_cfg: dict):
    if not schema["operator"]:
        st.info("لا يوجد عمود للعمال في هذا الملف.")
        return
    ws = worker_summary(df, schema)
    if ws.empty:
        st.info("لا توجد سجلات عمال ضمن الفلاتر الحالية.")
        return
    team_eff = team_efficiency(df, schema)

    # ---- one worker -----------------------------------------------------------
    names = sorted(ws[COL_OPERATOR])
    top, dl = st.columns([2, 1])
    name = top.selectbox("اختر العامل", names, key=f"worker_{sig}")
    b = _worker_bundle(df, schema, name, ws, team_eff, period)
    wdf, cards, insights, figs = b["wdf"], b["cards"], b["insights"], b["figs"]

    with dl:
        st.markdown("**تقارير العامل**")
        on_demand_download(st, f"wpdf_{name}", sig, "📄 إنشاء تقرير PDF للعامل", "⬇️ تحميل تقرير PDF للعامل",
                           lambda: build_worker_pdf(df, schema, name, period),
                           f"تقرير_{name}.pdf", "application/pdf", "جارٍ إنشاء تقرير العامل…")
        st.download_button("⬇️ تحميل ملف Excel للعامل",
                           build_worker_excel(name, wdf, schema, cards, insights, b["facts"]),
                           file_name=f"تقرير_{name}.xlsx", width="stretch",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    st.subheader(f"👷 {name}")
    st.caption(" · ".join(f"{k}: {v}" for k, v in b["facts"][2:]))
    render_metrics(cards)
    if insights:
        st.markdown("\n".join(f"- {line}" for line in insights))
    st.plotly_chart(figs["w_daily"], width="stretch", config=plot_cfg)
    c1, c2 = st.columns(2)
    c1.plotly_chart(figs["w_machines"], width="stretch", config=plot_cfg)
    side = [k for k in ("w_types", "w_issues") if k in figs]
    if side:
        c2.plotly_chart(figs[side[0]], width="stretch", config=plot_cfg)
    if len(side) > 1:
        st.plotly_chart(figs[side[1]], width="stretch", config=plot_cfg)

    t1, t2 = st.tabs(["الأداء اليومي", "كل السجلات"])
    with t1:
        st.dataframe(to_display(worker_daily_table(wdf, schema)), hide_index=True, width="stretch",
                     column_config=column_config(wdf, schema))
    with t2:
        st.dataframe(to_display(wdf.drop(columns=[COL_OPERATOR])), hide_index=True, width="stretch",
                     height=420, column_config=column_config(wdf, schema))

    # ---- all workers ----------------------------------------------------------
    st.divider()
    st.subheader("ترتيب كل العمال")
    a, b = st.columns([3, 1])
    a.plotly_chart(worker_leaderboard(ws, schema, team_eff, highlight=name), width="stretch", config=plot_cfg)
    with b:
        st.markdown("**تقارير كل العمال**")
        st.caption(f"ملف مضغوط فيه تقرير PDF لكل عامل ({len(ws)} تقريراً) جاهز للطباعة والتوزيع.")

        def _zip():
            bar = st.progress(0.0, text="جارٍ التحضير…")
            out = build_all_workers_zip(df, schema, period, lambda p, t: bar.progress(min(p, 1.0), text=t))
            bar.empty()
            return out
        on_demand_download(st, "workers_zip", sig, "📦 إنشاء تقارير كل العمال", "⬇️ تحميل تقارير كل العمال (ZIP)",
                           _zip, f"تقارير_العمال_{date.today():%Y%m%d}.zip", "application/zip",
                           "جارٍ إنشاء تقارير العمال…")
    st.dataframe(to_display(ws), hide_index=True, width="stretch", column_config=column_config(ws, schema))


def main():
    st.markdown(RTL_CSS, unsafe_allow_html=True)
    file_bytes, file_name = sidebar_upload()
    if file_bytes is None:
        landing_page()
        return
    sig = reset_on_new_file(file_bytes)

    # ---- Load -----------------------------------------------------------------
    try:
        sheets = list_sheets(file_bytes)
        sheet = sheets[0] if len(sheets) == 1 else st.sidebar.selectbox("ورقة العمل", sheets, key=f"sheet_{sig}")
        df_all, schema = load_data(file_bytes, sheet)
    except Exception as exc:
        st.error(f"تعذرت قراءة الملف **{file_name}**: {exc}")
        return
    if df_all.empty:
        st.warning("لا توجد صفوف بتاريخ صالح في هذه الورقة.")
        return

    # ---- Global filters (keys embed the file signature -> auto-reset) ----------
    st.sidebar.header("الفلاتر")
    dmin, dmax = df_all[COL_DATE].min().date(), df_all[COL_DATE].max().date()
    rng = st.sidebar.date_input("الفترة", (dmin, dmax), min_value=dmin, max_value=dmax,
                                key=f"dates_{sig}", format="DD/MM/YYYY")
    start, end = (rng if isinstance(rng, (tuple, list)) and len(rng) == 2 else (dmin, dmax))
    machines = st.sidebar.multiselect("المكنات", natural_sorted(df_all[COL_MACHINE].unique()),
                                      key=f"machines_{sig}", placeholder="كل المكنات")
    shifts_all = sorted(df_all[COL_SHIFT].unique())
    shifts = (st.sidebar.multiselect("الورديات", shifts_all, key=f"shifts_{sig}",
                                     placeholder="كل الورديات") if schema["shift"] else [])
    categories = (st.sidebar.multiselect("أنواع المنتجات", sorted(df_all[COL_CATEGORY].unique()),
                                         key=f"cats_{sig}", placeholder="كل الأنواع")
                  if schema["category"] else [])

    df = apply_filters(df_all, start, end, machines, shifts, categories)
    span = (end - start).days + 1
    prev_df = apply_filters(df_all, start - timedelta(days=span), start - timedelta(days=1),
                            machines, shifts, categories)
    kpis = compute_kpis(df, schema)
    prev = compute_kpis(prev_df, schema) if not prev_df.empty else None
    cards = build_kpi_cards(kpis, prev, schema)
    charts = build_charts(df, schema, shift_color_map(shifts_all))
    insights = build_insights(df, schema)

    filters_text = "؛ ".join(filter(None, [
        f"المكنات: {'، '.join(machines)}" if machines else "كل المكنات",
        (f"الورديات: {'، '.join(shifts)}" if shifts else "كل الورديات") if schema["shift"] else None,
        (f"الأنواع: {'، '.join(categories)}" if categories else "كل الأنواع") if schema["category"] else None,
    ]))
    period = f"من {start:%d/%m/%Y} إلى {end:%d/%m/%Y}"
    meta = {"file": file_name, "period": period, "filters": filters_text, "insights": insights}

    st.title("لوحة تقارير الإنتاج")
    st.caption(f"**{file_name}** · {period} · {filters_text} · {len(df):,} من {len(df_all):,} سجل")
    if df.empty:
        st.warning("لا توجد سجلات تطابق الفلاتر الحالية.")
        return

    # ---- Exports (sidebar) ------------------------------------------------------
    st.sidebar.header("التقارير")
    st.sidebar.download_button("⬇️ تحميل تقرير Excel", build_excel(df, schema, cards, meta),
                               file_name=f"production_report_{date.today():%Y%m%d}.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               width="stretch", type="primary")
    filt_sig = hashlib.md5(f"{sig}|{start}|{end}|{machines}|{shifts}|{categories}".encode()).hexdigest()
    on_demand_download(st.sidebar, "main_pdf", filt_sig, "📄 إنشاء تقرير PDF", "⬇️ تحميل تقرير PDF",
                       lambda: build_pdf(df, schema, cards, charts, meta),
                       f"production_report_{date.today():%Y%m%d}.pdf", "application/pdf",
                       "جارٍ رسم المخططات وإنشاء ملف PDF…")

    # ---- Tabs -------------------------------------------------------------------
    tab_exec, tab_perf, tab_workers, tab_data = st.tabs(
        ["📊 الملخص التنفيذي", "⚙️ تحليل الأداء", "👷 العمال", "🗂️ جدول البيانات"])
    plot_cfg = {"displaylogo": False}

    with tab_exec:
        render_metrics(cards)
        st.plotly_chart(charts["trend"], width="stretch", config=plot_cfg)
        left, right = st.columns([2, 3])
        with left:
            st.subheader("أبرز الملاحظات")
            st.markdown("\n".join(f"- {line}" for line in insights))
        with right:
            if "efficiency_trend" in charts:
                st.plotly_chart(charts["efficiency_trend"], width="stretch", config=plot_cfg)

    with tab_perf:
        paired = [k for k in ("by_machine", "issues", "defect_rate", "by_category",
                              "by_shift", "shift_share") if k in charts]
        for i in range(0, len(paired), 2):
            for col, key in zip(st.columns(2), paired[i:i + 2]):
                col.plotly_chart(charts[key], width="stretch", config=plot_cfg)
        for key in ("scatter", "heatmap"):
            if key in charts:
                st.plotly_chart(charts[key], width="stretch", config=plot_cfg)

    with tab_workers:
        workers_tab(df, schema, filt_sig, period, plot_cfg)

    with tab_data:
        f1, f2 = st.columns([2, 3])
        query = f1.text_input("بحث في كل الأعمدة", placeholder="مثال: 102 أو صباحي", key=f"search_{sig}")
        shown = to_display(df)
        visible = f2.multiselect("الأعمدة", list(shown.columns), default=list(shown.columns), key=f"cols_{sig}")
        view = shown
        if query:
            hit = shown.astype(str).apply(lambda c: c.str.contains(query, case=False, regex=False))
            view = shown[hit.any(axis=1)]
        st.caption(f"{len(view):,} صف · اضغط على عنوان العمود للترتيب")
        st.dataframe(view[visible] if visible else view, width="stretch", height=560,
                     hide_index=True, column_config=column_config(df, schema))


if __name__ == "__main__":
    main()

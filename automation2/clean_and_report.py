"""
Data Cleaning & Reporting Automation
=====================================
Handles: missing values, duplicates, inconsistent data, outliers, type errors
Outputs: cleaned CSV + formatted Excel report with charts
"""

import pandas as pd
import numpy as np
import warnings
warnings.filterwarnings("ignore")

# ─────────────────────────────────────────────
# 1. INGEST
# ─────────────────────────────────────────────
INPUT_FILE  = "raw_data.csv"
OUTPUT_XLSX = "automated_report.xlsx"
OUTPUT_CSV  = "clean_data.csv"

df = pd.read_csv(INPUT_FILE)
original_shape = df.shape
print(f"[INGEST] {original_shape[0]} rows × {original_shape[1]} columns loaded")

# ─────────────────────────────────────────────
# 2. DETECT — build an issue log before fixing
# ─────────────────────────────────────────────
issue_log = []

nulls = df.isnull().sum()
for col in nulls[nulls > 0].index:
    issue_log.append({
        "Issue Type": "Missing value",
        "Column": col,
        "Count": int(nulls[col]),
        "Action": "Median impute (numeric) / Mode impute (text)"
    })

dupes = int(df.duplicated().sum())
issue_log.append({
    "Issue Type": "Exact duplicate rows",
    "Column": "All columns",
    "Count": dupes,
    "Action": "Keep first occurrence"
})

date_col = "order_date"
bad_dates = pd.to_datetime(df[date_col], errors="coerce").isna().sum()
issue_log.append({
    "Issue Type": "Unparseable dates",
    "Column": date_col,
    "Count": int(bad_dates),
    "Action": "pd.to_datetime(errors='coerce') → NaT"
})

text_cols = ["city", "status"]
for col in text_cols:
    n_inconsistent = df[col].dropna().apply(lambda x: x != x.strip().title()).sum()
    issue_log.append({
        "Issue Type": "Case / whitespace inconsistency",
        "Column": col,
        "Count": int(n_inconsistent),
        "Action": "str.strip().str.title()"
    })

numeric_cols = ["revenue", "age"]
outlier_counts = {}
for col in numeric_cols:
    s = pd.to_numeric(df[col], errors="coerce").dropna()
    z = (s - s.mean()) / s.std()
    n_out = int((z.abs() > 3).sum())
    outlier_counts[col] = n_out
    issue_log.append({
        "Issue Type": "Outlier (|z| > 3)",
        "Column": col,
        "Count": n_out,
        "Action": "Cap at 3σ boundary"
    })

issue_df = pd.DataFrame(issue_log)
print(f"[DETECT] {len(issue_log)} issue categories found")

# ─────────────────────────────────────────────
# 3. CLEAN
# ─────────────────────────────────────────────
df = df.drop_duplicates().reset_index(drop=True)

for col in df.select_dtypes(include="number").columns:
    df[col] = pd.to_numeric(df[col], errors="coerce")
    median = df[col].median()
    df[col].fillna(median, inplace=True)

for col in df.select_dtypes(include="object").columns:
    mode = df[col].mode()
    fill = mode[0] if not mode.empty else "Unknown"
    df[col].fillna(fill, inplace=True)

df[date_col] = pd.to_datetime(df[date_col], errors="coerce")
df[date_col].fillna(df[date_col].mode()[0], inplace=True)

for col in text_cols:
    df[col] = df[col].str.strip().str.title()

def cap_outliers(series, z_thresh=3):
    mean, std = series.mean(), series.std()
    lower, upper = mean - z_thresh * std, mean + z_thresh * std
    return series.clip(lower=lower, upper=upper)

for col in numeric_cols:
    df[col] = cap_outliers(df[col])

df.to_csv(OUTPUT_CSV, index=False)
clean_shape = df.shape
print(f"[CLEAN]  {clean_shape[0]} rows × {clean_shape[1]} columns → {OUTPUT_CSV}")

# ─────────────────────────────────────────────
# 4. ANALYSE — summary stats & KPIs
# ─────────────────────────────────────────────
summary = df.groupby("product").agg(
    Orders=("customer_id", "count"),
    Total_Revenue=("revenue", "sum"),
    Avg_Revenue=("revenue", "mean"),
    Avg_Age=("age", "mean"),
).round(2).reset_index()

city_revenue = df.groupby("city")["revenue"].sum().sort_values(ascending=False).reset_index()
city_revenue.columns = ["City", "Total Revenue"]

monthly = df.copy()
monthly["month"] = monthly[date_col].dt.to_period("M").astype(str)
monthly_rev = monthly.groupby("month")["revenue"].sum().reset_index()
monthly_rev.columns = ["Month", "Revenue"]

status_counts = df["status"].value_counts().reset_index()
status_counts.columns = ["Status", "Count"]

print(f"[ANALYSE] KPIs computed — {len(summary)} product lines, {len(city_revenue)} cities")

# ─────────────────────────────────────────────
# 5. REPORT — formatted Excel workbook
# ─────────────────────────────────────────────
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows

TEAL   = "1D9E75"
PURPLE = "534AB7"
AMBER  = "BA7517"
CORAL  = "D85A30"
GRAY   = "444441"
LGRAY  = "F1EFE8"
WHITE  = "FFFFFF"
RED    = "E24B4A"
GREEN  = "1D9E75"

thin = Side(style="thin", color="D3D1C7")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

def header_cell(ws, row, col, value, bg=TEAL, fg=WHITE, size=11, bold=True, wrap=False):
    c = ws.cell(row=row, column=col, value=value)
    c.font = Font(name="Arial", bold=bold, color=fg, size=size)
    c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=wrap)
    c.border = border
    return c

def data_cell(ws, row, col, value, fmt=None, bold=False, bg=None, align="left"):
    c = ws.cell(row=row, column=col, value=value)
    c.font = Font(name="Arial", bold=bold, size=10)
    c.alignment = Alignment(horizontal=align, vertical="center")
    c.border = border
    if fmt:
        c.number_format = fmt
    if bg:
        c.fill = PatternFill("solid", fgColor=bg)
    return c

wb = Workbook()

# ── SHEET 1: DASHBOARD ──────────────────────────────────────
ws1 = wb.active
ws1.title = "Dashboard"
ws1.sheet_view.showGridLines = False
ws1.column_dimensions["A"].width = 3

ws1.row_dimensions[1].height = 8
ws1.row_dimensions[2].height = 40

# Title banner
ws1.merge_cells("B2:M2")
title_cell = ws1["B2"]
title_cell.value = "Data Cleaning & Reporting — Automated Dashboard"
title_cell.font = Font(name="Arial", bold=True, size=18, color=WHITE)
title_cell.fill = PatternFill("solid", fgColor=TEAL)
title_cell.alignment = Alignment(horizontal="center", vertical="center")

ws1.row_dimensions[3].height = 8

# KPI cards row
kpis = [
    ("Total Records", original_shape[0], None),
    ("Clean Records", clean_shape[0], None),
    ("Issues Fixed", original_shape[0] - clean_shape[0] + dupes, None),
    ("Total Revenue", f"₹{df['revenue'].sum():,.0f}", None),
    ("Avg Revenue", f"₹{df['revenue'].mean():,.0f}", None),
    ("Products", df['product'].nunique(), None),
]

kpi_cols = [2, 4, 6, 8, 10, 12]
for i, (label, value, _) in enumerate(kpis):
    col = kpi_cols[i]
    ws1.merge_cells(start_row=4, start_column=col, end_row=4, end_column=col+1)
    ws1.merge_cells(start_row=5, start_column=col, end_row=5, end_column=col+1)
    ws1.merge_cells(start_row=6, start_column=col, end_row=6, end_column=col+1)

    top = ws1.cell(row=4, column=col, value=label)
    top.font = Font(name="Arial", size=9, color="888780", bold=False)
    top.fill = PatternFill("solid", fgColor=LGRAY)
    top.alignment = Alignment(horizontal="center", vertical="center")

    mid = ws1.cell(row=5, column=col, value=value)
    mid.font = Font(name="Arial", size=14, bold=True, color=GRAY)
    mid.fill = PatternFill("solid", fgColor=LGRAY)
    mid.alignment = Alignment(horizontal="center", vertical="center")

    bot = ws1.cell(row=6, column=col)
    bot.fill = PatternFill("solid", fgColor=TEAL)

    for r in [4, 5, 6]:
        ws1.row_dimensions[r].height = 22

ws1.row_dimensions[7].height = 16

# Revenue by Product (bar chart data)
ws1.cell(row=8, column=2, value="Revenue by Product").font = Font(name="Arial", bold=True, size=11, color=GRAY)
header_cell(ws1, 9, 2, "Product", bg=PURPLE)
header_cell(ws1, 9, 3, "Total Revenue (₹)", bg=PURPLE)
header_cell(ws1, 9, 4, "Orders", bg=PURPLE)
header_cell(ws1, 9, 5, "Avg Revenue (₹)", bg=PURPLE)

for r_idx, row in enumerate(summary.itertuples(), start=10):
    bg = LGRAY if r_idx % 2 == 0 else WHITE
    data_cell(ws1, r_idx, 2, row.product, bg=bg)
    data_cell(ws1, r_idx, 3, row.Total_Revenue, fmt='#,##0', bg=bg, align="right")
    data_cell(ws1, r_idx, 4, row.Orders, bg=bg, align="center")
    data_cell(ws1, r_idx, 5, row.Avg_Revenue, fmt='#,##0', bg=bg, align="right")

data_end = 9 + len(summary)

# Bar chart — revenue by product
bar = BarChart()
bar.type = "col"
bar.title = "Revenue by Product"
bar.y_axis.title = "Revenue (₹)"
bar.x_axis.title = "Product"
bar.style = 10
bar.width = 14
bar.height = 9

cats = Reference(ws1, min_col=2, min_row=10, max_row=data_end)
vals = Reference(ws1, min_col=3, min_row=9, max_row=data_end)
bar.add_data(vals, titles_from_data=True)
bar.set_categories(cats)
bar.series[0].graphicalProperties.solidFill = TEAL
ws1.add_chart(bar, "G8")

# Monthly trend (line chart)
ws1.cell(row=8, column=2).offset(row=len(summary)+3).value  # spacing
trend_start_row = data_end + 3
ws1.cell(row=trend_start_row, column=2, value="Monthly Revenue Trend").font = Font(name="Arial", bold=True, size=11, color=GRAY)
header_cell(ws1, trend_start_row+1, 2, "Month", bg=AMBER)
header_cell(ws1, trend_start_row+1, 3, "Revenue (₹)", bg=AMBER)
for r_idx, row in enumerate(monthly_rev.itertuples(), start=trend_start_row+2):
    bg = LGRAY if r_idx % 2 == 0 else WHITE
    data_cell(ws1, r_idx, 2, row.Month, bg=bg)
    data_cell(ws1, r_idx, 3, row.Revenue, fmt='#,##0', bg=bg, align="right")

trend_end = trend_start_row + 1 + len(monthly_rev)
line = LineChart()
line.title = "Monthly Revenue Trend"
line.y_axis.title = "Revenue (₹)"
line.style = 10
line.width = 14
line.height = 9
l_cats = Reference(ws1, min_col=2, min_row=trend_start_row+2, max_row=trend_end)
l_vals = Reference(ws1, min_col=3, min_row=trend_start_row+1, max_row=trend_end)
line.add_data(l_vals, titles_from_data=True)
line.set_categories(l_cats)
line.series[0].graphicalProperties.line.solidFill = PURPLE
ws1.add_chart(line, "G" + str(trend_start_row))

for col_idx in range(2, 14):
    ws1.column_dimensions[get_column_letter(col_idx)].width = 13

# ── SHEET 2: ISSUE LOG ──────────────────────────────────────
ws2 = wb.create_sheet("Issue Log")
ws2.sheet_view.showGridLines = False
ws2.column_dimensions["A"].width = 3

ws2.merge_cells("B1:H1")
t = ws2["B1"]
t.value = "Data Quality — Issue Log"
t.font = Font(name="Arial", bold=True, size=14, color=WHITE)
t.fill = PatternFill("solid", fgColor=CORAL)
t.alignment = Alignment(horizontal="center", vertical="center")
ws2.row_dimensions[1].height = 32

issue_headers = ["Issue Type", "Column", "Count", "Action"]
for i, h in enumerate(issue_headers, start=2):
    header_cell(ws2, 2, i, h, bg=CORAL)

for r_idx, row in enumerate(issue_df.itertuples(), start=3):
    bg = LGRAY if r_idx % 2 == 0 else WHITE
    data_cell(ws2, r_idx, 2, row._1, bg=bg)
    data_cell(ws2, r_idx, 3, row.Column, bg=bg)
    data_cell(ws2, r_idx, 4, row.Count, bg=bg, align="center",
              bold=(row.Count > 50))
    data_cell(ws2, r_idx, 5, row.Action, bg=bg)

col_widths = [3, 28, 22, 10, 42]
for i, w in enumerate(col_widths):
    ws2.column_dimensions[get_column_letter(i+1)].width = w

# Pie chart — issues by type
pie = PieChart()
pie.title = "Issues by Category"
pie.style = 10
pie.width = 14
pie.height = 10
p_labels = Reference(ws2, min_col=2, min_row=3, max_row=2+len(issue_df))
p_vals   = Reference(ws2, min_col=4, min_row=2, max_row=2+len(issue_df))
pie.add_data(p_vals, titles_from_data=True)
pie.set_categories(p_labels)
ws2.add_chart(pie, "G3")

# ── SHEET 3: CLEAN DATA ──────────────────────────────────────
ws3 = wb.create_sheet("Clean Data")
ws3.sheet_view.showGridLines = False
ws3.column_dimensions["A"].width = 3

ws3.merge_cells("B1:K1")
t3 = ws3["B1"]
t3.value = "Clean Data Export"
t3.font = Font(name="Arial", bold=True, size=13, color=WHITE)
t3.fill = PatternFill("solid", fgColor=GRAY)
t3.alignment = Alignment(horizontal="center", vertical="center")
ws3.row_dimensions[1].height = 28

display_cols = ["customer_id","name","city","product","revenue","order_date","status","age"]
df_display = df[display_cols].copy()
df_display["order_date"] = df_display["order_date"].dt.strftime("%Y-%m-%d")

for c_idx, col_name in enumerate(display_cols, start=2):
    header_cell(ws3, 2, c_idx, col_name.replace("_", " ").title(), bg=GRAY)

for r_idx, row in enumerate(df_display.itertuples(index=False), start=3):
    bg = LGRAY if r_idx % 2 == 0 else WHITE
    for c_idx, val in enumerate(row, start=2):
        fmt = '#,##0.00' if display_cols[c_idx-2] == "revenue" else None
        data_cell(ws3, r_idx, c_idx, val, bg=bg, fmt=fmt,
                  align="right" if display_cols[c_idx-2] in ["revenue","age","customer_id"] else "left")

ws3.auto_filter.ref = f"B2:{get_column_letter(len(display_cols)+1)}2"
clean_widths = [3, 14, 18, 14, 13, 14, 14, 10, 10]
for i, w in enumerate(clean_widths):
    ws3.column_dimensions[get_column_letter(i+1)].width = w

# ── SHEET 4: CITY ANALYSIS ──────────────────────────────────
ws4 = wb.create_sheet("City Analysis")
ws4.sheet_view.showGridLines = False
ws4.column_dimensions["A"].width = 3

ws4.merge_cells("B1:E1")
t4 = ws4["B1"]
t4.value = "Revenue by City"
t4.font = Font(name="Arial", bold=True, size=13, color=WHITE)
t4.fill = PatternFill("solid", fgColor=PURPLE)
t4.alignment = Alignment(horizontal="center", vertical="center")
ws4.row_dimensions[1].height = 28

header_cell(ws4, 2, 2, "City", bg=PURPLE)
header_cell(ws4, 2, 3, "Total Revenue (₹)", bg=PURPLE)
header_cell(ws4, 2, 4, "% of Total", bg=PURPLE)

total_rev = city_revenue["Total Revenue"].sum()
for r_idx, row in enumerate(city_revenue.itertuples(), start=3):
    bg = LGRAY if r_idx % 2 == 0 else WHITE
    data_cell(ws4, r_idx, 2, row.City, bg=bg)
    data_cell(ws4, r_idx, 3, row._2, fmt='#,##0', bg=bg, align="right")
    pct = row._2 / total_rev if total_rev else 0
    data_cell(ws4, r_idx, 4, pct, fmt='0.0%', bg=bg, align="center")

city_end = 2 + len(city_revenue)
city_bar = BarChart()
city_bar.type = "bar"
city_bar.title = "Revenue by City"
city_bar.y_axis.title = "Revenue (₹)"
city_bar.style = 10
city_bar.width = 16
city_bar.height = 12
cb_cats = Reference(ws4, min_col=2, min_row=3, max_row=city_end)
cb_vals = Reference(ws4, min_col=3, min_row=2, max_row=city_end)
city_bar.add_data(cb_vals, titles_from_data=True)
city_bar.set_categories(cb_cats)
city_bar.series[0].graphicalProperties.solidFill = AMBER
ws4.add_chart(city_bar, "F3")

for col_idx, w in enumerate([3, 20, 20, 12], start=1):
    ws4.column_dimensions[get_column_letter(col_idx)].width = w

wb.save(OUTPUT_XLSX)
print(f"[REPORT]  Excel workbook saved → {OUTPUT_XLSX}")
print(f"\n{'='*50}")
print(f"  Pipeline complete")
print(f"  Raw rows   : {original_shape[0]}")
print(f"  Clean rows : {clean_shape[0]}")
print(f"  Issues fixed: {issue_df['Count'].sum()}")
print(f"  Outputs    : {OUTPUT_CSV}, {OUTPUT_XLSX}")
print(f"{'='*50}")

"""
Automated Sales Reporting Pipeline
====================================
Ingests raw sales data, validates and cleans it, computes
business KPIs, and outputs a formatted Excel report automatically.

Author: Favour Osborn Emmanson
"""

import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference
import os
from datetime import datetime
import logging

# ── Logging setup ─────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)s  %(message)s",
    datefmt="%H:%M:%S"
)
log = logging.getLogger(__name__)


# ══════════════════════════════════════════════════════════════
# 1. EXTRACT
# ══════════════════════════════════════════════════════════════

def load_data(filepath: str) -> pd.DataFrame:
    """Load raw CSV data and perform initial type casting."""
    log.info(f"Loading data from {filepath}")
    df = pd.read_csv(filepath, parse_dates=["date"])
    log.info(f"  {len(df)} rows loaded")
    return df


# ══════════════════════════════════════════════════════════════
# 2. VALIDATE & CLEAN
# ══════════════════════════════════════════════════════════════

def validate_and_clean(df: pd.DataFrame) -> pd.DataFrame:
    """
    Run data quality checks and clean the dataset.
    Logs a summary of issues found.
    """
    log.info("Running data quality checks...")
    issues = {}

    # Missing values
    nulls = df.isnull().sum()
    if nulls.any():
        issues["missing_values"] = nulls[nulls > 0].to_dict()
        df = df.dropna()

    # Duplicate rows
    dupes = df.duplicated().sum()
    if dupes:
        issues["duplicates_removed"] = int(dupes)
        df = df.drop_duplicates()

    # Negative or zero units / prices
    invalid_units = (df["units_sold"] <= 0).sum()
    invalid_price = (df["unit_price"] <= 0).sum()
    if invalid_units:
        issues["invalid_units_removed"] = int(invalid_units)
        df = df[df["units_sold"] > 0]
    if invalid_price:
        issues["invalid_price_removed"] = int(invalid_price)
        df = df[df["unit_price"] > 0]

    if issues:
        log.warning(f"  Data quality issues found and resolved: {issues}")
    else:
        log.info("  No data quality issues found")

    # Derived columns
    df["gross_revenue"]  = df["units_sold"] * df["unit_price"]
    df["return_value"]   = df["returns"]    * df["unit_price"]
    df["net_revenue"]    = df["gross_revenue"] - df["return_value"]
    df["return_rate"]    = df["returns"] / df["units_sold"]
    df["month"]          = df["date"].dt.to_period("M").astype(str)
    df["week"]           = df["date"].dt.isocalendar().week.astype(int)

    log.info(f"  Clean dataset: {len(df)} rows remaining")
    return df


# ══════════════════════════════════════════════════════════════
# 3. TRANSFORM — compute KPI summary tables
# ══════════════════════════════════════════════════════════════

def build_kpi_tables(df: pd.DataFrame) -> dict:
    """Build all summary / KPI tables needed for the report."""
    log.info("Building KPI tables...")

    # ── Executive summary ──────────────────────────────────────
    executive = pd.DataFrame([{
        "Total Gross Revenue (£)":  round(df["gross_revenue"].sum(), 2),
        "Total Net Revenue (£)":    round(df["net_revenue"].sum(), 2),
        "Total Units Sold":         int(df["units_sold"].sum()),
        "Total Returns":            int(df["returns"].sum()),
        "Overall Return Rate (%)":  round(df["return_rate"].mean() * 100, 2),
        "Avg Order Value (£)":      round(df["net_revenue"].mean(), 2),
        "Active Sales Reps":        df["sales_rep"].nunique(),
        "Regions Covered":          df["region"].nunique(),
    }]).T.rename(columns={0: "Value"})

    # ── Revenue by region ─────────────────────────────────────
    by_region = (
        df.groupby("region")
        .agg(
            Gross_Revenue=("gross_revenue", "sum"),
            Net_Revenue=("net_revenue", "sum"),
            Units_Sold=("units_sold", "sum"),
            Transactions=("date", "count"),
            Avg_Return_Rate=("return_rate", "mean"),
        )
        .round(2)
        .sort_values("Net_Revenue", ascending=False)
        .reset_index()
    )
    by_region["Avg_Return_Rate"] = (by_region["Avg_Return_Rate"] * 100).round(2)
    by_region.rename(columns={"Avg_Return_Rate": "Return_Rate_%"}, inplace=True)

    # ── Revenue by product ────────────────────────────────────
    by_product = (
        df.groupby("product")
        .agg(
            Gross_Revenue=("gross_revenue", "sum"),
            Net_Revenue=("net_revenue", "sum"),
            Units_Sold=("units_sold", "sum"),
            Avg_Unit_Price=("unit_price", "mean"),
            Return_Rate=("return_rate", "mean"),
        )
        .round(2)
        .sort_values("Net_Revenue", ascending=False)
        .reset_index()
    )
    by_product["Return_Rate_%"] = (by_product["Return_Rate"] * 100).round(2)
    by_product.drop(columns="Return_Rate", inplace=True)

    # ── Sales rep leaderboard ─────────────────────────────────
    by_rep = (
        df.groupby("sales_rep")
        .agg(
            Net_Revenue=("net_revenue", "sum"),
            Units_Sold=("units_sold", "sum"),
            Transactions=("date", "count"),
            Avg_Deal_Size=("net_revenue", "mean"),
            Return_Rate=("return_rate", "mean"),
        )
        .round(2)
        .sort_values("Net_Revenue", ascending=False)
        .reset_index()
    )
    by_rep["Return_Rate_%"] = (by_rep["Return_Rate"] * 100).round(2)
    by_rep.drop(columns="Return_Rate", inplace=True)
    by_rep.insert(0, "Rank", range(1, len(by_rep) + 1))

    # ── Monthly trend ─────────────────────────────────────────
    monthly = (
        df.groupby("month")
        .agg(
            Gross_Revenue=("gross_revenue", "sum"),
            Net_Revenue=("net_revenue", "sum"),
            Units_Sold=("units_sold", "sum"),
            Transactions=("date", "count"),
        )
        .round(2)
        .reset_index()
    )
    monthly["MoM_Growth_%"] = (
        monthly["Net_Revenue"].pct_change() * 100
    ).round(2)

    # ── Channel breakdown ─────────────────────────────────────
    by_channel = (
        df.groupby("channel")
        .agg(
            Net_Revenue=("net_revenue", "sum"),
            Units_Sold=("units_sold", "sum"),
            Transactions=("date", "count"),
        )
        .round(2)
        .sort_values("Net_Revenue", ascending=False)
        .reset_index()
    )

    log.info("  KPI tables ready")
    return {
        "executive":   executive,
        "by_region":   by_region,
        "by_product":  by_product,
        "by_rep":      by_rep,
        "monthly":     monthly,
        "by_channel":  by_channel,
    }


# ══════════════════════════════════════════════════════════════
# 4. LOAD — write formatted Excel report
# ══════════════════════════════════════════════════════════════

# ── Style constants ───────────────────────────────────────────
DARK_BLUE  = "1F3864"
MID_BLUE   = "2E5EA8"
LIGHT_BLUE = "D6E4F7"
GREEN      = "1E8449"
LIGHT_GREEN= "D5F5E3"
GREY       = "F2F2F2"
WHITE      = "FFFFFF"

def _hfill(hex_col: str) -> PatternFill:
    return PatternFill("solid", fgColor=hex_col)

def _font(bold=False, color=WHITE, size=11) -> Font:
    return Font(bold=bold, color=color, size=size, name="Calibri")

def _border() -> Border:
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)

def _center() -> Alignment:
    return Alignment(horizontal="center", vertical="center", wrap_text=True)

def _style_header_row(ws, row: int, n_cols: int, fill_hex: str = DARK_BLUE):
    for c in range(1, n_cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill   = _hfill(fill_hex)
        cell.font   = _font(bold=True, color=WHITE)
        cell.alignment = _center()
        cell.border = _border()

def _style_data_rows(ws, start_row: int, end_row: int, n_cols: int):
    for r in range(start_row, end_row + 1):
        fill = GREY if r % 2 == 0 else WHITE
        for c in range(1, n_cols + 1):
            cell = ws.cell(row=r, column=c)
            cell.fill      = _hfill(fill)
            cell.font      = Font(size=10, name="Calibri", color="000000")
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border    = _border()

def _auto_width(ws, min_w=10, max_w=30):
    for col in ws.columns:
        width = max(
            len(str(cell.value)) if cell.value else 0
            for cell in col
        )
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(
            max(width + 3, min_w), max_w
        )

def _write_table(ws, df: pd.DataFrame, start_row: int, title: str,
                 header_color: str = DARK_BLUE) -> int:
    """Write a dataframe as a formatted table; return next free row."""
    # Title row
    ws.cell(row=start_row, column=1, value=title)
    ws.cell(row=start_row, column=1).font = Font(
        bold=True, size=12, color=MID_BLUE, name="Calibri"
    )
    ws.merge_cells(
        start_row=start_row, start_column=1,
        end_row=start_row, end_column=len(df.columns)
    )
    start_row += 1

    # Header
    for c, col in enumerate(df.columns, 1):
        ws.cell(row=start_row, column=c, value=col)
    _style_header_row(ws, start_row, len(df.columns), header_color)
    start_row += 1

    # Data
    data_start = start_row
    for _, row_data in df.iterrows():
        for c, val in enumerate(row_data, 1):
            ws.cell(row=start_row, column=c, value=val)
        start_row += 1
    _style_data_rows(ws, data_start, start_row - 1, len(df.columns))

    return start_row + 2  # gap between tables


def write_excel_report(tables: dict, output_path: str):
    """Build and save the formatted Excel workbook."""
    log.info(f"Writing Excel report to {output_path}...")
    wb = Workbook()

    # ── Sheet 1: Executive Summary ────────────────────────────
    ws1 = wb.active
    ws1.title = "Executive Summary"
    ws1.sheet_view.showGridLines = False
    ws1.row_dimensions[1].height = 40

    # Banner
    ws1.merge_cells("A1:C1")
    banner = ws1["A1"]
    banner.value     = "📊  Sales Performance Report — Automated Pipeline"
    banner.fill      = _hfill(DARK_BLUE)
    banner.font      = Font(bold=True, size=14, color=WHITE, name="Calibri")
    banner.alignment = _center()

    ws1.merge_cells("A2:C2")
    sub = ws1["A2"]
    sub.value     = f"Generated: {datetime.now().strftime('%d %b %Y, %H:%M')}"
    sub.fill      = _hfill(MID_BLUE)
    sub.font      = Font(size=10, color=WHITE, name="Calibri")
    sub.alignment = _center()

    exec_df = tables["executive"].reset_index()
    exec_df.columns = ["KPI", "Value"]

    row = 4
    ws1.cell(row=row, column=1, value="KPI").font = _font(bold=True, color=WHITE)
    ws1.cell(row=row, column=1).fill = _hfill(DARK_BLUE)
    ws1.cell(row=row, column=2, value="Value").font = _font(bold=True, color=WHITE)
    ws1.cell(row=row, column=2).fill = _hfill(DARK_BLUE)
    for cell in [ws1.cell(row=row, column=1), ws1.cell(row=row, column=2)]:
        cell.alignment = _center()
        cell.border    = _border()

    for i, (_, kpi_row) in enumerate(exec_df.iterrows(), 1):
        r = row + i
        fill = LIGHT_BLUE if i % 2 == 0 else WHITE
        kpi_cell = ws1.cell(row=r, column=1, value=kpi_row["KPI"])
        val_cell = ws1.cell(row=r, column=2, value=kpi_row["Value"])
        for cell in [kpi_cell, val_cell]:
            cell.fill      = _hfill(fill)
            cell.font      = Font(size=11, name="Calibri", color="000000")
            cell.alignment = _center()
            cell.border    = _border()

    ws1.column_dimensions["A"].width = 32
    ws1.column_dimensions["B"].width = 22

    # ── Sheet 2: Regional Analysis ────────────────────────────
    ws2 = wb.create_sheet("Regional Analysis")
    ws2.sheet_view.showGridLines = False
    _write_table(ws2, tables["by_region"], 1, "Revenue by Region")

    # Bar chart — net revenue by region
    chart = BarChart()
    chart.type    = "col"
    chart.title   = "Net Revenue by Region"
    chart.y_axis.title = "Net Revenue (£)"
    chart.x_axis.title = "Region"
    chart.style   = 10
    chart.width   = 18
    chart.height  = 12

    n = len(tables["by_region"])
    data_ref  = Reference(ws2, min_col=3, min_row=2, max_row=2 + n)
    cats_ref  = Reference(ws2, min_col=1, min_row=3, max_row=2 + n)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    ws2.add_chart(chart, "H2")
    _auto_width(ws2)

    # ── Sheet 3: Product Performance ─────────────────────────
    ws3 = wb.create_sheet("Product Performance")
    ws3.sheet_view.showGridLines = False
    _write_table(ws3, tables["by_product"], 1, "Revenue by Product",
                 header_color=MID_BLUE)
    _auto_width(ws3)

    # ── Sheet 4: Sales Rep Leaderboard ────────────────────────
    ws4 = wb.create_sheet("Rep Leaderboard")
    ws4.sheet_view.showGridLines = False
    _write_table(ws4, tables["by_rep"], 1, "Sales Rep Performance Leaderboard",
                 header_color=GREEN)

    # Highlight top performer
    top_row = 4
    for c in range(1, len(tables["by_rep"].columns) + 1):
        cell = ws4.cell(row=top_row, column=c)
        cell.fill = _hfill(LIGHT_GREEN)
        cell.font = Font(bold=True, size=10, name="Calibri", color="000000")
    _auto_width(ws4)

    # ── Sheet 5: Monthly Trend ────────────────────────────────
    ws5 = wb.create_sheet("Monthly Trend")
    ws5.sheet_view.showGridLines = False
    _write_table(ws5, tables["monthly"], 1, "Monthly Revenue Trend",
                 header_color=MID_BLUE)
    _auto_width(ws5)

    # ── Sheet 6: Channel Breakdown ────────────────────────────
    ws6 = wb.create_sheet("Channel Breakdown")
    ws6.sheet_view.showGridLines = False
    _write_table(ws6, tables["by_channel"], 1, "Revenue by Sales Channel",
                 header_color=DARK_BLUE)
    _auto_width(ws6)

    wb.save(output_path)
    log.info(f"  Report saved: {output_path}")


# ══════════════════════════════════════════════════════════════
# 5. MAIN — orchestrate the pipeline
# ══════════════════════════════════════════════════════════════

def run_pipeline():
    log.info("═" * 50)
    log.info("  AUTOMATED REPORTING PIPELINE — START")
    log.info("═" * 50)

    # Paths
    base_dir    = os.path.dirname(os.path.abspath(__file__))
    data_path   = os.path.join(base_dir, "data", "sample_data.csv")
    reports_dir = os.path.join(base_dir, "reports")
    os.makedirs(reports_dir, exist_ok=True)

    timestamp   = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_path = os.path.join(reports_dir, f"sales_report_{timestamp}.xlsx")

    # Pipeline steps
    raw_df      = load_data(data_path)
    clean_df    = validate_and_clean(raw_df)
    tables      = build_kpi_tables(clean_df)
    write_excel_report(tables, output_path)

    log.info("═" * 50)
    log.info("  PIPELINE COMPLETE")
    log.info(f"  Output → {output_path}")
    log.info("═" * 50)


if __name__ == "__main__":
    run_pipeline()
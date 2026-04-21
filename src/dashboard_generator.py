"""
Excel Dashboard Automation
Generates an auto-updating Excel dashboard with charts and KPIs.
"""

import pandas as pd
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, GradientFill
)
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule
import os
from datetime import datetime


# ─── Color Palette ────────────────────────────────────────────────────────────
COLORS = {
    "dark_blue":   "1F3864",
    "mid_blue":    "2E75B6",
    "light_blue":  "BDD7EE",
    "accent":      "F4B942",
    "green":       "70AD47",
    "red":         "FF0000",
    "light_gray":  "F2F2F2",
    "white":       "FFFFFF",
    "dark_text":   "1A1A2E",
    "header_text": "FFFFFF",
}

thin_border = Border(
    left=Side(style="thin", color="CCCCCC"),
    right=Side(style="thin", color="CCCCCC"),
    top=Side(style="thin", color="CCCCCC"),
    bottom=Side(style="thin", color="CCCCCC"),
)


# ─── Helpers ──────────────────────────────────────────────────────────────────
def style_cell(cell, bold=False, size=11, color=None, bg=None,
               align="left", valign="center", border=False, wrap=False,
               number_format=None):
    cell.font = Font(name="Arial", bold=bold, size=size,
                     color=color or COLORS["dark_text"])
    if bg:
        cell.fill = PatternFill("solid", start_color=bg)
    cell.alignment = Alignment(horizontal=align, vertical=valign, wrap_text=wrap)
    if border:
        cell.border = thin_border
    if number_format:
        cell.number_format = number_format


def set_col_widths(ws, widths: dict):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def merge_and_style(ws, cell_range, value, bold=True, size=12,
                    color=None, bg=None, align="center"):
    ws.merge_cells(cell_range)
    cell = ws[cell_range.split(":")[0]]
    cell.value = value
    style_cell(cell, bold=bold, size=size, color=color or COLORS["header_text"],
               bg=bg or COLORS["dark_blue"], align=align, valign="center")


# ─── Sheet 1: Raw Data ────────────────────────────────────────────────────────
def build_data_sheet(wb, df):
    ws = wb.create_sheet("Sales Data")
    ws.sheet_view.showGridLines = False

    headers = list(df.columns)
    header_row = 2
    data_start = header_row + 1

    # Title
    merge_and_style(ws, f"A1:{get_column_letter(len(headers))}1",
                    "📊 Sales Raw Data", size=14)

    # Headers
    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=header_row, column=c_idx, value=h)
        style_cell(cell, bold=True, bg=COLORS["mid_blue"],
                   color=COLORS["white"], align="center", border=True)

    # Data rows
    for r_idx, row in df.iterrows():
        excel_row = data_start + r_idx
        for c_idx, val in enumerate(row, 1):
            cell = ws.cell(row=excel_row, column=c_idx, value=val)
            bg = COLORS["light_gray"] if r_idx % 2 == 0 else COLORS["white"]
            fmt = None
            if headers[c_idx - 1] in ("Sales", "Cost"):
                fmt = '$#,##0'
            style_cell(cell, bg=bg, border=True, align="center",
                       number_format=fmt)

    # Auto-filter
    ws.auto_filter.ref = (
        f"A{header_row}:{get_column_letter(len(headers))}{data_start + len(df) - 1}"
    )

    set_col_widths(ws, {"A": 14, "B": 10, "C": 10,
                        "D": 12, "E": 10, "F": 12})
    ws.freeze_panes = f"A{data_start}"
    return ws


# ─── Sheet 2: Pivot Summary ───────────────────────────────────────────────────
def build_pivot_sheet(wb, df):
    ws = wb.create_sheet("Pivot Summary")
    ws.sheet_view.showGridLines = False

    # Monthly sales pivot
    df["Date"] = pd.to_datetime(df["Date"])
    df["Month"] = df["Date"].dt.strftime("%b %Y")
    monthly = df.groupby("Month")["Sales"].sum().reset_index()
    monthly.columns = ["Month", "Total Sales"]

    # Regional pivot
    regional = df.groupby("Region")["Sales"].sum().reset_index()
    regional.columns = ["Region", "Total Sales"]

    # Product pivot
    product = df.groupby("Product")["Sales"].sum().reset_index()
    product.columns = ["Product", "Total Sales"]

    row = 1

    def write_pivot_table(title, data, start_row, start_col=1):
        merge_and_style(ws,
                        f"{get_column_letter(start_col)}{start_row}:"
                        f"{get_column_letter(start_col+1)}{start_row}",
                        title, size=12, bg=COLORS["mid_blue"])
        r = start_row + 1
        for col_idx, col_name in enumerate(data.columns, start_col):
            cell = ws.cell(row=r, column=col_idx, value=col_name)
            style_cell(cell, bold=True, bg=COLORS["light_blue"],
                       color=COLORS["dark_text"], align="center", border=True)
        r += 1
        for _, data_row in data.iterrows():
            for col_idx, val in enumerate(data_row, start_col):
                cell = ws.cell(row=r, column=col_idx, value=val)
                fmt = '$#,##0' if col_idx > start_col else None
                style_cell(cell, border=True, align="center", number_format=fmt)
            r += 1
        return r + 1

    next_row = write_pivot_table("📅 Monthly Sales", monthly, row, 1)
    write_pivot_table("🌍 Regional Sales", regional, row, 4)
    write_pivot_table("📦 Product Sales", product, row, 7)

    set_col_widths(ws, {
        "A": 14, "B": 14, "C": 4,
        "D": 12, "E": 14, "F": 4,
        "G": 12, "H": 14
    })
    return ws, monthly, regional, product


# ─── Sheet 3: KPI Summary ─────────────────────────────────────────────────────
def build_kpi_sheet(wb, df):
    ws = wb.create_sheet("KPI Summary")
    ws.sheet_view.showGridLines = False

    total_sales = df["Sales"].sum()
    total_units = df["Units"].sum()
    total_cost  = df["Cost"].sum()
    total_profit = total_sales - total_cost
    profit_margin = total_profit / total_sales if total_sales else 0
    avg_order = total_sales / len(df)
    best_region = df.groupby("Region")["Sales"].sum().idxmax()
    best_product = df.groupby("Product")["Sales"].sum().idxmax()

    merge_and_style(ws, "A1:H1",
                    "🏆 Key Performance Indicators", size=16)
    ws.row_dimensions[1].height = 36
    ws.row_dimensions[2].height = 8  # spacer

    kpis = [
        ("💰 Total Revenue",  total_sales,    '$#,##0',  COLORS["mid_blue"]),
        ("📦 Total Units",    total_units,    '#,##0',   COLORS["green"]),
        ("💸 Total Cost",     total_cost,     '$#,##0',  COLORS["dark_blue"]),
        ("📈 Gross Profit",   total_profit,   '$#,##0',  COLORS["mid_blue"]),
        ("📊 Profit Margin",  profit_margin,  '0.0%',    COLORS["green"]),
        ("🛒 Avg Order Value", avg_order,     '$#,##0',  COLORS["dark_blue"]),
        ("🏅 Best Region",    best_region,    '@',       COLORS["mid_blue"]),
        ("🥇 Best Product",   best_product,   '@',       COLORS["green"]),
    ]

    col = 1
    for label, value, fmt, color in kpis:
        label_cell = ws.cell(row=3, column=col, value=label)
        style_cell(label_cell, bold=True, size=10,
                   color=COLORS["white"], bg=color,
                   align="center", wrap=True)
        ws.row_dimensions[3].height = 30

        value_cell = ws.cell(row=4, column=col, value=value)
        style_cell(value_cell, bold=True, size=14,
                   bg=COLORS["light_gray"], align="center",
                   number_format=fmt, border=True)
        ws.row_dimensions[4].height = 36
        ws.column_dimensions[get_column_letter(col)].width = 16
        col += 1

    # Monthly trend table for sparkline reference
    df["Date"] = pd.to_datetime(df["Date"])
    monthly = df.groupby(df["Date"].dt.strftime("%b %Y"))["Sales"].sum()

    ws.cell(row=6, column=1, value="Monthly Trend").font = Font(bold=True, size=11)
    for i, (month, val) in enumerate(monthly.items()):
        ws.cell(row=7, column=i+1, value=month)
        ws.cell(row=8, column=i+1, value=val).number_format = '$#,##0'

    return ws


# ─── Sheet 4: Dashboard ───────────────────────────────────────────────────────
def build_dashboard_sheet(wb, df, monthly, regional, product):
    ws = wb.create_sheet("📊 Dashboard")
    wb.active = ws
    ws.sheet_view.showGridLines = False

    # Title banner
    ws.row_dimensions[1].height = 50
    merge_and_style(ws, "A1:P1",
                    "📊  SALES PERFORMANCE DASHBOARD",
                    size=20, bg=COLORS["dark_blue"])

    # Subtitle with date
    ws.row_dimensions[2].height = 22
    merge_and_style(ws, "A2:P2",
                    f"Auto-Generated Report  •  {datetime.now().strftime('%B %d, %Y')}",
                    size=10, bg=COLORS["mid_blue"], bold=False)

    # ── Chart 1: Monthly Sales Bar ──
    monthly_ws = wb["Pivot Summary"]

    monthly_rows = len(monthly) + 2          # header row + data rows
    bar = BarChart()
    bar.type = "col"
    bar.title = "Monthly Sales Revenue"
    bar.y_axis.title = "Sales ($)"
    bar.x_axis.title = "Month"
    bar.grouping = "clustered"
    bar.overlap = 0
    bar.style = 10
    bar.height = 12
    bar.width = 20

    data_ref = Reference(monthly_ws, min_col=2, min_row=2,
                         max_row=monthly_rows)
    cats_ref = Reference(monthly_ws, min_col=1, min_row=3,
                         max_row=monthly_rows)
    bar.add_data(data_ref, titles_from_data=True)
    bar.set_categories(cats_ref)
    bar.series[0].graphicalProperties.solidFill = COLORS["mid_blue"]

    ws.add_chart(bar, "A4")

    # ── Chart 2: Regional Pie ──
    reg_start = 2
    reg_end = reg_start + len(regional)

    pie = PieChart()
    pie.title = "Sales by Region"
    pie.style = 10
    pie.height = 12
    pie.width = 16

    pie_data = Reference(monthly_ws, min_col=5, min_row=reg_start,
                         max_row=reg_end)
    pie_cats = Reference(monthly_ws, min_col=4, min_row=reg_start + 1,
                         max_row=reg_end)
    pie.add_data(pie_data, titles_from_data=True)
    pie.set_categories(pie_cats)
    pie.dataLabels = openpyxl.chart.label.DataLabelList()
    pie.dataLabels.showPercent = True

    ws.add_chart(pie, "K4")

    # ── Chart 3: Product Bar (horizontal) ──
    prod_start = 2
    prod_end = prod_start + len(product)

    hbar = BarChart()
    hbar.type = "bar"
    hbar.title = "Sales by Product"
    hbar.style = 10
    hbar.height = 10
    hbar.width = 20

    hbar_data = Reference(monthly_ws, min_col=8, min_row=prod_start,
                          max_row=prod_end)
    hbar_cats = Reference(monthly_ws, min_col=7, min_row=prod_start + 1,
                          max_row=prod_end)
    hbar.add_data(hbar_data, titles_from_data=True)
    hbar.set_categories(hbar_cats)
    hbar.series[0].graphicalProperties.solidFill = COLORS["green"]

    ws.add_chart(hbar, "A24")

    # ── Chart 4: Monthly Trend Line ──
    line = LineChart()
    line.title = "Revenue Trend"
    line.style = 10
    line.height = 10
    line.width = 16
    line.y_axis.title = "Sales ($)"
    line.x_axis.title = "Month"

    line_data = Reference(monthly_ws, min_col=2, min_row=2,
                          max_row=monthly_rows)
    line_cats = Reference(monthly_ws, min_col=1, min_row=3,
                          max_row=monthly_rows)
    line.add_data(line_data, titles_from_data=True)
    line.set_categories(line_cats)
    line.series[0].graphicalProperties.line.solidFill = COLORS["accent"]
    line.series[0].graphicalProperties.line.width = 25000
    line.series[0].smooth = True

    ws.add_chart(line, "K24")

    # Column widths for dashboard
    for col_letter in "ABCDEFGHIJKLMNOP":
        ws.column_dimensions[col_letter].width = 9

    return ws


# ─── Main Builder ─────────────────────────────────────────────────────────────
def generate_dashboard(input_csv: str, output_xlsx: str):
    print(f"[1/6] Loading data from {input_csv}...")
    df = pd.read_csv(input_csv)

    print("[2/6] Creating workbook...")
    wb = Workbook()
    wb.remove(wb.active)   # remove default sheet

    print("[3/6] Building Sales Data sheet...")
    build_data_sheet(wb, df.copy())

    print("[4/6] Building Pivot Summary sheet...")
    _, monthly, regional, product = build_pivot_sheet(wb, df.copy())

    print("[5/6] Building KPI Summary sheet...")
    build_kpi_sheet(wb, df.copy())

    print("[6/6] Building Dashboard sheet with charts...")
    build_dashboard_sheet(wb, df.copy(), monthly, regional, product)

    # Set dashboard as first/active sheet
    wb.active = wb["📊 Dashboard"]
    wb._sheets.insert(0, wb._sheets.pop(wb._sheets.index(wb["📊 Dashboard"])))

    os.makedirs(os.path.dirname(output_xlsx), exist_ok=True)
    wb.save(output_xlsx)
    print(f"\n✅ Dashboard saved → {output_xlsx}")
    return output_xlsx


if __name__ == "__main__":
    generate_dashboard(
        input_csv="data/sales_data.csv",
        output_xlsx="output/sales_dashboard.xlsx"
    )

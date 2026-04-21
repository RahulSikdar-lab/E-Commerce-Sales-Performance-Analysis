"""
Data Interpretation Dashboard - E-Commerce Sales Performance Analysis
Creates a professional Excel dashboard with multiple charts, KPIs, and formatted data.
"""

import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.chart import (
    BarChart, LineChart, PieChart, Reference, BarChart3D
)
from openpyxl.chart.series import DataPoint
from openpyxl.chart.label import DataLabelList
from openpyxl.utils import get_column_letter
from openpyxl.chart.layout import Layout, ManualLayout
import random
import os

random.seed(42)

wb = openpyxl.Workbook()

# ============================================================
# COLOR PALETTE
# ============================================================
DARK_BG = "1B1F3B"
ACCENT_BLUE = "4A90D9"
ACCENT_GREEN = "27AE60"
ACCENT_ORANGE = "F39C12"
ACCENT_RED = "E74C3C"
ACCENT_PURPLE = "8E44AD"
ACCENT_TEAL = "1ABC9C"
HEADER_BG = "2C3E50"
LIGHT_GRAY = "ECF0F1"
WHITE = "FFFFFF"
KPI_BG_1 = "3498DB"
KPI_BG_2 = "2ECC71"
KPI_BG_3 = "E67E22"
KPI_BG_4 = "9B59B6"

# Common styles
header_font = Font(name="Calibri", bold=True, color=WHITE, size=11)
header_fill = PatternFill(start_color=HEADER_BG, end_color=HEADER_BG, fill_type="solid")
header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
thin_border = Border(
    left=Side(style="thin", color="BDC3C7"),
    right=Side(style="thin", color="BDC3C7"),
    top=Side(style="thin", color="BDC3C7"),
    bottom=Side(style="thin", color="BDC3C7"),
)
data_font = Font(name="Calibri", size=10)
data_alignment = Alignment(horizontal="center", vertical="center")

# ============================================================
# SHEET 1: RAW DATA - Monthly Sales Data
# ============================================================
ws_data = wb.active
ws_data.title = "Monthly Sales Data"
ws_data.sheet_properties.tabColor = ACCENT_BLUE

months = [
    "Jan 2025", "Feb 2025", "Mar 2025", "Apr 2025", "May 2025", "Jun 2025",
    "Jul 2025", "Aug 2025", "Sep 2025", "Oct 2025", "Nov 2025", "Dec 2025"
]
categories = ["Electronics", "Fashion", "Home & Kitchen", "Books", "Sports & Fitness"]

# Headers
headers_monthly = ["Month", "Total Revenue (₹)", "Orders", "Avg Order Value (₹)",
                    "New Customers", "Returning Customers", "Returns (%)", "Profit Margin (%)"]
for col, header in enumerate(headers_monthly, 1):
    cell = ws_data.cell(row=1, column=col, value=header)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = header_alignment
    cell.border = thin_border

# Data
revenue_base = [4500000, 4200000, 5100000, 4800000, 5500000, 6200000,
                5800000, 6500000, 7100000, 8200000, 9500000, 11000000]
orders_base = [12500, 11800, 14200, 13500, 15200, 17000,
               16000, 18000, 19500, 22500, 26000, 30000]

for i, month in enumerate(months):
    row = i + 2
    revenue = revenue_base[i] + random.randint(-200000, 200000)
    orders = orders_base[i] + random.randint(-500, 500)
    aov = round(revenue / orders, 2)
    new_cust = int(orders * random.uniform(0.35, 0.50))
    ret_cust = orders - new_cust
    returns = round(random.uniform(3.5, 8.2), 1)
    margin = round(random.uniform(15.5, 28.5), 1)

    data_row = [month, revenue, orders, aov, new_cust, ret_cust, returns, margin]
    for col, val in enumerate(data_row, 1):
        cell = ws_data.cell(row=row, column=col, value=val)
        cell.font = data_font
        cell.alignment = data_alignment
        cell.border = thin_border
        if col == 2:
            cell.number_format = '₹#,##0'
        elif col == 4:
            cell.number_format = '₹#,##0.00'
        elif col in (7, 8):
            cell.number_format = '0.0"%"'

    # Alternate row coloring
    if i % 2 == 0:
        for col in range(1, len(headers_monthly) + 1):
            ws_data.cell(row=row, column=col).fill = PatternFill(
                start_color=LIGHT_GRAY, end_color=LIGHT_GRAY, fill_type="solid"
            )

# Auto-fit columns
for col in range(1, len(headers_monthly) + 1):
    ws_data.column_dimensions[get_column_letter(col)].width = 18

# ============================================================
# SHEET 2: Category-wise Data
# ============================================================
ws_cat = wb.create_sheet("Category Analysis")
ws_cat.sheet_properties.tabColor = ACCENT_GREEN

cat_headers = ["Category", "Revenue (₹)", "Units Sold", "Avg Price (₹)",
               "Market Share (%)", "Growth Rate (%)", "Customer Rating"]
for col, header in enumerate(cat_headers, 1):
    cell = ws_cat.cell(row=1, column=col, value=header)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = header_alignment
    cell.border = thin_border

cat_data = [
    ["Electronics", 28500000, 45000, 633, 35.2, 22.5, 4.3],
    ["Fashion", 19200000, 68000, 282, 23.7, 18.3, 4.1],
    ["Home & Kitchen", 15800000, 32000, 494, 19.5, 15.7, 4.5],
    ["Books", 8500000, 95000, 89, 10.5, 8.2, 4.7],
    ["Sports & Fitness", 9000000, 28000, 321, 11.1, 25.8, 4.2],
]

for i, row_data in enumerate(cat_data):
    row = i + 2
    for col, val in enumerate(row_data, 1):
        cell = ws_cat.cell(row=row, column=col, value=val)
        cell.font = data_font
        cell.alignment = data_alignment
        cell.border = thin_border
        if col == 2:
            cell.number_format = '₹#,##0'
        elif col == 4:
            cell.number_format = '₹#,##0'
        elif col in (5, 6):
            cell.number_format = '0.0"%"'
    if i % 2 == 0:
        for col in range(1, len(cat_headers) + 1):
            ws_cat.cell(row=row, column=col).fill = PatternFill(
                start_color=LIGHT_GRAY, end_color=LIGHT_GRAY, fill_type="solid"
            )

for col in range(1, len(cat_headers) + 1):
    ws_cat.column_dimensions[get_column_letter(col)].width = 18

# ============================================================
# SHEET 3: Regional Data
# ============================================================
ws_region = wb.create_sheet("Regional Analysis")
ws_region.sheet_properties.tabColor = ACCENT_ORANGE

region_headers = ["Region", "Revenue (₹)", "Orders", "Avg Order Value (₹)",
                  "Contribution (%)", "YoY Growth (%)"]
for col, header in enumerate(region_headers, 1):
    cell = ws_region.cell(row=1, column=col, value=header)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = header_alignment
    cell.border = thin_border

region_data = [
    ["North India", 22000000, 58000, 379, 27.2, 19.5],
    ["South India", 24500000, 62000, 395, 30.2, 23.1],
    ["West India", 18500000, 48000, 385, 22.8, 17.8],
    ["East India", 10000000, 28000, 357, 12.3, 14.2],
    ["Central India", 6000000, 18000, 333, 7.5, 11.5],
]

for i, row_data in enumerate(region_data):
    row = i + 2
    for col, val in enumerate(row_data, 1):
        cell = ws_region.cell(row=row, column=col, value=val)
        cell.font = data_font
        cell.alignment = data_alignment
        cell.border = thin_border
        if col in (2, 4):
            cell.number_format = '₹#,##0'
        elif col in (5, 6):
            cell.number_format = '0.0"%"'
    if i % 2 == 0:
        for col in range(1, len(region_headers) + 1):
            ws_region.cell(row=row, column=col).fill = PatternFill(
                start_color=LIGHT_GRAY, end_color=LIGHT_GRAY, fill_type="solid"
            )

for col in range(1, len(region_headers) + 1):
    ws_region.column_dimensions[get_column_letter(col)].width = 20

# ============================================================
# SHEET 4: Customer Segmentation
# ============================================================
ws_cust = wb.create_sheet("Customer Segmentation")
ws_cust.sheet_properties.tabColor = ACCENT_PURPLE

cust_headers = ["Segment", "Customers", "Revenue (₹)", "Avg Spend (₹)",
                "Retention Rate (%)", "Satisfaction Score", "Lifetime Value (₹)"]
for col, header in enumerate(cust_headers, 1):
    cell = ws_cust.cell(row=1, column=col, value=header)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = header_alignment
    cell.border = thin_border

cust_data = [
    ["Premium (Top 10%)", 21400, 32400000, 15140, 92.5, 4.8, 75000],
    ["Regular (Middle 50%)", 107000, 35100000, 3280, 68.3, 4.2, 18500],
    ["Occasional (Next 25%)", 53500, 9800000, 1832, 42.1, 3.9, 8200],
    ["New Customers", 28500, 3200000, 1123, 25.8, 4.0, 5500],
    ["Dormant (Inactive 6m+)", 3600, 500000, 139, 5.2, 3.1, 1200],
]

for i, row_data in enumerate(cust_data):
    row = i + 2
    for col, val in enumerate(row_data, 1):
        cell = ws_cust.cell(row=row, column=col, value=val)
        cell.font = data_font
        cell.alignment = data_alignment
        cell.border = thin_border
        if col in (3, 4, 7):
            cell.number_format = '₹#,##0'
        elif col == 5:
            cell.number_format = '0.0"%"'
        elif col == 2:
            cell.number_format = '#,##0'
    if i % 2 == 0:
        for col in range(1, len(cust_headers) + 1):
            ws_cust.cell(row=row, column=col).fill = PatternFill(
                start_color=LIGHT_GRAY, end_color=LIGHT_GRAY, fill_type="solid"
            )

for col in range(1, len(cust_headers) + 1):
    ws_cust.column_dimensions[get_column_letter(col)].width = 20

# ============================================================
# SHEET 5: Quarterly Comparison
# ============================================================
ws_qtr = wb.create_sheet("Quarterly Comparison")
ws_qtr.sheet_properties.tabColor = ACCENT_TEAL

qtr_headers = ["Quarter", "Revenue (₹)", "Orders", "Profit (₹)", "Profit Margin (%)",
               "Customer Acquisition Cost (₹)", "Revenue per Customer (₹)"]
for col, header in enumerate(qtr_headers, 1):
    cell = ws_qtr.cell(row=1, column=col, value=header)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = header_alignment
    cell.border = thin_border

qtr_data = [
    ["Q1 2024", 11200000, 32000, 2240000, 20.0, 285, 350],
    ["Q2 2024", 13800000, 38500, 3036000, 22.0, 260, 358],
    ["Q3 2024", 16200000, 44000, 3888000, 24.0, 240, 368],
    ["Q4 2024", 21500000, 58000, 5590000, 26.0, 220, 371],
    ["Q1 2025", 13800000, 38500, 2898000, 21.0, 275, 358],
    ["Q2 2025", 16500000, 45700, 3795000, 23.0, 248, 361],
    ["Q3 2025", 19400000, 53500, 4850000, 25.0, 228, 363],
    ["Q4 2025", 28700000, 78500, 8036000, 28.0, 195, 366],
]

for i, row_data in enumerate(qtr_data):
    row = i + 2
    for col, val in enumerate(row_data, 1):
        cell = ws_qtr.cell(row=row, column=col, value=val)
        cell.font = data_font
        cell.alignment = data_alignment
        cell.border = thin_border
        if col in (2, 4, 6, 7):
            cell.number_format = '₹#,##0'
        elif col == 5:
            cell.number_format = '0.0"%"'
        elif col == 3:
            cell.number_format = '#,##0'
    if i % 2 == 0:
        for col in range(1, len(qtr_headers) + 1):
            ws_qtr.cell(row=row, column=col).fill = PatternFill(
                start_color=LIGHT_GRAY, end_color=LIGHT_GRAY, fill_type="solid"
            )

for col in range(1, len(qtr_headers) + 1):
    ws_qtr.column_dimensions[get_column_letter(col)].width = 22

# ============================================================
# SHEET 6: DASHBOARD
# ============================================================
ws_dash = wb.create_sheet("DASHBOARD")
ws_dash.sheet_properties.tabColor = "E74C3C"

# Set column widths for dashboard layout
for col in range(1, 30):
    ws_dash.column_dimensions[get_column_letter(col)].width = 5

# Set specific wider columns
ws_dash.column_dimensions['A'].width = 2
ws_dash.column_dimensions['B'].width = 4

# ---- TITLE SECTION ----
title_fill = PatternFill(start_color=HEADER_BG, end_color=HEADER_BG, fill_type="solid")
for col in range(1, 28):
    for row in range(1, 4):
        ws_dash.cell(row=row, column=col).fill = title_fill

ws_dash.merge_cells("B1:AA1")
title_cell = ws_dash.cell(row=1, column=2, value="📊 E-COMMERCE SALES PERFORMANCE DASHBOARD")
title_cell.font = Font(name="Calibri", bold=True, color=WHITE, size=20)
title_cell.alignment = Alignment(horizontal="center", vertical="center")
title_cell.fill = title_fill

ws_dash.merge_cells("B2:AA2")
subtitle = ws_dash.cell(row=2, column=2, value="Data Interpretation & Analysis | FY 2025 | Comprehensive Business Intelligence Report")
subtitle.font = Font(name="Calibri", color="BDC3C7", size=11, italic=True)
subtitle.alignment = Alignment(horizontal="center", vertical="center")
subtitle.fill = title_fill

ws_dash.merge_cells("B3:AA3")
dateline = ws_dash.cell(row=3, column=2, value="Report Generated: April 2026 | Period: January 2025 - December 2025")
dateline.font = Font(name="Calibri", color="95A5A6", size=9)
dateline.alignment = Alignment(horizontal="center", vertical="center")
dateline.fill = title_fill

# Row heights
ws_dash.row_dimensions[1].height = 40
ws_dash.row_dimensions[2].height = 22
ws_dash.row_dimensions[3].height = 18
ws_dash.row_dimensions[4].height = 8  # spacer

# ---- KPI CARDS ----
kpi_row = 5
ws_dash.row_dimensions[kpi_row].height = 20
ws_dash.row_dimensions[kpi_row + 1].height = 35
ws_dash.row_dimensions[kpi_row + 2].height = 18
ws_dash.row_dimensions[kpi_row + 3].height = 8  # spacer

# KPI 1: Total Revenue
kpi_configs = [
    ("B", "G", KPI_BG_1, "💰 TOTAL REVENUE", "₹81.0 Crores", "▲ 24.8% YoY Growth"),
    ("H", "M", KPI_BG_2, "📦 TOTAL ORDERS", "2,14,000+", "▲ 31.2% YoY Growth"),
    ("N", "S", KPI_BG_3, "👥 ACTIVE CUSTOMERS", "2,14,000", "▲ 18.5% New Acquisitions"),
    ("T", "Y", KPI_BG_4, "⭐ AVG SATISFACTION", "4.2 / 5.0", "▲ 0.3 Points Improvement"),
]

for start_col, end_col, bg_color, label, value, trend in kpi_configs:
    fill = PatternFill(start_color=bg_color, end_color=bg_color, fill_type="solid")

    # Label row
    ws_dash.merge_cells(f"{start_col}{kpi_row}:{end_col}{kpi_row}")
    cell = ws_dash.cell(row=kpi_row, column=openpyxl.utils.column_index_from_string(start_col), value=label)
    cell.font = Font(name="Calibri", bold=True, color=WHITE, size=10)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.fill = fill
    # Fill all merged cells
    for c in range(openpyxl.utils.column_index_from_string(start_col),
                   openpyxl.utils.column_index_from_string(end_col) + 1):
        ws_dash.cell(row=kpi_row, column=c).fill = fill
        ws_dash.cell(row=kpi_row, column=c).border = Border(
            top=Side(style="medium", color=WHITE),
            left=Side(style="thin", color=bg_color),
            right=Side(style="thin", color=bg_color),
        )

    # Value row
    ws_dash.merge_cells(f"{start_col}{kpi_row+1}:{end_col}{kpi_row+1}")
    cell = ws_dash.cell(row=kpi_row+1, column=openpyxl.utils.column_index_from_string(start_col), value=value)
    cell.font = Font(name="Calibri", bold=True, color=WHITE, size=22)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.fill = fill
    for c in range(openpyxl.utils.column_index_from_string(start_col),
                   openpyxl.utils.column_index_from_string(end_col) + 1):
        ws_dash.cell(row=kpi_row+1, column=c).fill = fill

    # Trend row
    ws_dash.merge_cells(f"{start_col}{kpi_row+2}:{end_col}{kpi_row+2}")
    cell = ws_dash.cell(row=kpi_row+2, column=openpyxl.utils.column_index_from_string(start_col), value=trend)
    cell.font = Font(name="Calibri", color=WHITE, size=9, italic=True)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.fill = fill
    for c in range(openpyxl.utils.column_index_from_string(start_col),
                   openpyxl.utils.column_index_from_string(end_col) + 1):
        ws_dash.cell(row=kpi_row+2, column=c).fill = fill
        ws_dash.cell(row=kpi_row+2, column=c).border = Border(
            bottom=Side(style="medium", color=WHITE),
        )

# ---- SECTION HEADER HELPER ----
def add_section_header(ws, row, start_col, end_col, title):
    ws.merge_cells(f"{start_col}{row}:{end_col}{row}")
    cell = ws.cell(row=row, column=openpyxl.utils.column_index_from_string(start_col), value=title)
    cell.font = Font(name="Calibri", bold=True, color=HEADER_BG, size=12)
    cell.alignment = Alignment(horizontal="left", vertical="center")
    cell.border = Border(bottom=Side(style="medium", color=ACCENT_BLUE))
    ws.row_dimensions[row].height = 25

# ============================================================
# CHART 1: Monthly Revenue Trend (Line Chart)
# ============================================================
chart1 = LineChart()
chart1.title = "Monthly Revenue Trend (₹ in Lakhs)"
chart1.style = 10
chart1.y_axis.title = "Revenue (₹)"
chart1.x_axis.title = "Month"
chart1.height = 14
chart1.width = 22
chart1.y_axis.numFmt = '₹#,##0'

# References from Monthly Sales Data sheet
data_ref1 = Reference(ws_data, min_col=2, min_row=1, max_row=13)
cats_ref1 = Reference(ws_data, min_col=1, min_row=2, max_row=13)
chart1.add_data(data_ref1, titles_from_data=True)
chart1.set_categories(cats_ref1)

s1 = chart1.series[0]
s1.graphicalProperties.line.solidFill = ACCENT_BLUE
s1.graphicalProperties.line.width = 28000  # in EMUs
s1.smooth = True

add_section_header(ws_dash, 9, "B", "N", "📈 REVENUE TREND ANALYSIS")
ws_dash.add_chart(chart1, "B10")

# ============================================================
# CHART 2: Category Revenue (Pie Chart)
# ============================================================
chart2 = PieChart()
chart2.title = "Revenue Distribution by Category"
chart2.style = 10
chart2.height = 14
chart2.width = 14

data_ref2 = Reference(ws_cat, min_col=2, max_col=2, min_row=1, max_row=6)
cats_ref2 = Reference(ws_cat, min_col=1, min_row=2, max_row=6)
chart2.add_data(data_ref2, titles_from_data=True)
chart2.set_categories(cats_ref2)

# Colors for pie slices
pie_colors = [ACCENT_BLUE, ACCENT_GREEN, ACCENT_ORANGE, ACCENT_RED, ACCENT_PURPLE]
for i, color in enumerate(pie_colors):
    pt = DataPoint(idx=i)
    pt.graphicalProperties.solidFill = color
    chart2.series[0].data_points.append(pt)

chart2.series[0].dLbls = DataLabelList()
chart2.series[0].dLbls.showPercent = True
chart2.series[0].dLbls.showCatName = True

add_section_header(ws_dash, 9, "P", "AA", "🥧 CATEGORY-WISE REVENUE SPLIT")
ws_dash.add_chart(chart2, "P10")

# ============================================================
# CHART 3: Orders Trend (Bar Chart)
# ============================================================
chart3 = BarChart()
chart3.type = "col"
chart3.title = "Monthly Orders Volume"
chart3.style = 10
chart3.y_axis.title = "Number of Orders"
chart3.x_axis.title = "Month"
chart3.height = 14
chart3.width = 22
chart3.y_axis.numFmt = '#,##0'

data_ref3 = Reference(ws_data, min_col=3, min_row=1, max_row=13)
cats_ref3 = Reference(ws_data, min_col=1, min_row=2, max_row=13)
chart3.add_data(data_ref3, titles_from_data=True)
chart3.set_categories(cats_ref3)

s3 = chart3.series[0]
s3.graphicalProperties.solidFill = ACCENT_GREEN

add_section_header(ws_dash, 24, "B", "N", "📦 ORDERS VOLUME ANALYSIS")
ws_dash.add_chart(chart3, "B25")

# ============================================================
# CHART 4: Regional Revenue (Bar Chart - Horizontal)
# ============================================================
chart4 = BarChart()
chart4.type = "bar"
chart4.title = "Revenue by Region"
chart4.style = 10
chart4.y_axis.title = "Region"
chart4.x_axis.title = "Revenue (₹)"
chart4.height = 14
chart4.width = 14
chart4.x_axis.numFmt = '₹#,##0'

data_ref4 = Reference(ws_region, min_col=2, min_row=1, max_row=6)
cats_ref4 = Reference(ws_region, min_col=1, min_row=2, max_row=6)
chart4.add_data(data_ref4, titles_from_data=True)
chart4.set_categories(cats_ref4)

region_colors = [ACCENT_BLUE, ACCENT_TEAL, ACCENT_ORANGE, ACCENT_PURPLE, ACCENT_RED]
s4 = chart4.series[0]
s4.graphicalProperties.solidFill = ACCENT_TEAL

add_section_header(ws_dash, 24, "P", "AA", "🗺️ REGIONAL PERFORMANCE")
ws_dash.add_chart(chart4, "P25")

# ============================================================
# CHART 5: Quarterly Revenue Comparison (Grouped Bar)
# ============================================================
chart5 = BarChart()
chart5.type = "col"
chart5.title = "Quarterly Revenue & Profit Comparison (₹)"
chart5.style = 10
chart5.y_axis.title = "Amount (₹)"
chart5.height = 14
chart5.width = 22
chart5.y_axis.numFmt = '₹#,##0'

data_ref5_rev = Reference(ws_qtr, min_col=2, min_row=1, max_row=9)
data_ref5_prof = Reference(ws_qtr, min_col=4, min_row=1, max_row=9)
cats_ref5 = Reference(ws_qtr, min_col=1, min_row=2, max_row=9)
chart5.add_data(data_ref5_rev, titles_from_data=True)
chart5.add_data(data_ref5_prof, titles_from_data=True)
chart5.set_categories(cats_ref5)

chart5.series[0].graphicalProperties.solidFill = ACCENT_BLUE
chart5.series[1].graphicalProperties.solidFill = ACCENT_GREEN

add_section_header(ws_dash, 39, "B", "N", "📊 QUARTERLY PERFORMANCE COMPARISON")
ws_dash.add_chart(chart5, "B40")

# ============================================================
# CHART 6: Customer Segmentation (Pie)
# ============================================================
chart6 = PieChart()
chart6.title = "Customer Segment Distribution"
chart6.style = 10
chart6.height = 14
chart6.width = 14

data_ref6 = Reference(ws_cust, min_col=2, max_col=2, min_row=1, max_row=6)
cats_ref6 = Reference(ws_cust, min_col=1, min_row=2, max_row=6)
chart6.add_data(data_ref6, titles_from_data=True)
chart6.set_categories(cats_ref6)

seg_colors = [ACCENT_BLUE, ACCENT_GREEN, ACCENT_ORANGE, ACCENT_RED, "95A5A6"]
for i, color in enumerate(seg_colors):
    pt = DataPoint(idx=i)
    pt.graphicalProperties.solidFill = color
    chart6.series[0].data_points.append(pt)

chart6.series[0].dLbls = DataLabelList()
chart6.series[0].dLbls.showPercent = True
chart6.series[0].dLbls.showCatName = True

add_section_header(ws_dash, 39, "P", "AA", "👥 CUSTOMER SEGMENTATION")
ws_dash.add_chart(chart6, "P40")

# ============================================================
# CHART 7: Profit Margin Trend (Line)
# ============================================================
chart7 = LineChart()
chart7.title = "Monthly Profit Margin Trend (%)"
chart7.style = 10
chart7.y_axis.title = "Profit Margin (%)"
chart7.x_axis.title = "Month"
chart7.height = 14
chart7.width = 22
chart7.y_axis.numFmt = '0.0"%"'

data_ref7 = Reference(ws_data, min_col=8, min_row=1, max_row=13)
cats_ref7 = Reference(ws_data, min_col=1, min_row=2, max_row=13)
chart7.add_data(data_ref7, titles_from_data=True)
chart7.set_categories(cats_ref7)

s7 = chart7.series[0]
s7.graphicalProperties.line.solidFill = ACCENT_ORANGE
s7.graphicalProperties.line.width = 28000
s7.smooth = True

add_section_header(ws_dash, 54, "B", "N", "📉 PROFITABILITY ANALYSIS")
ws_dash.add_chart(chart7, "B55")

# ============================================================
# CHART 8: New vs Returning Customers (Stacked Bar)
# ============================================================
chart8 = BarChart()
chart8.type = "col"
chart8.grouping = "stacked"
chart8.title = "New vs Returning Customers"
chart8.style = 10
chart8.y_axis.title = "Number of Customers"
chart8.height = 14
chart8.width = 14

data_ref8a = Reference(ws_data, min_col=5, min_row=1, max_row=13)
data_ref8b = Reference(ws_data, min_col=6, min_row=1, max_row=13)
cats_ref8 = Reference(ws_data, min_col=1, min_row=2, max_row=13)
chart8.add_data(data_ref8a, titles_from_data=True)
chart8.add_data(data_ref8b, titles_from_data=True)
chart8.set_categories(cats_ref8)

chart8.series[0].graphicalProperties.solidFill = ACCENT_PURPLE
chart8.series[1].graphicalProperties.solidFill = ACCENT_TEAL

add_section_header(ws_dash, 54, "P", "AA", "🔄 CUSTOMER ACQUISITION vs RETENTION")
ws_dash.add_chart(chart8, "P55")

# ============================================================
# KEY INSIGHTS SECTION
# ============================================================
insights_row = 70
add_section_header(ws_dash, insights_row, "B", "AA", "💡 KEY INSIGHTS & DATA INTERPRETATION")

insights = [
    "1. 📈 Revenue Growth: The company showed a strong upward trend with 24.8% YoY growth, peaking in Q4 due to festive season demand.",
    "2. 🏆 Top Category: Electronics leads with 35.2% market share (₹28.5 Cr), followed by Fashion at 23.7%.",
    "3. 🗺️ Regional Leader: South India contributes the highest revenue (30.2%) with 23.1% YoY growth — strongest performing region.",
    "4. 👥 Customer Retention: Premium customers (top 10%) contribute 40% of total revenue — high-value retention strategies are critical.",
    "5. 📦 Order Volume: Monthly orders grew from ~12,500 (Jan) to ~30,000 (Dec) — a 140% increase indicating strong market penetration.",
    "6. 💰 Profitability: Profit margins improved from ~17% to ~27% through the year, suggesting improved operational efficiency.",
    "7. 🔄 Customer Mix: Returning customers consistently outnumber new acquisitions (55-65%), indicating good brand loyalty.",
    "8. ⚠️ Returns Rate: Average return rate of 5.8% with Books having the lowest returns — quality control needed in Fashion & Electronics.",
]

insight_fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")
for i, insight in enumerate(insights):
    row = insights_row + 1 + i
    ws_dash.merge_cells(f"B{row}:AA{row}")
    cell = ws_dash.cell(row=row, column=2, value=insight)
    cell.font = Font(name="Calibri", size=10, color="2C3E50")
    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    cell.fill = insight_fill
    ws_dash.row_dimensions[row].height = 22

# ============================================================
# METHODOLOGY SECTION
# ============================================================
method_row = insights_row + len(insights) + 2
add_section_header(ws_dash, method_row, "B", "AA", "📋 METHODOLOGY & DATA INTERPRETATION TECHNIQUES USED")

methods = [
    "• Trend Analysis: Line charts to identify revenue and profitability patterns over 12-month period",
    "• Comparative Analysis: Grouped bar charts for quarterly revenue vs profit comparison across FY 2024 & 2025",
    "• Composition Analysis: Pie charts to understand category-wise revenue distribution and customer segmentation",
    "• Distribution Analysis: Horizontal bar charts to visualize regional performance disparities",
    "• Cohort Analysis: Stacked bar charts to compare new customer acquisition vs returning customer retention",
    "• KPI Tracking: Summary cards with Year-over-Year (YoY) growth metrics for quick executive overview",
    "• Statistical Measures: Average Order Value (AOV), Customer Lifetime Value (CLV), Return Rate, Profit Margin",
]

method_fill = PatternFill(start_color="EBF5FB", end_color="EBF5FB", fill_type="solid")
for i, method in enumerate(methods):
    row = method_row + 1 + i
    ws_dash.merge_cells(f"B{row}:AA{row}")
    cell = ws_dash.cell(row=row, column=2, value=method)
    cell.font = Font(name="Calibri", size=10, color="2C3E50")
    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    cell.fill = method_fill
    ws_dash.row_dimensions[row].height = 20

# ---- FOOTER ----
footer_row = method_row + len(methods) + 2
ws_dash.merge_cells(f"B{footer_row}:AA{footer_row}")
footer_fill = PatternFill(start_color=HEADER_BG, end_color=HEADER_BG, fill_type="solid")
for c in range(2, 28):
    ws_dash.cell(row=footer_row, column=c).fill = footer_fill
cell = ws_dash.cell(row=footer_row, column=2, value="© 2026 | Data Interpretation Project | E-Commerce Sales Performance Analysis Dashboard")
cell.font = Font(name="Calibri", color="95A5A6", size=9, italic=True)
cell.alignment = Alignment(horizontal="center", vertical="center")
cell.fill = footer_fill
ws_dash.row_dimensions[footer_row].height = 25

# ============================================================
# FINALIZE
# ============================================================
# Move DASHBOARD to first position
wb.move_sheet("DASHBOARD", offset=-5)

# Set print area and page setup for dashboard
ws_dash.sheet_view.showGridLines = False

# Freeze panes on data sheets
ws_data.freeze_panes = "A2"
ws_cat.freeze_panes = "A2"
ws_region.freeze_panes = "A2"
ws_cust.freeze_panes = "A2"
ws_qtr.freeze_panes = "A2"

# Save
output_path = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "E-Commerce_Sales_Dashboard.xlsx")
wb.save(output_path)
print(f"Dashboard created successfully!")
print(f"Saved to: {output_path}")
print(f"\nSheets created:")
print(f"   1. DASHBOARD - Main visual dashboard with 8 charts & KPIs")
print(f"   2. Monthly Sales Data - 12 months of detailed sales data")
print(f"   3. Category Analysis - 5 product category breakdown")
print(f"   4. Regional Analysis - 5 region performance comparison")
print(f"   5. Customer Segmentation - 5 customer segment analysis")
print(f"   6. Quarterly Comparison - 8 quarters of YoY comparison")

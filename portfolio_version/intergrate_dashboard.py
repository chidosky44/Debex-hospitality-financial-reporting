
import os
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image
from openpyxl.chart import BarChart, DoughnutChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList

# =====================================================
# 1. SHARED PROJECT CONFIGURATION
# =====================================================

from config import (
    OUTPUT_FOLDER,
    REPORT_FILE,
    DASHBOARD_IMAGE,
    FINAL_FILE,
    DEPARTMENT_FILE,
    BUSINESS_NAME,
    REPORT_PERIOD,
)

# Check required files
for file_path in [
    REPORT_FILE,
    DASHBOARD_IMAGE,
    DEPARTMENT_FILE
]:
    if not os.path.exists(file_path):
        raise FileNotFoundError(
            f"Required file not found: {file_path}"
        )

print("Files located successfully.")
print("Department workbook:", os.path.basename(DEPARTMENT_FILE))
# Check required files
for file_path in [REPORT_FILE, DASHBOARD_IMAGE, DEPARTMENT_FILE]:
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"File not found: {file_path}")

print("Files located successfully.")
print("Department workbook:", os.path.basename(DEPARTMENT_FILE))


# =====================================================
# 2. OPEN WORKBOOKS
# =====================================================

wb = load_workbook(REPORT_FILE)

dept_wb = load_workbook(
    DEPARTMENT_FILE,
    data_only=True
)

summary_source = dept_wb["Monthly Department Summary"]
daily_source = dept_wb["Daily Department Performance"]

# Remove old dashboard if it already exists
if "Management Dashboard" in wb.sheetnames:
    del wb["Management Dashboard"]

# Create dashboard immediately after Executive Summary
ws = wb.create_sheet("Management Dashboard", 1)

ws.sheet_view.showGridLines = False


# =====================================================
# 3. DASHBOARD TITLE AND EXISTING OVERALL DASHBOARD
# =====================================================

ws.merge_cells("B2:Q2")
ws["B2"] = BUSINESS_NAME.upper()
ws["B2"].font = Font(
    name="Arial",
    size=22,
    bold=True,
    color="C9A227"
)

ws.merge_cells("B3:Q3")
ws["B3"] = f"{REPORT_PERIOD.upper()} | MANAGEMENT PERFORMANCE DASHBOARD"
ws["B3"].font = Font(
    name="Arial",
    size=13,
    bold=True,
    color="404040"
)

# Embed existing overall dashboard image
img = Image(DASHBOARD_IMAGE)
img.width = 1100
img.height = 750
ws.add_image(img, "B5")


# =====================================================
# 4. DEPARTMENTAL PERFORMANCE SECTION
# =====================================================

section_row = 46

ws.merge_cells(
    start_row=section_row,
    start_column=2,
    end_row=section_row,
    end_column=17
)

section_cell = ws.cell(section_row, 2)
section_cell.value = "DEPARTMENTAL PERFORMANCE ANALYSIS"
section_cell.font = Font(
    size=16,
    bold=True,
    color="FFFFFF"
)
section_cell.fill = PatternFill(
    "solid",
    fgColor="1F1F1F"
)
section_cell.alignment = Alignment(horizontal="center")


# =====================================================
# 5. COPY MONTHLY DEPARTMENT SUMMARY
# =====================================================

table_header_row = 48

headers = ["Department", "Total Revenue", "Revenue Contribution"]

for col, header in enumerate(headers, start=2):
    cell = ws.cell(table_header_row, col)
    cell.value = header
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor="C9A227")
    cell.alignment = Alignment(horizontal="center")

department_rows = []

for row in summary_source.iter_rows(min_row=2, values_only=True):
    department = row[0]

    if not department:
        continue

    revenue = float(row[1] or 0)
    contribution = float(row[2] or 0)

    department_rows.append(
        [str(department), revenue, contribution]
    )

# Sort largest department first
department_rows.sort(
    key=lambda item: item[1],
    reverse=True
)

for row_index, record in enumerate(department_rows, start=49):
    for col_index, value in enumerate(record, start=2):
        cell = ws.cell(row_index, col_index)
        cell.value = value

        if col_index == 3:
            cell.number_format = '"₦"#,##0.00'

        if col_index == 4:
            cell.number_format = "0.00%"

        cell.alignment = Alignment(horizontal="center")

# Total row
total_row = 49 + len(department_rows)

ws.cell(total_row, 2).value = "TOTAL"

ws.cell(total_row, 3).value = sum(
    record[1] for record in department_rows
)

ws.cell(total_row, 4).value = sum(
    record[2] for record in department_rows
)

for col in range(2, 5):
    cell = ws.cell(total_row, col)
    cell.font = Font(bold=True)
    cell.fill = PatternFill("solid", fgColor="E8D8A8")

ws.cell(total_row, 3).number_format = '"₦"#,##0.00'
ws.cell(total_row, 4).number_format = "0.00%"





# =====================================================
# 6. PROFESSIONAL DEPARTMENTAL REVENUE DOUGHNUT
# =====================================================

from openpyxl.chart.series import DataPoint
from openpyxl.chart.shapes import GraphicalProperties

revenue_chart = DoughnutChart()

revenue_chart.title = "Revenue Generated by Department"
revenue_chart.style = 10
revenue_chart.height = 10
revenue_chart.width = 15
revenue_chart.holeSize = 68
revenue_chart.firstSliceAng = 270

revenue_data = Reference(
    ws,
    min_col=3,
    min_row=48,
    max_row=48 + len(department_rows)
)

department_categories = Reference(
    ws,
    min_col=2,
    min_row=49,
    max_row=48 + len(department_rows)
)

revenue_chart.add_data(
    revenue_data,
    titles_from_data=True
)

revenue_chart.set_categories(department_categories)

# Remove all crowded chart labels and built-in legend
revenue_chart.dataLabels = DataLabelList()
revenue_chart.dataLabels.showPercent = False
revenue_chart.dataLabels.showVal = False
revenue_chart.dataLabels.showCatName = False
revenue_chart.legend = None

# Department colours: Bar, Kitchen, Shisha, Snooker
department_colours = [
    "C9A227",
    "64748B",
    "16A34A",
    "DC7C38"
]

series = revenue_chart.series[0]

series.data_points = []

for index, colour in enumerate(department_colours[:len(department_rows)]):
    point = DataPoint(idx=index)
    point.graphicalProperties = GraphicalProperties(
        solidFill=colour,
        ln=GraphicalProperties(solidFill=colour).ln
    )
    series.data_points.append(point)

# Position the doughnut
ws.add_chart(revenue_chart, "F48")


# =====================================================
# 7. CREATE A CLEAN DEPARTMENT LEGEND BESIDE CHART
# =====================================================

legend_start_col = 13
legend_start_row = 49

# Heading
ws.merge_cells(
    start_row=48,
    start_column=legend_start_col,
    end_row=48,
    end_column=16
)

legend_title = ws.cell(48, legend_start_col)
legend_title.value = "REVENUE BREAKDOWN"
legend_title.font = Font(
    bold=True,
    size=13,
    color="C9A227"
)

legend_headers = ["DEPARTMENT", "REVENUE", "SHARE"]

for col, header in enumerate(legend_headers, start=13):
    cell = ws.cell(legend_start_row, col)
    cell.value = header
    cell.font = Font(
        bold=True,
        color="FFFFFF",
        size=10
    )
    cell.fill = PatternFill(
        "solid",
        fgColor="1F1F1F"
    )
    cell.alignment = Alignment(horizontal="center")

# Legend data
legend_colours = [
    "C9A227",
    "64748B",
    "16A34A",
    "DC7C38"
]

for index, record in enumerate(department_rows):
    row_num = legend_start_row + 1 + index

    department_cell = ws.cell(row_num, 13)
    revenue_cell = ws.cell(row_num, 14)
    share_cell = ws.cell(row_num, 15)

    department_cell.value = record[0].upper()
    revenue_cell.value = record[1]
    share_cell.value = record[2]

    department_cell.font = Font(
        bold=True,
        color=legend_colours[index % len(legend_colours)]
    )

    revenue_cell.number_format = '"₦"#,##0.00'
    share_cell.number_format = "0.00%"

    for cell in [department_cell, revenue_cell, share_cell]:
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )
        cell.border = Border(
            bottom=Side(
                style="thin",
                color="D9D9D9"
            )
        )

    ws.row_dimensions[row_num].height = 25


# =====================================================
# 8. TOTAL REVENUE CENTRE LABEL
# =====================================================

total_department_revenue = sum(
    record[1] for record in department_rows
)

# Place total in the cells inside the doughnut hole.
# These are worksheet cells, not chart data labels.
ws["H57"] = "TOTAL REVENUE"
ws["H57"].font = Font(
    size=10,
    bold=True,
    color="666666"
)
ws["H57"].alignment = Alignment(horizontal="center")

ws["H58"] = total_department_revenue
ws["H58"].number_format = '"₦"#,##0.00'
ws["H58"].font = Font(
    size=14,
    bold=True,
    color="C9A227"
)
ws["H58"].alignment = Alignment(horizontal="center")


# =====================================================
# 9. DAILY DEPARTMENTAL PERFORMANCE LINE CHART
# =====================================================

daily_count = daily_source.max_row - 1

if daily_count > 0:

    line_chart = LineChart()

    line_chart.title = "Daily Revenue Trend by Department"
    line_chart.style = 13
    line_chart.y_axis.title = "Revenue (₦)"
    line_chart.x_axis.title = "Reporting Day"
    line_chart.height = 11
    line_chart.width = 27

    daily_data = Reference(
        ws,
        min_col=3,
        max_col=6,
        min_row=table_header_row,
        max_row=table_header_row + daily_count
    )

    daily_categories = Reference(
        ws,
        min_col=2,
        min_row=table_header_row + 1,
        max_row=table_header_row + daily_count
    )

    line_chart.add_data(
        daily_data,
        titles_from_data=True
    )

    line_chart.set_categories(daily_categories)

    line_chart.legend.position = "b"

    ws.add_chart(line_chart, "B68")


# =====================================================
# 10. PROFESSIONAL DASHBOARD FORMATTING
# =====================================================

ws.column_dimensions["A"].width = 3
ws.column_dimensions["B"].width = 23
ws.column_dimensions["C"].width = 22
ws.column_dimensions["D"].width = 23
ws.column_dimensions["E"].width = 4

for col in ["F", "G", "H", "I", "J", "K", "L"]:
    ws.column_dimensions[col].width = 15
ws.column_dimensions["M"].width = 20
ws.column_dimensions["N"].width = 20
ws.column_dimensions["O"].width = 15
ws.column_dimensions["P"].width = 12

ws.freeze_panes = "B5"

ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 0
ws.page_setup.orientation = "landscape"


# =====================================================
# 11. SAVE FINAL WORKBOOK
# =====================================================

dept_wb.close()

wb.save(FINAL_FILE)
wb.close()


# =====================================================
# 12. VERIFY FINAL WORKBOOK
# =====================================================

check_wb = load_workbook(FINAL_FILE, read_only=False)

print("\nDASHBOARD UPGRADE SUCCESSFUL")
print("Final report:", FINAL_FILE)

print("\nWORKSHEETS:")

for sheet in check_wb.sheetnames:
    print("-", sheet)

dashboard_ws = check_wb["Management Dashboard"]

print("\nDashboard charts:", len(dashboard_ws._charts))
print("Dashboard images:", len(dashboard_ws._images))
print("Daily department records:", daily_count)

check_wb.close()

print("\nOpen the new Final_Report.xlsx workbook in Excel.")


import os

# =====================================================
# DEBEX - PORTFOLIO REPORT CONFIGURATION
# =====================================================

PROJECT_FOLDER = os.path.dirname(os.path.abspath(__file__))

INPUT_FOLDER = os.path.join(PROJECT_FOLDER, "input")
OUTPUT_FOLDER = os.path.join(PROJECT_FOLDER, "output")

# Change these values for each business/reporting period
BUSINESS_NAME = "Sample Hospitality Business"
REPORT_MONTH = "January"
REPORT_YEAR = 2026

# Input workbooks
SALES_FILENAME = (
    f"{REPORT_MONTH} Sales Report {REPORT_YEAR}.xlsx"
)

EXPENSE_FILENAME = f"{REPORT_MONTH} Expenses track.xlsx"

SALES_FILE = os.path.join(INPUT_FOLDER, SALES_FILENAME)
EXPENSE_FILE = os.path.join(INPUT_FOLDER, EXPENSE_FILENAME)

# Reporting period
REPORT_PERIOD = f"{REPORT_MONTH} {REPORT_YEAR}"

# Output workbooks and dashboard
REPORT_FILENAME = (
    f"{REPORT_MONTH}_{REPORT_YEAR}_Management_Report.xlsx"
)

DASHBOARD_IMAGE_FILENAME = (
    f"{REPORT_MONTH}_{REPORT_YEAR}_Management_Dashboard.png"
)

DEPARTMENTAL_ANALYSIS_FILENAME = (
    f"{REPORT_MONTH}_{REPORT_YEAR}_Departmental_Analysis.xlsx"
)

FINAL_REPORT_FILENAME = (
    f"{REPORT_MONTH}_{REPORT_YEAR}_Final_Report.xlsx"
)

# Complete output paths
REPORT_FILE = os.path.join(OUTPUT_FOLDER, REPORT_FILENAME)

DASHBOARD_IMAGE = os.path.join(
    OUTPUT_FOLDER, DASHBOARD_IMAGE_FILENAME
)

DEPARTMENT_FILE = os.path.join(
    OUTPUT_FOLDER, DEPARTMENTAL_ANALYSIS_FILENAME
)

FINAL_FILE = os.path.join(
    OUTPUT_FOLDER, FINAL_REPORT_FILENAME
)

# Create required folders
os.makedirs(INPUT_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

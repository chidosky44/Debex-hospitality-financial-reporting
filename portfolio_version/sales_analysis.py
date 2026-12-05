# =====================================================
# DEBEX EMPIRES LIMITED
# MONTHLY FINANCIAL REPORTING ENGINE
# =====================================================

import os
import pandas as pd
import matplotlib.pyplot as plt
from openpyxl import load_workbook


# =====================================================
# 1. PROJECT CONFIGURATION
# =====================================================

from config import (
    PROJECT_FOLDER,
    INPUT_FOLDER,
    OUTPUT_FOLDER,
    BUSINESS_NAME,
    REPORT_MONTH,
    REPORT_YEAR,
    SALES_FILE,
    EXPENSE_FILE,
    REPORT_PERIOD,
    REPORT_FILE,
    DASHBOARD_IMAGE,
)

print("\nREPORT CONFIGURATION")
print("Business:", BUSINESS_NAME)
print("Reporting Period:", REPORT_PERIOD)


# =====================================================
# 3. CONFIGURATION CHECK
# =====================================================

print("=" * 55)
print("DEBEX MONTHLY FINANCIAL REPORTING ENGINE")
print("=" * 55)

print("\nPROJECT CONFIGURATION")

print("Project Folder:", PROJECT_FOLDER)
print("Input Folder:", INPUT_FOLDER)
print("Output Folder:", OUTPUT_FOLDER)

print("\nINPUT FILE STATUS")

print("Sales Workbook:",
      "FOUND" if os.path.exists(SALES_FILE) else "NOT FOUND")

print("Expense Workbook:",
      "FOUND" if os.path.exists(EXPENSE_FILE) else "NOT FOUND")

print("\nCONFIGURATION COMPLETED")


# =====================================================
# 4. SALES DATA EXTRACTION
# =====================================================

def extract_sales_data(file_path):

    from numbers import Number

    workbook = load_workbook(
        file_path,
        data_only=True,
        read_only=False
    )

    financial_data = {}
    seen_sheets = set()

    def clean_number(value):

        if value is None:
            return None

        if isinstance(value, Number):
            return float(value)

        value = str(value).strip()
        value = value.replace("₦", "").replace(",", "")
        value = value.replace(" ", "")

        try:
            return float(value)
        except ValueError:
            return None

    def find_metric(worksheet, metric_name):

        for row in worksheet.iter_rows():

            for cell in row:

                if cell.value is None:
                    continue

                label = str(cell.value).strip().lower()
                label = label.rstrip(":")

                if label == metric_name.lower():

                    # Search cells to the right for the amount
                    for next_cell in row[cell.column:]:
                        amount = clean_number(next_cell.value)

                        if amount is not None:
                            return amount

        return None

    for worksheet in workbook.worksheets:

        sheet_name = worksheet.title.strip()

        # Skip duplicate reporting-day worksheets
        if sheet_name in seen_sheets:
            continue

        seen_sheets.add(sheet_name)

        total_sales = find_metric(
            worksheet, "Total Sales"
        )

        total_cogs = find_metric(
            worksheet, "Total COGS"
        )

        gross_profit = find_metric(
            worksheet, "Gross Profit"
        )

        financial_data[sheet_name] = {
            "Date/Sheet": sheet_name,
            "Total Sales Revenue": total_sales,
            "COGS": total_cogs,
            "Gross Profit": gross_profit
        }

    workbook.close()

    monthly_df = pd.DataFrame(
        financial_data.values()
    )

    return monthly_df, financial_data


# =====================================================
# 5. EXECUTE SALES EXTRACTION
# =====================================================

monthly_df, financial_data = extract_sales_data(SALES_FILE)

print("\nSALES EXTRACTION RESULTS")
print("=" * 45)

print("Reporting records:", len(monthly_df))

print(
    "Missing Total Sales:",
    monthly_df["Total Sales Revenue"].isna().sum()
)

print(
    "Missing COGS:",
    monthly_df["COGS"].isna().sum()
)

print(
    "Missing Gross Profit:",
    monthly_df["Gross Profit"].isna().sum()
)

print("\nSALES DATA PREVIEW")
print(monthly_df.head())

print("\nTOTALS")
print("Total Sales: ₦{:,.2f}".format(
    monthly_df["Total Sales Revenue"].sum()
))

print("Total COGS: ₦{:,.2f}".format(
    monthly_df["COGS"].sum()
))

print("Reported Gross Profit: ₦{:,.2f}".format(
    monthly_df["Gross Profit"].sum()
))


# =====================================================
# 6. EXPENSE DATA EXTRACTION
# =====================================================

def extract_expense_data(file_path):

    expense_raw = pd.read_excel(
        file_path,
        header=None
    )

    # Operational expenses
    operational_df = expense_raw.iloc[
        1:, [0, 1, 2, 3, 5, 6]
    ].copy()

    operational_df.columns = [
        "Date",
        "Category",
        "Description",
        "Payment Method",
        "Amount",
        "Approved By"
    ]

    # Inventory purchases
    purchases_df = expense_raw.iloc[
        1:, [8, 9, 10, 11, 13, 14]
    ].copy()

    purchases_df.columns = [
        "Date",
        "Category",
        "Description",
        "Payment Method",
        "Amount",
        "Approved By"
    ]

    # Clean amounts
    operational_df["Amount"] = pd.to_numeric(
        operational_df["Amount"],
        errors="coerce"
    )

    purchases_df["Amount"] = pd.to_numeric(
        purchases_df["Amount"],
        errors="coerce"
    )

    operational_df = operational_df.dropna(
        subset=["Amount"]
    ).copy()

    purchases_df = purchases_df.dropna(
        subset=["Amount"]
    ).copy()

    return operational_df, purchases_df


# =====================================================
# 7. EXECUTE EXPENSE EXTRACTION
# =====================================================

operational_df, purchases_df = extract_expense_data(
    EXPENSE_FILE
)

print("\nEXPENSE EXTRACTION RESULTS")
print("=" * 45)

print(
    "Operational expense entries:",
    len(operational_df)
)

print(
    "Inventory purchase entries:",
    len(purchases_df)
)

print(
    "Total Operational Expenses: ₦{:,.2f}".format(
        operational_df["Amount"].sum()
    )
)

print(
    "Total Inventory Purchases: ₦{:,.2f}".format(
        purchases_df["Amount"].sum()
    )
)


# =====================================================
# 8. EXPENSE CLASSIFICATION
# =====================================================

def classify_expense(description):

    description = str(description).lower()

    if any(x in description for x in [
        "director remuneration",
        "directors remuneration",
        "director's remuneration",
        "directors renumeration",
        "director renumeration"
    ]):
        return "Directors' Remuneration"

    elif any(x in description for x in [
        "salary", "wage", "remuneration"
    ]):
        return "Staff Salaries & Wages"

    elif any(x in description for x in [
        "transport allowance",
        "staff appreciation",
        "medication"
    ]):
        return "Staff Welfare & Allowances"

    elif any(x in description for x in [
        "eedc", "electricity"
    ]):
        return "Electricity"

    elif any(x in description for x in [
        "diesel", "fuel", "gas"
    ]):
        return "Fuel & Energy"

    elif any(x in description for x in [
        "repair", "maintenance"
    ]):
        return "Repairs & Maintenance"

    elif "hotel" in description:
        return "PR / Accommodation"

    elif "commission" in description:
        return "Commission"

    elif any(x in description for x in [
        "subscription", "dstv", "phone"
    ]):
        return "Subscriptions & Communication"

    elif any(x in description for x in [
        "computer", "furniture"
    ]):
        return "Equipment / Capital Item"

    elif "discount" in description:
        return "Sales Discounts"

    elif any(x in description for x in [
        "transport", "carrying"
    ]):
        return "Transport & Logistics"

    elif "snooker registration" in description:
        return "Registration & Licences"

    elif any(x in description for x in [
        "glass cup", "jug", "cocktail straw"
    ]):
        return "Operating Supplies"

    elif any(x in description for x in [
        "store item", "market"
    ]):
        return "Purchasing & Logistics"

    elif any(x in description for x in [
        "shisha coal", "coal"
    ]):
        return "Shisha Supplies"

    else:
        return "Unclassified"


# =====================================================
# 9. APPLY CLASSIFICATION
# =====================================================

classified_expenses = operational_df.copy()

classified_expenses["Suggested Category"] = (
    classified_expenses["Description"].apply(
        classify_expense
    )
)

# Keep all extracted operating expense entries.
confirmed_operating = classified_expenses.copy()

# Summarise expenses by category.
expense_analysis = (
    confirmed_operating
    .groupby("Suggested Category")["Amount"]
    .sum()
    .sort_values(ascending=False)
    .reset_index()
)

expense_analysis.columns = [
    "Expense Category",
    "Total Amount"
]

expense_analysis["Percentage of Expenses"] = (
    expense_analysis["Total Amount"]
    / confirmed_operating["Amount"].sum()
) * 100


# =====================================================
# 10. CLASSIFICATION RESULTS
# =====================================================

print("\nEXPENSE CLASSIFICATION RESULTS")
print("=" * 50)

print(expense_analysis.to_string(index=False))

print("\nUNCLASSIFIED EXPENSES")

unclassified = classified_expenses[
    classified_expenses["Suggested Category"] == "Unclassified"
]

if unclassified.empty:
    print("None")
else:
    print(
        unclassified[
            ["Date", "Description", "Amount", "Approved By"]
        ].to_string(index=False)
    )

print("\nTOTAL CLASSIFIED ENTRIES:",
      len(classified_expenses))

print("TOTAL OPERATING EXPENSES: ₦{:,.2f}".format(
    confirmed_operating["Amount"].sum()
))


# =====================================================
# 11. MONTHLY FINANCIAL CALCULATIONS
# =====================================================

total_sales = monthly_df["Total Sales Revenue"].sum()

total_cogs = monthly_df["COGS"].sum()

gross_profit = monthly_df["Gross Profit"].sum()

total_operating_expenses = confirmed_operating["Amount"].sum()

total_inventory_purchases = purchases_df["Amount"].sum()

# Gross profit reconciliation
calculated_gross_profit = total_sales - total_cogs

gross_profit_difference = (
    gross_profit - calculated_gross_profit
)

# Operating profit
operating_profit = (
    gross_profit - total_operating_expenses
)

# Profitability ratios
gross_profit_margin = gross_profit / total_sales

operating_expense_ratio = (
    total_operating_expenses / total_sales
)

operating_profit_margin = operating_profit / total_sales


# =====================================================
# 12. MANAGEMENT PROFIT & LOSS
# =====================================================

october_pnl = pd.DataFrame({
    "Financial Description": [
        "Total Sales Revenue",
        "Cost of Goods Sold",
        "Gross Profit",
        "Total Operating Expenses",
        "Operating Profit",
        "Inventory Purchases (Separate Disclosure)"
    ],

    "Amount": [
        total_sales,
        total_cogs,
        gross_profit,
        total_operating_expenses,
        operating_profit,
        total_inventory_purchases
    ]
})


# =====================================================
# 13. KPI SCORECARD
# =====================================================

kpi_scorecard = pd.DataFrame({
    "KPI": [
        "Total Sales Revenue",
        "Cost of Goods Sold",
        "Gross Profit",
        "Gross Profit Margin",
        "Operating Expenses",
        "Operating Expense Ratio",
        "Operating Profit",
        "Operating Profit Margin",
        "Inventory Purchases"
    ],

    "Value": [
        total_sales,
        total_cogs,
        gross_profit,
        gross_profit_margin,
        total_operating_expenses,
        operating_expense_ratio,
        operating_profit,
        operating_profit_margin,
        total_inventory_purchases
    ]
})


# =====================================================
# 14. FINANCIAL VALIDATION
# =====================================================

print("\nMONTHLY FINANCIAL PERFORMANCE")
print("=" * 50)

print("Total Sales: ₦{:,.2f}".format(total_sales))
print("Total COGS: ₦{:,.2f}".format(total_cogs))
print("Gross Profit: ₦{:,.2f}".format(gross_profit))

print(
    "Gross Profit Margin: {:.2%}".format(
        gross_profit_margin
    )
)

print(
    "Total Operating Expenses: ₦{:,.2f}".format(
        total_operating_expenses
    )
)

print(
    "Operating Profit: ₦{:,.2f}".format(
        operating_profit
    )
)

print(
    "Operating Profit Margin: {:.2%}".format(
        operating_profit_margin
    )
)

print(
    "Inventory Purchases: ₦{:,.2f}".format(
        total_inventory_purchases
    )
)

print(
    "Gross Profit Reconciliation Difference: ₦{:,.2f}".format(
        gross_profit_difference
    )
)

print("\nP&L AND KPI CALCULATIONS COMPLETED")


# =====================================================
# 15. DAILY PERFORMANCE ANALYSIS
# =====================================================

daily_performance = monthly_df.copy()

daily_performance["Gross Profit Margin"] = (
    daily_performance["Gross Profit"]
    / daily_performance["Total Sales Revenue"]
)

daily_performance["COGS Ratio"] = (
    daily_performance["COGS"]
    / daily_performance["Total Sales Revenue"]
)


# =====================================================
# 16. EXPENSE CATEGORY ANALYSIS
# =====================================================

expense_analysis = (
    confirmed_operating
    .groupby("Suggested Category")["Amount"]
    .sum()
    .sort_values(ascending=False)
    .reset_index()
)

expense_analysis.columns = [
    "Expense Category",
    "Total Amount"
]

expense_analysis["Percentage of Expenses"] = (
    expense_analysis["Total Amount"]
    / total_operating_expenses
)


# =====================================================
# 17. MANAGEMENT PERFORMANCE SUMMARY
# =====================================================

top_expenses = expense_analysis.head(5)

print("\nTOP FIVE OPERATING EXPENSE CATEGORIES")
print("=" * 55)

print(top_expenses.to_string(index=False))

print("\nDAILY PERFORMANCE PREVIEW")
print("=" * 55)

print(
    daily_performance[
        [
            "Date/Sheet",
            "Total Sales Revenue",
            "COGS",
            "Gross Profit",
            "Gross Profit Margin"
        ]
    ].head().to_string(index=False)
)

print("\nDAILY AND EXPENSE ANALYSIS COMPLETED")


# =====================================================
# 18. MANAGEMENT DASHBOARD GENERATION
# =====================================================

fig, axes = plt.subplots(2, 2, figsize=(16, 10))

fig.suptitle(
    f"{BUSINESS_NAME.upper()} - MONTHLY MANAGEMENT DASHBOARD",
    fontsize=17,
    fontweight="bold"
)

# -----------------------------------------------------
# CHART 1: DAILY SALES TREND
# -----------------------------------------------------

axes[0, 0].plot(
    daily_performance["Date/Sheet"],
    daily_performance["Total Sales Revenue"],
    marker="o"
)

axes[0, 0].set_title("Daily Sales Trend")
axes[0, 0].set_ylabel("Sales Revenue (₦)")
axes[0, 0].tick_params(axis="x", rotation=75)
axes[0, 0].grid(True)


# -----------------------------------------------------
# CHART 2: DAILY GROSS PROFIT TREND
# -----------------------------------------------------

axes[0, 1].plot(
    daily_performance["Date/Sheet"],
    daily_performance["Gross Profit"],
    marker="o"
)

axes[0, 1].set_title("Daily Gross Profit Trend")
axes[0, 1].set_ylabel("Gross Profit (₦)")
axes[0, 1].tick_params(axis="x", rotation=75)
axes[0, 1].grid(True)


# -----------------------------------------------------
# CHART 3: TOP OPERATING EXPENSE CATEGORIES
# -----------------------------------------------------

top_expenses = expense_analysis.head(8).sort_values(
    "Total Amount"
)

axes[1, 0].barh(
    top_expenses["Expense Category"],
    top_expenses["Total Amount"]
)

axes[1, 0].set_title("Top Operating Expense Categories")
axes[1, 0].set_xlabel("Amount (₦)")


# -----------------------------------------------------
# CHART 4: PROFITABILITY OVERVIEW
# -----------------------------------------------------

profitability_labels = [
    "Gross Profit",
    "Operating Expenses",
    "Operating Profit"
]

profitability_values = [
    gross_profit,
    total_operating_expenses,
    operating_profit
]

axes[1, 1].bar(
    profitability_labels,
    profitability_values
)

axes[1, 1].set_title("Monthly Profitability Overview")
axes[1, 1].set_ylabel("Amount (₦)")
axes[1, 1].tick_params(axis="x", rotation=15)


# -----------------------------------------------------
# FINAL FORMATTING AND EXPORT
# -----------------------------------------------------

plt.tight_layout(rect=[0, 0, 1, 0.95])

dashboard_path = DASHBOARD_IMAGE

fig.savefig(
    dashboard_path,
    dpi=300,
    bbox_inches="tight"
)

plt.close(fig)

print("\nMANAGEMENT DASHBOARD GENERATED")
print("Dashboard:", dashboard_path)


# =====================================================
# 19. EXCEL MANAGEMENT REPORT GENERATION
# =====================================================

from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

report_path = REPORT_FILE

# Export all financial analysis worksheets
with pd.ExcelWriter(
    report_path,
    engine="openpyxl"
) as writer:

    october_pnl.to_excel(
        writer,
        sheet_name="Management P&L",
        index=False
    )

    kpi_scorecard.to_excel(
        writer,
        sheet_name="KPI Scorecard",
        index=False
    )

    daily_performance.to_excel(
        writer,
        sheet_name="Daily Performance",
        index=False
    )

    expense_analysis.to_excel(
        writer,
        sheet_name="Expense Analysis",
        index=False
    )

    confirmed_operating.to_excel(
        writer,
        sheet_name="Operating Expenses",
        index=False
    )

    purchases_df.to_excel(
        writer,
        sheet_name="Inventory Purchases",
        index=False
    )


# =====================================================
# 20. EXCEL WORKBOOK FORMATTING
# =====================================================

workbook = load_workbook(report_path)

header_fill = PatternFill(
    "solid",
    fgColor="1F2937"
)

header_font = Font(
    bold=True,
    color="FFFFFF"
)

for ws in workbook.worksheets:

    # Format column headers
    for cell in ws[1]:

        cell.fill = header_fill
        cell.font = header_font

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True
        )

    # Freeze header row
    ws.freeze_panes = "A2"

    # Add filters
    ws.auto_filter.ref = ws.dimensions

    # Adjust column widths
    for column_cells in ws.columns:

        max_length = 0
        column_letter = get_column_letter(
            column_cells[0].column
        )

        for cell in column_cells:

            if cell.value is not None:
                max_length = max(
                    max_length,
                    len(str(cell.value))
                )

        ws.column_dimensions[column_letter].width = min(
            max_length + 3,
            35
        )

    # Format monetary values and percentages
    for row in ws.iter_rows(min_row=2):

        for cell in row:

            if isinstance(cell.value, (int, float)):

                header = str(
                    ws.cell(1, cell.column).value
                ).lower()

                if "percentage" in header or "margin" in header or "ratio" in header:

                    cell.number_format = "0.00%"

                elif (
                    "amount" in header
                    or "revenue" in header
                    or "cogs" in header
                    or "profit" in header
                    or header == "value"
                ):

                    cell.number_format = '₦#,##0.00'

# Save workbook
workbook.save(report_path)

print("\nEXCEL MANAGEMENT REPORT GENERATED")
print("Report:", report_path)

print("\nWORKSHEETS CREATED:")

for sheet in workbook.sheetnames:
    print("-", sheet)

workbook.close()


# =====================================================
# 21. REPORT GENERATION COMPLETE
# =====================================================

print("\n" + "=" * 55)
print("DEBEX FINANCIAL REPORTING ENGINE")
print("MONTHLY REPORT GENERATION COMPLETED")
print("=" * 55)

# =====================================================
# 22. EXCEL REPORT VERIFICATION
# =====================================================

print("\nFINAL REPORT VERIFICATION")
print("=" * 45)

if os.path.exists(report_path):

    verification_wb = load_workbook(
        report_path,
        read_only=True
    )

    print("Excel report: FOUND")
    print("File size: {:.2f} KB".format(
        os.path.getsize(report_path) / 1024
    ))

    print("\nWORKSHEETS:")

    for sheet in verification_wb.sheetnames:
        print("-", sheet)

    verification_wb.close()

else:
    print("Excel report: NOT FOUND")

    
# =====================================================
# 23. EXECUTIVE SUMMARY GENERATION
# =====================================================

from openpyxl.styles import Font, PatternFill, Alignment

workbook = load_workbook(report_path)

# Remove existing summary if present
if "Executive Summary" in workbook.sheetnames:
    del workbook["Executive Summary"]

ws = workbook.create_sheet("Executive Summary", 0)

# Column widths
ws.column_dimensions["A"].width = 42
ws.column_dimensions["B"].width = 23
ws.column_dimensions["C"].width = 65

# Title
ws.merge_cells("A1:C1")
ws["A1"] = BUSINESS_NAME.upper()

ws["A1"].font = Font(
    size=20,
    bold=True,
    color="FFFFFF"
)

ws["A1"].fill = PatternFill(
    "solid",
    fgColor="1F2937"
)

ws["A1"].alignment = Alignment(horizontal="center")

# Subtitle
ws.merge_cells("A2:C2")
ws["A2"] = f"{REPORT_PERIOD.upper()} | MANAGEMENT EXECUTIVE SUMMARY"

ws["A2"].font = Font(
    size=13,
    bold=True,
    color="FFFFFF"
)

ws["A2"].fill = PatternFill(
    "solid",
    fgColor="374151"
)

ws["A2"].alignment = Alignment(horizontal="center")

# Financial performance section
ws.merge_cells("A4:C4")
ws["A4"] = "FINANCIAL PERFORMANCE"

financial_rows = [
    ("Total Sales Revenue", total_sales, "money"),
    ("Cost of Goods Sold", total_cogs, "money"),
    ("Gross Profit", gross_profit, "money"),
    ("Gross Profit Margin", gross_profit_margin, "percent"),
    ("Operating Expenses", total_operating_expenses, "money"),
    ("Operating Expense Ratio", operating_expense_ratio, "percent"),
    ("Operating Profit", operating_profit, "money"),
    ("Operating Profit Margin", operating_profit_margin, "percent"),
    ("Inventory Purchases (Separate Disclosure)", total_inventory_purchases, "money")
]

for row_num, (label, value, fmt) in enumerate(
    financial_rows, start=5
):

    ws.cell(row_num, 1, label)
    ws.cell(row_num, 2, value)

    if fmt == "percent":
        ws.cell(row_num, 2).number_format = "0.00%"
    else:
        ws.cell(row_num, 2).number_format = '₦#,##0.00'

# Top expense categories
ws.merge_cells("A16:C16")
ws["A16"] = "TOP THREE OPERATING EXPENSE CATEGORIES"

top_expenses = expense_analysis.head(3)

for row_num, (_, record) in enumerate(
    top_expenses.iterrows(), start=17
):

    ws.cell(row_num, 1, record["Expense Category"])
    ws.cell(row_num, 2, record["Total Amount"])

    ws.cell(row_num, 2).number_format = '₦#,##0.00'

# Management observations
ws.merge_cells("A21:C21")
ws["A21"] = "MANAGEMENT OBSERVATIONS"

observations = [
    f"{REPORT_MONTH} sales revenue amounted to ₦{total_sales:,.2f}.",

    f"Gross profit was ₦{gross_profit:,.2f}, representing a margin of {gross_profit_margin:.2%}.",

    f"Operating expenses totalled ₦{total_operating_expenses:,.2f}.",

    f"Operating profit was ₦{operating_profit:,.2f}, representing a margin of {operating_profit_margin:.2%}.",

    "Inventory purchases are disclosed separately and are not deducted again from reported COGS.",

    "Management should investigate major expense categories and opportunities to improve operating margins."
]

for row_num, observation in enumerate(
    observations, start=22
):

    ws.merge_cells(
        start_row=row_num,
        start_column=1,
        end_row=row_num,
        end_column=3
    )

    ws.cell(row_num, 1, observation)
    ws.cell(row_num, 1).alignment = Alignment(
        wrap_text=True,
        vertical="center"
    )

    ws.row_dimensions[row_num].height = 30

# Reporting qualification
ws.merge_cells("A29:C29")

ws["A29"] = (
    "NOTE: This is a management reporting summary. "
    "Operating profit is before finance costs, tax, depreciation "
    "and other non-operating adjustments. This report is not "
    "an audited financial statement."
)

ws["A29"].alignment = Alignment(
    wrap_text=True,
    vertical="center"
)

ws.row_dimensions[29].height = 45

# Format section headings
for row_num in [4, 16, 21]:

    for cell in ws[row_num]:

        cell.fill = PatternFill(
            "solid",
            fgColor="1F2937"
        )

        cell.font = Font(
            bold=True,
            color="FFFFFF"
        )

# Format summary values
for row_num in range(5, 14):

    ws.cell(row_num, 1).font = Font(bold=True)

    ws.cell(row_num, 2).font = Font(
        bold=True,
        color="1F2937"
    )

    ws.cell(row_num, 2).alignment = Alignment(
        horizontal="right"
    )

# General formatting
ws.sheet_view.showGridLines = False
ws.freeze_panes = "A5"

workbook.save(report_path)
workbook.close()

print("\nEXECUTIVE SUMMARY CREATED SUCCESSFULLY")
print("Executive Summary is now the first worksheet.")
print("Report:", report_path)

# =====================================================
# 24. FINAL WORKBOOK VERIFICATION
# =====================================================

verification_wb = load_workbook(
    report_path,
    read_only=True
)

print("\nFINAL WORKBOOK STRUCTURE")
print("=" * 45)

for number, sheet in enumerate(
    verification_wb.sheetnames, start=1
):
    print(f"{number}. {sheet}")

print("\nFirst worksheet:", verification_wb.sheetnames[0])

verification_wb.close()
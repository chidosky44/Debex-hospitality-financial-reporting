
import os
import pandas as pd
from openpyxl import load_workbook

# =====================================================
# DEBEX - DEPARTMENTAL PERFORMANCE ANALYSIS
# =====================================================

from config import (
    PROJECT_FOLDER,
    INPUT_FOLDER,
    OUTPUT_FOLDER,
    SALES_FILE,
    DEPARTMENT_FILE,
)

DEPARTMENTS = ["bar", "kitchen", "shisha", "snooker"]

# =====================================================
# EXTRACT DAILY DEPARTMENTAL REVENUE
# =====================================================

workbook = load_workbook(
    SALES_FILE,
    data_only=True,
    read_only=True
)

records = []
seen_sheets = set()

for ws in workbook.worksheets:

    sheet_name = ws.title.strip()

    # Avoid duplicate reporting-day worksheets
    if sheet_name in seen_sheets:
        continue

    seen_sheets.add(sheet_name)

    department_values = {
        department: 0
        for department in DEPARTMENTS
    }

    found_summary = False

    for row in ws.iter_rows():

        first_cell = row[0].value

        if (
            isinstance(first_cell, str)
            and first_cell.strip().lower()
            == "total revenue generated"
        ):

            found_summary = True

            # Department names and revenue are
            # in the following rows, columns A and B.
            last_row = ws.max_row if ws.max_row is not None else row[0].row + 5

            for next_row in ws.iter_rows(
            min_row=row[0].row + 1,
            max_row=min(row[0].row + 5, last_row)
            ):

                label = next_row[0].value

                if isinstance(label, str):

                    department = label.strip().lower()

                    if department in DEPARTMENTS:

                        value = next_row[1].value

                        if isinstance(value, (int, float)):
                            department_values[department] = float(value)

            break

    if found_summary:

        records.append({
            "Date/Sheet": sheet_name,
            "Bar": department_values["bar"],
            "Kitchen": department_values["kitchen"],
            "Shisha": department_values["shisha"],
            "Snooker": department_values["snooker"]
        })

workbook.close()

# =====================================================
# CREATE DAILY PERFORMANCE DATAFRAME
# =====================================================

department_daily = pd.DataFrame(records)

if department_daily.empty:
    raise ValueError(
        "No departmental revenue summaries were found."
    )

department_columns = [
    "Bar", "Kitchen", "Shisha", "Snooker"
]

department_daily["Total Department Revenue"] = (
    department_daily[department_columns].sum(axis=1)
)

# =====================================================
# MONTHLY DEPARTMENTAL SUMMARY
# =====================================================

department_summary = pd.DataFrame({
    "Department": department_columns,
    "Total Revenue": [
        department_daily[col].sum()
        for col in department_columns
    ]
})

monthly_total = department_summary["Total Revenue"].sum()

department_summary["Revenue Contribution"] = (
    department_summary["Total Revenue"] / monthly_total
)

department_summary = department_summary.sort_values(
    "Total Revenue",
    ascending=False
)

# =====================================================
# VALIDATION
# =====================================================

print("\nDEPARTMENTAL PERFORMANCE ANALYSIS")
print("=" * 55)

print("Reporting days:", len(department_daily))

print("\nMONTHLY DEPARTMENTAL REVENUE")
print(department_summary.to_string(index=False))

print("\nTOTAL DEPARTMENTAL REVENUE: ₦{:,.2f}".format(
    monthly_total
))

# =====================================================
# EXPORT RESULTS
# =====================================================

analysis_path = DEPARTMENT_FILE

with pd.ExcelWriter(
    analysis_path,
    engine="openpyxl"
) as writer:

    department_summary.to_excel(
        writer,
        sheet_name="Monthly Department Summary",
        index=False
    )

    department_daily.to_excel(
        writer,
        sheet_name="Daily Department Performance",
        index=False
    )

print("\nANALYSIS EXPORTED SUCCESSFULLY")
print("File:", analysis_path)



import os
from openpyxl import Workbook
from config import SALES_FILE, EXPENSE_FILE

# =====================================================
# DEBEX - SYNTHETIC TEST DATA GENERATOR
# Fictional data only. No real business records.
# =====================================================

os.makedirs(os.path.dirname(SALES_FILE), exist_ok=True)

# =====================================================
# 1. CREATE SYNTHETIC SALES WORKBOOK
# =====================================================

sales_workbook = Workbook()
sales_workbook.remove(sales_workbook.active)

daily_records = [
    {
        "date": "01-Jan-2026",
        "sales": 450000,
        "cogs": 157500,
        "departments": {
            "Bar": 220000,
            "Kitchen": 130000,
            "Shisha": 70000,
            "Snooker": 30000,
        },
    },
    {
        "date": "02-Jan-2026",
        "sales": 520000,
        "cogs": 182000,
        "departments": {
            "Bar": 250000,
            "Kitchen": 150000,
            "Shisha": 80000,
            "Snooker": 40000,
        },
    },
    {
        "date": "03-Jan-2026",
        "sales": 380000,
        "cogs": 133000,
        "departments": {
            "Bar": 180000,
            "Kitchen": 110000,
            "Shisha": 60000,
            "Snooker": 30000,
        },
    },
]

for record in daily_records:

    ws = sales_workbook.create_sheet(record["date"])

    total_sales = record["sales"]
    total_cogs = record["cogs"]
    gross_profit = total_sales - total_cogs

    ws["A1"] = "Total Sales"
    ws["B1"] = total_sales

    ws["A2"] = "Total COGS"
    ws["B2"] = total_cogs

    ws["A3"] = "Gross Profit"
    ws["B3"] = gross_profit

    ws["A5"] = "Total Revenue Generated"

    for row_number, (department, revenue) in enumerate(
        record["departments"].items(),
        start=6
    ):
        ws.cell(row=row_number, column=1, value=department)
        ws.cell(row=row_number, column=2, value=revenue)

sales_workbook.save(SALES_FILE)
sales_workbook.close()

# =====================================================
# 2. CREATE SYNTHETIC EXPENSE WORKBOOK
# =====================================================

expense_workbook = Workbook()
expense_ws = expense_workbook.active
expense_ws.title = "Expenses"

# Operational expense headers: A-D, F-G
expense_ws.append([
    "Date",
    "Category",
    "Description",
    "Payment Method",
    None,
    "Amount",
    "Approved By",
    None,
    "Date",
    "Category",
    "Description",
    "Payment Method",
    None,
    "Amount",
    "Approved By",
])

expense_records = [
    [
        "01-Jan-2026", "Utilities", "Electricity",
        "Bank Transfer", None, 45000, "Manager",
        None, "01-Jan-2026", "Beverages",
        "Drink supplies", "Bank Transfer", None, 85000, "Manager"
    ],
    [
        "02-Jan-2026", "Fuel", "Generator fuel",
        "Cash", None, 25000, "Manager",
        None, "02-Jan-2026", "Food Supplies",
        "Kitchen ingredients", "Cash", None, 65000, "Manager"
    ],
    [
        "03-Jan-2026", "Maintenance", "Equipment repair",
        "Bank Transfer", None, 18000, "Manager",
        None, "03-Jan-2026", "Shisha Supplies",
        "Shisha materials", "Cash", None, 30000, "Manager"
    ],
]

for record in expense_records:
    expense_ws.append(record)

expense_workbook.save(EXPENSE_FILE)
expense_workbook.close()

# =====================================================
# 3. CONFIRM FILE CREATION
# =====================================================

print("\nSYNTHETIC TEST DATA CREATED SUCCESSFULLY")
print("=" * 45)

print("Sales workbook:", SALES_FILE)
print("Expense workbook:", EXPENSE_FILE)

print("\nSales worksheets created:", len(daily_records))
print("Synthetic expense records:", len(expense_records))

print("\nAll figures are fictional.")

# Debex Empires | Hospitality Financial Reporting & Management Intelligence Framework

## Project Overview

The Debex Hospitality Financial Reporting System is a Python-based financial reporting and management intelligence solution designed to help hospitality businesses transform daily sales and expense records into structured financial reports and actionable management insights.

The system automates the processing of sales, cost of goods sold (COGS), operating expenses and departmental revenue to produce monthly financial reports, performance indicators and integrated management dashboards.

**Developed by:** Debex Empires Limited  
**Industry:** Hospitality | Financial Management | Business Intelligence  
**Technologies:** Python, Pandas, OpenPyXL, Matplotlib and Excel

## Key Features

- Automated daily sales data extraction.
- Cost of Goods Sold (COGS) analysis.
- Gross profit and operating profit calculations.
- Gross profit and operating profit margin analysis.
- Operating expense classification and analysis.
- Inventory purchase tracking.
- Departmental revenue analysis.
- KPI scorecards.
- Daily performance monitoring.
- Executive financial summaries.
- Integrated Excel management dashboards.
## Portfolio Preview

### Management Dashboard

![Management Dashboard](screenshots/Management_Dashboard.png)

### Departmental Performance

![Departmental Performance](screenshots/department-performance.PNG)
## Reporting Outputs

The system generates a consolidated Excel management report containing:

1. Executive Summary
2. Management Dashboard
3. Management P&L
4. KPI Scorecard
5. Daily Performance
6. Expense Analysis
7. Operating Expenses
8. Inventory Purchases

It also generates a departmental analysis workbook and a dashboard image.

## System Architecture

The reporting workflow follows three stages:

**Stage 1 — Financial Analysis**

Sales and expense workbooks are processed to generate financial statements, KPIs, expense analysis and the management dashboard.

**Stage 2 — Departmental Performance**

Daily revenue is extracted for:
- Bar
- Kitchen
- Shisha
- Snooker

Monthly revenue and departmental contribution are calculated.

**Stage 3 — Dashboard Integration**

The management report, departmental analysis and dashboard image are combined into a final Excel management report.

## Technology Stack

| Technology | Application |
|---|---|
| Python | Reporting automation |
| Pandas | Data extraction and analysis |
| OpenPyXL | Excel processing and report generation |
| Matplotlib | Dashboard visualisation |
| Excel | Management reporting |

## Project Structure

```text
portfolio_version/
│
├── config.py
├── create_sample_data.py
├── sales_analysis.py
├── department_analysis.py
├── intergrate_dashboard.py
├── requirements.txt
├── README.md
│
├── input/
│   ├── Synthetic sales workbook
│   └── Synthetic expense workbook
│
└── output/
    ├── Management report
    ├── Departmental analysis
    ├── Final integrated report
    └── Dashboard image
```

Generated input and output workbooks are excluded from the public repository.

## Installation and Setup

### 1. Clone the repository

```bash
git clone https://github.com/chidosky44/Debex-hospitality-financial-reporting.git
```

### 2. Navigate into the project folder

```bash
cd Debex-hospitality-financial-reporting/portfolio_version
```

### 3. Create a virtual environment

```bash
python -m venv .venv
```

Activate it on Windows:

```bash
.venv\Scripts\activate
```

### 4. Install dependencies

```bash
pip install -r requirements.txt
```

### 5. Generate synthetic test data

```bash
python create_sample_data.py
```

### 6. Run the reporting pipeline

Run the scripts in this order:

```bash
python sales_analysis.py
```

```bash
python department_analysis.py
```

```bash
python intergrate_dashboard.py
```

The generated workbooks and dashboard image are saved in the `output/` directory.

## Configuration

The `config.py` file centralises the reporting configuration, including:

- Business name
- Reporting month
- Reporting year
- Input workbook names
- Output workbook names
- Project directory paths

This makes the reporting engine adaptable to different hospitality businesses and reporting periods.

## Financial Reporting Methodology

The system calculates:

- **Gross Profit:** Total Sales Revenue − Cost of Goods Sold.
- **Gross Profit Margin:** Gross Profit ÷ Total Sales Revenue.
- **Operating Profit:** Gross Profit − Operating Expenses.
- **Operating Profit Margin:** Operating Profit ÷ Total Sales Revenue.
- **Departmental Revenue Contribution:** Department Revenue ÷ Total Departmental Revenue.

Inventory purchases are tracked separately from operating expenses to support inventory and cash expenditure monitoring and avoid automatically deducting purchases twice where COGS already captures the cost of goods sold.

## Data and Confidentiality

This public portfolio version uses synthetic financial data for demonstration and testing.

No actual customer records, confidential business transactions or proprietary financial reports are included.

Businesses using the system should provide authorised financial records and configure their own reporting inputs.

## Project Objective

The objective is to provide hospitality businesses with a structured financial reporting and management intelligence framework that improves financial visibility, departmental performance monitoring and management decision-making.

**Debex Empires Limited**  
*Business Financial Framework | Financial Reporting | Management Intelligence*
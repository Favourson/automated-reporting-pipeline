# Automated Sales Reporting Pipeline

A Python-based ETL pipeline that ingests raw sales data, validates and cleans it, computes business KPIs, and auto-generates a formatted multi-sheet Excel report — eliminating the need for manual reporting.

## Business Problem

Sales and operations teams often spend hours each week manually compiling data from spreadsheets, calculating KPIs, and formatting reports. This pipeline automates that entire process end-to-end, producing a consistent, audit-ready report in seconds.

## What It Does

- **Extracts** raw transactional sales data from CSV
- **Validates & cleans** the data — handles nulls, duplicates, and invalid entries, logging all issues found
- **Transforms** the data into six business-ready summary views
- **Loads** the output into a formatted Excel workbook with styling, charts, and conditional highlights

## Report Output (6 Sheets)

| Sheet | Contents |
|---|---|
| Executive Summary | Top-line KPIs: total revenue, return rate, avg order value |
| Regional Analysis | Net revenue, units sold, and return rate by region + bar chart |
| Product Performance | Revenue and margin breakdown by product line |
| Rep Leaderboard | Sales rep ranking by net revenue with top performer highlighted |
| Monthly Trend | Month-on-month revenue growth with MoM % change |
| Channel Breakdown | Revenue split across sales channels |

## Tech Stack

- Python 3.x
- pandas — data manipulation and aggregation
- openpyxl — Excel report generation and formatting
- numpy — numerical operations
- logging — structured pipeline audit trail

## How to Run

```bash
pip install -r requirements.txt
python pipeline.py
```

The report is saved automatically to the `reports/` folder with a timestamp.

## Skills Demonstrated

- ETL pipeline design and implementation
- Data quality validation with structured logging
- KPI definition and business metric computation
- Automated report generation with professional formatting
- Clean, modular, well-documented Python code
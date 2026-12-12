# Excel Personal Budget Planner
> A formula-driven monthly budget tracker with category dashboard and a PMT-based EMI calculator (Excel).

## Overview
A practical household-finance workbook: log every transaction once on the Transactions sheet, and the Dashboard summarises spend by category with SUMIF, computes savings and savings rate, while the EMI_Calculator answers "what will this loan actually cost?" with the PMT function. Built to be edited, not just viewed.

## Business Questions
1. Where does the money actually go, category by category?
2. What is the monthly savings rate?
3. What EMI and total interest does a loan imply?

## Dataset
Sample 3-month transactions (Jan–Mar 2025) generated for portfolio purposes (`data/sample_transactions.csv`, mirrored into the workbook by `build_excel.py`). Replace them with your own entries — formulas adapt automatically.

## Tools Used
Microsoft Excel / LibreOffice Calc formulas (SUMIF, PMT), openpyxl (Python) to build the workbook.

## Key Findings
- Sample Jan–Mar 2025: income ₹0.02 Cr, expenses ₹0.02 Cr, savings ₹0.01 Cr — a savings rate of 24.8%.
- Rent + loan EMI are the two fixed blocks (₹30,500/month here) — the Dashboard SUMIF table separates fixed blocks from variable spends (food, travel, shopping) so cuts target the right place.
- The EMI sheet uses Excel PMT: change loan/rate/tenure and EMI, total interest and total payable update instantly.
- Everything is formula-driven — add transactions and the Dashboard totals, savings and savings rate recalculate automatically.

## SQL Approach
- No SQL — this project demonstrates Excel modelling: structured transaction log + SUMIF dashboard + PMT loan maths. The Python builder (`build_excel.py`) is included so the workbook is reproducible.

## Repository Structure
- `README.md` — this file
- `budget_planner.xlsx` — the workbook: README + Transactions + Dashboard + EMI_Calculator
- `build_excel.py` — rebuilds the workbook from data/sample_transactions.csv
- `data/sample_transactions.csv` — sample Jan–Mar 2025 transactions

## How to Run
Open `budget_planner.xlsx` in Excel/LibreOffice. To rebuild: `pip install openpyxl && python3 build_excel.py`.

## Recommendations
1. Review the Dashboard at month-end: if savings rate drops below your target, cut variable categories first (Dining/Shopping/Entertainment), not fixed blocks.
2. Use the EMI calculator before signing any loan — total interest over 5 years often surprises.
3. Add a "Goal" column if you want to track a savings target month by month.

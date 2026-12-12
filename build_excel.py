#!/usr/bin/env python3
"""Build budget_planner.xlsx from data/sample_transactions.csv (openpyxl)."""
import csv
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent
rows = list(csv.DictReader(open(ROOT / 'data' / 'sample_transactions.csv', encoding='utf-8')))
wb = Workbook()
hdr_fill = PatternFill('solid', fgColor='1F4E79'); hdr_font = Font(bold=True, color='FFFFFF')
def style_header(ws, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=1, column=c); cell.fill = hdr_fill; cell.font = hdr_font
    ws.freeze_panes = 'A2'

ws0 = wb.active; ws0.title = 'README'
for i, line in enumerate(['Personal Budget Planner', '', 'Sheets:', '1) Transactions - every income/expense entry (edit freely, formulas pick it up)',
                        '2) Dashboard - category totals via SUMIF, savings and savings rate', '3) EMI_Calculator - PMT-based loan EMI',
                        '', 'Tip: add rows at the bottom of Transactions and extend category names exactly as on Dashboard.'], 1):
    ws0.cell(row=i, column=1, value=line)
ws0.column_dimensions['A'].width = 95

ws = wb.create_sheet('Transactions')
headers = ['Date', 'Category', 'Subcategory', 'Type', 'Amount (INR)', 'Payment Mode', 'Notes']
ws.append(headers); style_header(ws, len(headers))
for r in rows:
    ws.append([r['date'], r['category'], r['subcategory'], r['type'], int(r['amount_inr']), r['payment_mode'], r['notes']])
for col, w in zip('ABCDEFG', [12, 18, 18, 12, 16, 14, 26]): ws.column_dimensions[col].width = w
for row in ws.iter_rows(min_row=2, max_col=5):
    row[4].number_format = '#,##0'

dash = wb.create_sheet('Dashboard')
dash['A1'] = 'Category'; dash['B1'] = 'Total Spent (INR)'
for c in ('A1', 'B1'):
    dash[c].fill = hdr_fill; dash[c].font = hdr_font
cats = ['Rent','Groceries','Utilities','Travel','Dining','Shopping','EMI','Entertainment','Healthcare','Subscriptions']
for i, cat in enumerate(cats, 2):
    dash.cell(row=i, column=1, value=cat)
    dash.cell(row=i, column=2, value=f'=SUMIF(Transactions!$B:$B,$A{i},Transactions!$E:$E)').number_format = '#,##0'
r0 = len(cats) + 3
dash.cell(row=r0, column=1, value='Total Income').font = Font(bold=True)
dash.cell(row=r0, column=2, value='=SUMIF(Transactions!$D:$D,"Income",Transactions!$E:$E)').number_format = '#,##0'
dash.cell(row=r0 + 1, column=1, value='Total Expenses').font = Font(bold=True)
dash.cell(row=r0 + 1, column=2, value='=SUMIF(Transactions!$D:$D,"Expense",Transactions!$E:$E)').number_format = '#,##0'
dash.cell(row=r0 + 2, column=1, value='Savings (Income - Expenses)').font = Font(bold=True)
dash.cell(row=r0 + 2, column=2, value=f'=B{r0}-B{r0+1}').number_format = '#,##0'
dash.cell(row=r0 + 3, column=1, value='Savings Rate').font = Font(bold=True)
c = dash.cell(row=r0 + 3, column=2, value=f'=IF(B{r0}=0,0,B{r0+2}/B{r0})'); c.number_format = '0.0%'
dash.column_dimensions['A'].width = 30; dash.column_dimensions['B'].width = 24

emi = wb.create_sheet('EMI_Calculator')
emi['A1'] = 'Loan Amount (INR)'; emi['B1'] = 500000
emi['A2'] = 'Annual Interest Rate (%)'; emi['B2'] = 9.5
emi['A3'] = 'Tenure (Years)'; emi['B3'] = 5
emi['A5'] = 'Monthly EMI (INR)'; emi['B5'] = '=-PMT(B2/12,B3*12,B1)'
emi['A6'] = 'Total Interest (INR)'; emi['B6'] = '=B5*B3*12-B1'
emi['A7'] = 'Total Payable (INR)'; emi['B7'] = '=B5*B3*12'
for cell in ('B1', 'B5', 'B6', 'B7'): emi[cell].number_format = '#,##0'
for cell in ('A5', 'B5'): emi[cell].font = Font(bold=True)
emi.column_dimensions['A'].width = 26; emi.column_dimensions['B'].width = 20
wb.save(ROOT / 'budget_planner.xlsx')
print('budget_planner.xlsx written')

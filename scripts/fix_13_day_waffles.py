from pathlib import Path
import shutil
import re
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
IN_XLSX = ROOT / 'output' / 'all_days.xlsx'
BAK_XLSX = ROOT / 'output' / 'all_days.bak.xlsx'

TARGET_SHEET = '13 день'
TARGET_SUBSTR = 'вафл'

if not IN_XLSX.exists():
    print('ERROR: file not found:', IN_XLSX)
    raise SystemExit(1)

# create backup if not exists
if not BAK_XLSX.exists():
    shutil.copy2(IN_XLSX, BAK_XLSX)
    print('Backup created at', BAK_XLSX)
else:
    print('Backup already exists at', BAK_XLSX)

wb = load_workbook(IN_XLSX)
if TARGET_SHEET not in wb.sheetnames:
    # try find sheet that starts with 13
    candidates = [n for n in wb.sheetnames if n.startswith('13')]
    if candidates:
        sheet = wb[candidates[0]]
        print('Using sheet', candidates[0])
    else:
        print('ERROR: sheet for 13 day not found. Available:', wb.sheetnames)
        raise SystemExit(2)
else:
    sheet = wb[TARGET_SHEET]

# detect header columns similar to previous script
headers = {}
first_row = list(sheet.iter_rows(min_row=1, max_row=1, values_only=True))[0]
for idx, cell in enumerate(first_row):
    hdr = (cell or '').lower()
    if 'издел' in hdr:
        headers['product'] = idx + 1
    if 'выход' in hdr:
        # try to detect which age-range by digits
        digits = ''.join(re.findall(r"\d+", hdr))
        if digits == '13':
            headers['v13'] = idx + 1
        elif digits == '37':
            headers['v37'] = idx + 1
        else:
            headers.setdefault('v_others', []).append(idx + 1)

if 'product' not in headers:
    for idx, cell in enumerate(first_row):
        if cell and 'изде' in str(cell).lower():
            headers['product'] = idx + 1
            break

if 'v13' not in headers and 'v_others' in headers and len(headers['v_others']) >= 1:
    headers['v13'] = headers['v_others'][0]
if 'v37' not in headers and 'v_others' in headers and len(headers['v_others']) >= 2:
    headers['v37'] = headers['v_others'][1]

if 'product' not in headers or 'v13' not in headers or 'v37' not in headers:
    print('ERROR: could not determine required columns. Detected:', headers)
    raise SystemExit(3)

prod_col = headers['product']
v1_col = headers['v13']
v2_col = headers['v37']

moved = []
for row in sheet.iter_rows(min_row=2):
    prod_val = row[prod_col - 1].value
    if not prod_val:
        continue
    if TARGET_SUBSTR in str(prod_val).lower():
        v1_cell = row[v1_col - 1]
        v2_cell = row[v2_col - 1]
        if v1_cell.value is not None and str(v1_cell.value).strip() != '':
            v2_cell.value = v1_cell.value
            v1_cell.value = None
            moved.append((prod_val, v2_cell.value))

if not moved:
    print('No matching wafles rows found or nothing to move')
else:
    print('Moved for rows:')
    for k,v in moved:
        print('-', k, '->', v)
    wb.save(IN_XLSX)
    print('Saved updated workbook:', IN_XLSX)

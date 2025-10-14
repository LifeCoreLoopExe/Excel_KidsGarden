from pathlib import Path
import shutil
import re
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
IN_XLSX = ROOT / 'output' / 'all_days.xlsx'
BAK_XLSX = ROOT / 'output' / 'all_days.bak.xlsx'

TARGET_SHEET_PREFIX = '10'
TARGET_PRODUCT = 'пудинг из творога с яблоком'

if not IN_XLSX.exists():
    print('ERROR: file not found:', IN_XLSX)
    raise SystemExit(1)

shutil.copy2(IN_XLSX, BAK_XLSX)
print('Backup created at', BAK_XLSX)

wb = load_workbook(IN_XLSX)
# find sheet
sheet = None
for name in wb.sheetnames:
    if name == '10 день' or name.startswith(TARGET_SHEET_PREFIX):
        sheet = wb[name]
        break

if sheet is None:
    print('ERROR: sheet for 10 day not found. Available sheets:', wb.sheetnames)
    raise SystemExit(2)

# find header row (assume first row)
headers = {}
for idx, cell in enumerate(list(sheet.iter_rows(min_row=1, max_row=1, values_only=True))[0]):
    hdr = cell or ''
    hdr_low = str(hdr).lower()
    # normalize for matching
    digits = ''.join(re.findall(r"\d+", hdr_low))
    if 'издел' in hdr_low:
        headers['product'] = idx + 1
    if 'выход' in hdr_low:
        if digits == '13':
            headers['v13'] = idx + 1
        elif digits == '37':
            headers['v37'] = idx + 1
        else:
            # if no digits, try to assign by first/second occurrence
            headers.setdefault('v_others', []).append(idx + 1)

# fallback mapping if explicit headers not found
if 'product' not in headers:
    # try find a header that contains 'изде' partially
    for idx, cell in enumerate(list(sheet.iter_rows(min_row=1, max_row=1, values_only=True))[0]):
        if cell and 'изде' in str(cell).lower():
            headers['product'] = idx + 1
            break

# map v13 and v37 via v_others if needed
if 'v13' not in headers and 'v_others' in headers and len(headers['v_others']) >= 1:
    headers['v13'] = headers['v_others'][0]
if 'v37' not in headers and 'v_others' in headers and len(headers['v_others']) >= 2:
    headers['v37'] = headers['v_others'][1]

if 'product' not in headers or 'v13' not in headers or 'v37' not in headers:
    print('ERROR: could not determine required columns. Detected headers mapping:', headers)
    raise SystemExit(3)

prod_col = headers['product']
v1_col = headers['v13']
v2_col = headers['v37']

found = False
for row in sheet.iter_rows(min_row=2):
    prod_cell = row[prod_col - 1]
    val = prod_cell.value
    if not val:
        continue
    if str(val).strip().lower() == TARGET_PRODUCT:
        v1_cell = row[v1_col - 1]
        v2_cell = row[v2_col - 1]
        # check if v1 contains 170 (accept numeric or string, with comma/space)
        v1_raw = v1_cell.value
        def normalize_num(x):
            if x is None:
                return None
            s = str(x).strip().replace(' ', '').replace('\xa0','').replace(',', '.')
            try:
                return float(s)
            except:
                return None
        n = normalize_num(v1_raw)
        if n == 170.0:
            # move
            v2_cell.value = v1_cell.value
            v1_cell.value = None
            print('Moved value 170 from col', v1_col, 'to', v2_col, 'for product', val)
            found = True
            break
        else:
            print('Product found but v1 value is not 170, it is:', v1_raw)
            found = True
            break

if not found:
    print('Product not found on sheet', sheet.title)
    raise SystemExit(4)

wb.save(IN_XLSX)
print('Saved updated workbook:', IN_XLSX)

# print the row for confirmation
for row in sheet.iter_rows(min_row=2):
    val = row[prod_col - 1].value
    if val and str(val).strip().lower() == TARGET_PRODUCT:
        out = {
            'Изделие': val,
            'Выход (1-3 лет)': row[v1_col - 1].value,
            'Выход (3-7 лет)': row[v2_col - 1].value
        }
        print('Result row:', out)
        break

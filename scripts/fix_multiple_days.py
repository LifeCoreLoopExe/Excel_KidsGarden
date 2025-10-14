from pathlib import Path
import shutil
import re
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
IN_XLSX = ROOT / 'output' / 'all_days.xlsx'
BAK_XLSX = ROOT / 'output' / 'all_days.bak.xlsx'

tasks = [
    {'sheet': '10 день', 'match': 'пудинг из творога с яблоком', 'only_if': 170},
    {'sheet': '13 день', 'match': 'вафл', 'only_if': None},
    {'sheet': '14 день', 'match': 'кекс', 'only_if': None},
]

if not IN_XLSX.exists():
    print('ERROR: file not found:', IN_XLSX)
    raise SystemExit(1)

# backup
if not BAK_XLSX.exists():
    shutil.copy2(IN_XLSX, BAK_XLSX)
    print('Backup created at', BAK_XLSX)
else:
    print('Backup already exists at', BAK_XLSX)

wb = load_workbook(IN_XLSX)
summary = []

for task in tasks:
    sheet_name = task['sheet']
    match = task['match']
    only_if = task.get('only_if')

    # find sheet
    if sheet_name in wb.sheetnames:
        sheet = wb[sheet_name]
    else:
        candidates = [n for n in wb.sheetnames if n.startswith(sheet_name.split()[0])]
        if candidates:
            sheet = wb[candidates[0]]
            print(f"Using sheet {candidates[0]} for task {sheet_name}")
        else:
            summary.append((sheet_name, 'sheet_not_found'))
            continue

    # detect columns
    headers = {}
    first_row = list(sheet.iter_rows(min_row=1, max_row=1, values_only=True))[0]
    for idx, cell in enumerate(first_row):
        hdr = (cell or '').lower()
        if 'издел' in hdr:
            headers['product'] = idx + 1
        if 'выход' in hdr:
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
        summary.append((sheet.title, 'cols_not_found', headers))
        continue

    prod_col = headers['product']
    v1_col = headers['v13']
    v2_col = headers['v37']

    moved = []
    for row in sheet.iter_rows(min_row=2):
        prod_val = row[prod_col - 1].value
        if not prod_val:
            continue
        if match in str(prod_val).lower():
            v1_cell = row[v1_col - 1]
            v2_cell = row[v2_col - 1]
            if v1_cell.value is None or str(v1_cell.value).strip() == '':
                continue
            # normalize number if needed
            def norm(x):
                try:
                    s = str(x).strip().replace(' ', '').replace('\xa0','').replace(',', '.')
                    return float(s)
                except:
                    return None
            n = norm(v1_cell.value)
            if only_if is not None:
                if n != float(only_if):
                    continue
            v2_cell.value = v1_cell.value
            v1_cell.value = None
            moved.append((prod_val, v2_cell.value))
    if moved:
        summary.append((sheet.title, 'moved', moved))
    else:
        summary.append((sheet.title, 'nothing_moved'))

# save workbook if any moved
if any(s[1] == 'moved' for s in summary):
    wb.save(IN_XLSX)
    print('Saved updated workbook:', IN_XLSX)

print('Summary:')
for s in summary:
    print(s)

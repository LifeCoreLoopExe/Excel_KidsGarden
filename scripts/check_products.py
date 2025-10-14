from pathlib import Path
from openpyxl import load_workbook
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
XLSX = ROOT / 'output' / 'all_days.xlsx'
PROV = 'ПРОВЕРКА'

products = [
    ('4 день', 'салат из отварных овощей'),
    ('10 день', 'пудинг из творога с яблоком')
]

if not XLSX.exists():
    print('File not found:', XLSX)
    raise SystemExit(1)

wb = load_workbook(XLSX, data_only=True)
print('Sheets:', wb.sheetnames)

# load PROVERKA if exists
prov_df = None
if PROV in wb.sheetnames:
    prov_df = pd.read_excel(XLSX, sheet_name=PROV)

for sheet_name, prod_sub in products:
    print('\n=== Checking', sheet_name, 'for', prod_sub, '===')
    # find sheet
    sheet = None
    if sheet_name in wb.sheetnames:
        sheet = wb[sheet_name]
    else:
        # try numeric prefix match
        candidates = [n for n in wb.sheetnames if n.startswith(sheet_name.split()[0])]
        if candidates:
            sheet = wb[candidates[0]]
            sheet_name = candidates[0]
    if sheet is None:
        print('Sheet not found for', sheet_name)
        continue
    # read first 200 rows as pandas for convenience
    try:
        df = pd.read_excel(XLSX, sheet_name=sheet_name)
    except Exception as e:
        print('Failed to read sheet', sheet_name, e)
        continue
    # search product case-insensitive substring
    matches = df[df[df.columns[0]].astype(str).str.lower().str.contains(prod_sub.lower(), na=False)]
    if matches.empty:
        print('Product not found on sheet', sheet_name)
    else:
        for idx, row in matches.iterrows():
            v1 = row.get('Выход (1-3 лет)', '') if 'Выход (1-3 лет)' in df.columns else ''
            v2 = row.get('Выход (3-7 лет)', '') if 'Выход (3-7 лет)' in df.columns else ''
            src = row.get('Источник строки', '') if 'Источник строки' in df.columns else ''
            print('Row', idx+2, '->', row[df.columns[0]], '\n  v1=', v1, 'v2=', v2, '\n  src=', src)
            # check PROV suggestions
            if prov_df is not None:
                prov_matches = prov_df[prov_df['Изделие'].astype(str).str.lower().str.contains(prod_sub.lower(), na=False)]
                if not prov_matches.empty:
                    print('  PROV entries:')
                    for _, prow in prov_matches.iterrows():
                        print('   ', dict(prow))
                else:
                    print('  No PROV entries for this product')

print('\nDone')

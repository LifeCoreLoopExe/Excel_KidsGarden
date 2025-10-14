from pathlib import Path
import shutil
import pandas as pd
from openpyxl import load_workbook
import datetime

ROOT = Path(__file__).resolve().parents[1]
XLSX = ROOT / 'output' / 'all_days.xlsx'
PROV = 'ПРОВЕРКА'

if not XLSX.exists():
    print('File not found:', XLSX)
    raise SystemExit(1)

# backup
bak = XLSX.with_name(f"all_days.autofix.bak.{datetime.datetime.now().strftime('%Y%m%d%H%M%S')}.xlsx")
shutil.copy2(XLSX, bak)
print('Backup created at', bak)

# load PROV
prov_df = None
wb = load_workbook(XLSX)
if PROV in wb.sheetnames:
    prov_df = pd.read_excel(XLSX, sheet_name=PROV)
else:
    print('PROV sheet not found; cannot proceed automatically')
    raise SystemExit(2)

# helper to parse Parsed_nums into list
def parse_parsed_nums(s):
    if pd.isna(s) or s is None:
        return []
    return [t for t in str(s).split(';') if t.strip()]

# plan fixes for two products
fixes = []
# 4 день - salad
mask4 = (prov_df['Лист'] == '4 день') & prov_df['Изделие'].astype(str).str.lower().str.contains('салат из отварных', na=False)
rows4 = prov_df[mask4]
if not rows4.empty:
    r = rows4.iloc[0]
    suggested = r.get('Suggested_V2', '')
    if pd.isna(suggested) or suggested == '' or str(suggested).lower()=='nan':
        nums = parse_parsed_nums(r.get('Parsed_nums',''))
        # choose first value after two equals that differs
        if len(nums) >= 3:
            base = nums[0]
            sel = None
            for candidate in nums[2:]:
                if candidate != '' and candidate != base:
                    sel = candidate
                    break
            suggested = sel
    if suggested:
        fixes.append({'sheet': '4 день', 'product_sub': 'салат из отварных', 'set_v1': None, 'set_v2': suggested, 'note': 'user requested / inferred'})

# 10 день - pudding: move 170 from v1 to v2
mask10 = (prov_df['Лист'] == '10 день') & prov_df['Изделие'].astype(str).str.lower().str.contains('пудинг из творога с яблоком', na=False)
rows10 = prov_df[mask10]
if not rows10.empty:
    r = rows10.iloc[0]
    nums = parse_parsed_nums(r.get('Parsed_nums',''))
    suggested = r.get('Suggested_V2', '')
    # user explicitly wants 170 in v2; if suggested empty but v1 exists, move v1 to v2
    fixes.append({'sheet': '10 день', 'product_sub': 'пудинг из творога с яблоком', 'set_v1': '', 'set_v2': suggested if (not pd.isna(suggested) and suggested!='') else (nums[0] if nums else None), 'note': 'user requested move to v2'})

if not fixes:
    print('No automatic fixes determined from PROV for targets')
    raise SystemExit(0)

print('Planned fixes:')
for f in fixes:
    print(f)

# apply fixes using pandas + ExcelWriter replace sheet
for f in fixes:
    sheet = f['sheet']
    product_sub = f['product_sub']
    set_v1 = f['set_v1']
    set_v2 = f['set_v2']
    if sheet not in wb.sheetnames:
        print('Sheet not found:', sheet)
        continue
    df = pd.read_excel(XLSX, sheet_name=sheet)
    prod_col = df.columns[0]
    changed = 0
    for idx, row in df.iterrows():
        pname = str(row[prod_col]) if pd.notna(row[prod_col]) else ''
        if product_sub.lower() in pname.lower():
            if set_v1 is not None:
                df.at[idx, 'Выход (1-3 лет)'] = set_v1
            if set_v2 is not None and set_v2 != '' and str(set_v2).lower()!='nan':
                df.at[idx, 'Выход (3-7 лет)'] = set_v2
            changed += 1
            print(f'Applied fix on sheet {sheet}, row {idx+2}: set v1={set_v1} v2={set_v2}')
    if changed:
        with pd.ExcelWriter(XLSX, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            df.to_excel(writer, sheet_name=sheet, index=False)
    else:
        print('No matching product rows found on sheet', sheet)

print('Done applying fixes. Backup at', bak)

# Clean up backup files - keep only the latest one
backup_pattern = XLSX.parent / 'all_days.autofix.bak.*.xlsx'
backup_files = sorted(XLSX.parent.glob('all_days.autofix.bak.*.xlsx'))
if len(backup_files) > 1:
    for old_backup in backup_files[:-1]:
        old_backup.unlink()
        print('Removed old backup:', old_backup.name)

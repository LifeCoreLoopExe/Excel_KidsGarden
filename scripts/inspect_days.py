from pathlib import Path
import shutil
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
XLSX = ROOT / 'output' / 'all_days.xlsx'
BAK = ROOT / 'output' / 'all_days.bak.xlsx'
TARGET_SHEETS = ['10 день', '13 день', '14 день']

if XLSX.exists():
    # create backup if not exists
    if not BAK.exists():
        shutil.copy2(XLSX, BAK)
        print('Backup created at', BAK)
    else:
        print('Backup already exists at', BAK)
else:
    print('File not found:', XLSX)
    raise SystemExit(1)

wb = pd.ExcelFile(XLSX)
print('Sheets in workbook:', wb.sheet_names)

for s in TARGET_SHEETS:
    if s in wb.sheet_names:
        df = pd.read_excel(wb, sheet_name=s)
        print('\n=== Sheet:', s, 'rows:', len(df), 'columns:', list(df.columns), '===')
        # show first 30 rows
        show = df.head(30)
        # print relevant columns if present
        cols = [c for c in ['Изделие', 'Выход (1-3 лет)', 'Выход (3-7 лет)', df.columns[0]] if c in show.columns]
        if not cols:
            cols = show.columns[:5]
        print(show[cols].to_string(index=False))
    else:
        print('\nSheet not found:', s)

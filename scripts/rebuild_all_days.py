from pathlib import Path
import shutil
import importlib
import sys

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / 'output' / 'all_days.xlsx'
BAK = ROOT / 'output' / 'all_days.bak.xlsx'

# backup
if OUT.exists():
    shutil.copy2(OUT, BAK)
    print('Backup created at', BAK)
else:
    print('No existing all_days.xlsx to backup')

# run aggregator
try:
    from collect_all_days import main as collect_main
    collect_main()
except Exception as e:
    print('Error running aggregator:', e)
    raise

# quick check: print rows for 10/13/14 day
from openpyxl import load_workbook
wb = load_workbook(OUT)
for name in ['10 день','13 день','14 день']:
    if name in wb.sheetnames:
        ws = wb[name]
        # print header + first data row
        rows = list(ws.iter_rows(min_row=1, max_row=5, values_only=True))
        print('---', name, '---')
        for r in rows:
            print(r)
    else:
        # try startswith
        found = [n for n in wb.sheetnames if n.startswith(name.split()[0])]
        if found:
            ws = wb[found[0]]
            rows = list(ws.iter_rows(min_row=1, max_row=5, values_only=True))
            print('---', found[0], '---')
            for r in rows:
                print(r)
        else:
            print('Sheet not found for', name)
print('Done')

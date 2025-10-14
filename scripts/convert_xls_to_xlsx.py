try:
    import xlwings as xw
except ImportError:
    print('xlwings not installed. Installing...')
    import subprocess
    subprocess.check_call(['pip', 'install', 'xlwings'])
    import xlwings as xw

from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
MENU_FOLDER = ROOT / 'МЕНЮ требование'
OUTPUT_FOLDER = ROOT / 'output'

# Find all XLS files
xls_files = list(MENU_FOLDER.glob('*.XLS'))

app = xw.App(visible=False)

for xls_file in xls_files:
    if xls_file.name.endswith('.bak'):
        continue
    
    print(f'Converting {xls_file.name}...')
    
    try:
        # Open XLS file
        wb = app.books.open(str(xls_file))
        
        # Save as XLSX
        xlsx_name = xls_file.stem + '.xlsx'
        xlsx_path = OUTPUT_FOLDER / xlsx_name
        
        wb.save(str(xlsx_path))
        wb.close()
        print(f'  Created {xlsx_name}')
        
    except Exception as e:
        print(f'Error converting {xls_file.name}: {e}')
        try:
            wb.close()
        except:
            pass

app.quit()
print('Done converting XLS to XLSX')
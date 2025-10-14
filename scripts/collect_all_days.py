from pathlib import Path
import pandas as pd
from docx import Document
from openpyxl.utils import get_column_letter
from openpyxl import load_workbook

from extract_from_word import parse_docx_file

ROOT = Path(__file__).resolve().parents[1]
DOCS = ROOT / 'Вордовские_документы'
OUT = ROOT / 'output' / 'all_days.xlsx'


def auto_width(ws):
    # set column widths based on max length in column
    for col in ws.columns:
        max_length = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                val = str(cell.value) if cell.value is not None else ''
                if len(val) > max_length:
                    max_length = len(val)
            except:
                pass
        adjusted_width = (max_length + 2)
        ws.column_dimensions[col_letter].width = adjusted_width


def main():
    out_path = OUT
    # ensure output directory exists
    out_path.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(out_path, engine='openpyxl') as writer:
        # collect .docx files but skip temporary Office lock files that start with '~$'
        files = [p for p in DOCS.glob('*.docx') if not p.name.startswith('~$')]

        def numeric_key(p: Path):
            # try to extract leading number from stem (e.g. '1 день' -> 1)
            stem = p.stem
            parts = stem.split()
            try:
                return int(parts[0])
            except Exception:
                return float('inf')

        files = sorted(files, key=numeric_key)
        if not files:
            print('No docx files found in', DOCS)
            return

        for f in files:
            print('Processing', f.name)
            try:
                cards = parse_docx_file(f)
            except Exception as e:
                print(f"Skipping {f.name} due to error: {e}")
                continue
            df = pd.DataFrame([{
                'Изделие': name,
                'Выход (1-3 лет)': v1,
                'Выход (3-7 лет)': v2,
                'Источник строки': src
            } for name, v1, v2, src in cards])
            sheet_name = f.stem[:31]  # Excel sheet name limit
            df.to_excel(writer, sheet_name=sheet_name, index=False)

        # writer context ends here and workbook is written

    # format widths
    wb = load_workbook(out_path)
    for sheet in wb.sheetnames:
        ws = wb[sheet]
        auto_width(ws)
    wb.save(out_path)
    print('Wrote', out_path)
    
    # Create JSON file
    import json
    json_path = out_path.with_suffix('.json')
    json_data = {}
    
    for f in files:
        try:
            cards = parse_docx_file(f)
            day_key = f.stem
            json_data[day_key] = {}
            
            for idx, (name, v1, v2, src) in enumerate(cards, 1):
                json_data[day_key][name] = {
                    'v1': v1,
                    'v2': v2,
                    'source': src,
                    'row_index': idx
                }
        except Exception:
            continue
    
    if json_data:
        with open(json_path, 'w', encoding='utf-8') as f:
            json.dump(json_data, f, ensure_ascii=False, indent=2)
        print('Wrote', json_path)


if __name__ == '__main__':
    main()

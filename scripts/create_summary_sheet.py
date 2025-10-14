from pathlib import Path
import re
import pandas as pd
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
XLSX = ROOT / 'output' / 'all_days.xlsx'
SUMMARY_SHEET = 'ПРОВЕРКА'

num_re = re.compile(r"\d+[\.,]?\d*")

if not XLSX.exists():
    print('File not found:', XLSX)
    raise SystemExit(1)

wb = load_workbook(XLSX)
all_issues = []

for sheet in wb.sheetnames:
    if sheet == SUMMARY_SHEET:
        continue
    try:
        df = pd.read_excel(XLSX, sheet_name=sheet)
    except Exception as e:
        print('Failed to read sheet', sheet, e)
        continue
    # normalize column names to find needed columns
    cols = {c.lower(): c for c in df.columns}
    # heuristics
    prod_col = None
    v1_col = None
    v2_col = None
    src_col = None
    for k, v in cols.items():
        if 'издел' in k:
            prod_col = v
        if 'выход' in k and '1' in k:
            v1_col = v
        if 'выход' in k and '3' in k and '7' in k:
            v2_col = v
        if 'источ' in k or 'стр' in k:
            src_col = v
    # fallback attempts
    if v1_col is None:
        # choose first column containing 'выход'
        for k, v in cols.items():
            if 'выход' in k:
                if v1_col is None:
                    v1_col = v
                elif v2_col is None:
                    v2_col = v
    if v2_col is None and v1_col is not None:
        # pick another 'выход' if exists
        for k, v in cols.items():
            if 'выход' in k and v != v1_col:
                v2_col = v
    if src_col is None:
        for k, v in cols.items():
            if 'источ' in k or 'стр' in k or 'source' in k:
                src_col = v
    if prod_col is None:
        # attempt first column as product
        prod_col = df.columns[0]

    for idx, row in df.iterrows():
        prod = row.get(prod_col, '')
        v1 = row.get(v1_col, '') if v1_col in df.columns else ''
        v2 = row.get(v2_col, '') if v2_col in df.columns else ''
        src = row.get(src_col, '') if src_col in df.columns else ''
        src_s = str(src) if pd.notna(src) else ''
        # --- Normalization helpers ------------------------------------------------
        def norm_token(s):
            if s is None:
                return ''
            # remove NBSP and regular spaces around and inside (but keep decimal dot)
            t = str(s).replace('\xa0', ' ').strip()
            # collapse multiple spaces
            t = ' '.join(t.split())
            return t

        def normalize_number_token(s):
            if not s:
                return ''
            t = norm_token(s)
            # replace comma with dot and remove spaces
            t = t.replace(',', '.').replace(' ', '')
            # keep only digits and dot and possible leading minus
            m = re.search(r"-?\d+(?:\.\d+)?", t)
            return m.group(0) if m else ''

        # extract raw tokens: for tables keep empty cells as '' to detect shifts
        raw_cells = [c for c in src_s.split('|')] if '|' in src_s else []
        raw_tokens = []
        if raw_cells:
            # preserve order and empties
            for c in raw_cells:
                raw_tokens.append(c)
        else:
            # text mode: take numeric tokens after the word 'выход'
            parts = re.split(r"выход", src_s, flags=re.IGNORECASE, maxsplit=1)
            tail = parts[1] if len(parts) > 1 else src_s
            # split by non-digit groups but keep order
            raw_tokens = num_re.findall(tail)

        # build numeric tokens preserving empties for table cells
        numeric_tokens = []
        if raw_cells:
            for c in raw_cells:
                normalized = normalize_number_token(c)
                numeric_tokens.append(normalized)
        else:
            numeric_tokens = [normalize_number_token(x) for x in raw_tokens]

        # normalize current v1/v2
        v1s = normalize_number_token(v1) if not pd.isna(v1) else ''
        v2s = normalize_number_token(v2) if not pd.isna(v2) else ''

        issue = ''
        suggested_v2 = ''
        suggested_reason = ''

        # Utility: first N non-empty numeric tokens
        def first_nonempty(tokens, n=2):
            res = [t for t in tokens if t != '']
            return res[:n]

        nonempty = first_nonempty(numeric_tokens, n=10)

        # CASE A: v2 missing
        if v2s == '' or v2s.lower() == 'nan':
            issue = 'missing_v2'
            if len(nonempty) >= 2:
                suggested_v2 = nonempty[1]
                suggested_reason = 'second_nonempty_token'
            elif len(nonempty) == 1:
                suggested_v2 = nonempty[0]
                suggested_reason = 'only_one_token_found'

        # CASE B: v1 equals v2 (after normalization)
        elif v1s != '' and v1s == v2s:
            # if there are tokens, try to find first that differs
            source_tokens = numeric_tokens if any(numeric_tokens) else nonempty
            # if first two tokens equal, find later differing
            if len(source_tokens) >= 3 and source_tokens[0] == source_tokens[1]:
                for cand in source_tokens[2:]:
                    if cand != '' and cand != source_tokens[0]:
                        suggested_v2 = cand
                        suggested_reason = 'later_differing_token'
                        break
                issue = 'v1_eq_v2_but_later_diff' if suggested_v2 else 'v1_eq_v2'
            else:
                issue = 'v1_eq_v2'

        # CASE C: shifted cells (numeric values start from cell index >=2)
        else:
            if raw_cells:
                # find index of first numeric-like cell
                idxs = [i for i, c in enumerate(numeric_tokens) if c != '']
                if idxs and idxs[0] >= 2:
                    issue = 'shifted_cells'
                    ne = first_nonempty(numeric_tokens, 2)
                    if len(ne) >= 2:
                        suggested_v2 = ne[1]
                        suggested_reason = 'shifted_first_two'
                    elif len(ne) == 1:
                        suggested_v2 = ne[0]
                        suggested_reason = 'shifted_one_token'
        # only record non-empty issues
        if issue:
            all_issues.append({
                'Лист': sheet,
                'Row': int(idx) + 2,  # approximate excel row (header=1)
                'Изделие': prod,
                'Выход (1-3 лет)': v1s,
                'Выход (3-7 лет)': v2s,
                'Источник строки': src_s,
                'Issue': issue,
                'Parsed_nums': ';'.join(nonempty),
                'Suggested_V2': suggested_v2,
                'Suggested_Reason': suggested_reason
            })

# write summary sheet
if all_issues:
    df_out = pd.DataFrame(all_issues)
    # try using pandas to append/replace sheet
    try:
        with pd.ExcelWriter(XLSX, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            df_out.to_excel(writer, sheet_name=SUMMARY_SHEET, index=False)
        print('Wrote summary with', len(all_issues), 'issues to sheet', SUMMARY_SHEET)
    except PermissionError as e:
        # fallback: file is probably open in Excel — create a new file with summary appended
        fallback = XLSX.with_name('all_days_checked.xlsx')
        print('PermissionError writing to', XLSX, '- will save summary to', fallback)
        # ensure workbook in memory has no old summary
        if SUMMARY_SHEET in wb.sheetnames:
            std = wb[SUMMARY_SHEET]
            wb.remove(std)
        # create new sheet and write headers+rows
        ws = wb.create_sheet(SUMMARY_SHEET)
        headers = list(df_out.columns)
        ws.append(headers)
        for _, r in df_out.iterrows():
            ws.append([r[h] for h in headers])
        wb.save(fallback)
        print('Wrote summary to', fallback)
else:
    print('No issues found')

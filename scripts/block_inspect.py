from pathlib import Path
from docx import Document
import re

INPUT = Path(__file__).resolve().parents[1] / 'Вордовские_документы' / '1 день.docx'

doc = Document(str(INPUT))
parts = []
for p in doc.paragraphs:
    if p.text.strip():
        parts.append(p.text.strip())
for t_idx, table in enumerate(doc.tables):
    for r_idx, row in enumerate(table.rows):
        row_text = ' | '.join(cell.text.strip() for cell in row.cells if cell.text.strip())
        if row_text:
            parts.append(row_text)

# find product headings
prod_positions = []
for i, line in enumerate(parts):
    if re.search(r"наименование\s+изделия", line, re.IGNORECASE):
        # extract name
        m = re.split(r"наименование\s+изделия[:\-–]?", line, flags=re.IGNORECASE)
        if len(m) > 1:
            name = m[1].strip()
        else:
            name = line.strip()
        prod_positions.append((i, name))

print(f'Found {len(prod_positions)} product headings:\n')
for idx, (pos, name) in enumerate(prod_positions):
    start = pos+1
    end = prod_positions[idx+1][0] if idx+1 < len(prod_positions) else len(parts)
    block = parts[start:end]
    has_vyh = any(re.search(r"выход", line, re.IGNORECASE) for line in block)
    print(f'[{idx}] pos={pos} name="{name}" has_vyh={has_vyh} block_lines={len(block)}')
    # print up to 10 lines of block
    for j, ln in enumerate(block[:10], start=1):
        preview = ln.replace('\n',' ')[:200]
        print(f'   {j}: {preview}')
    print('\n')

from pathlib import Path
from docx import Document

INPUT = Path(__file__).resolve().parents[1] / 'Вордовские_документы' / '1 день.docx'

doc = Document(str(INPUT))
lines = []
for p in doc.paragraphs:
    if p.text.strip():
        lines.append(('P', p.text.strip()))
for t_idx, table in enumerate(doc.tables):
    for r_idx, row in enumerate(table.rows):
        text = ' | '.join(cell.text.strip() for cell in row.cells if cell.text.strip())
        if text:
            lines.append((f'T{t_idx}R{r_idx}', text))

keywords = ['наименование', 'издел', 'выход', 'наим']
for idx, (tag, text) in enumerate(lines):
    low = text.lower()
    if any(k in low for k in keywords):
        print(f'[{idx}] {tag}: {text}\n')

import re
import csv
from pathlib import Path
from docx import Document
from docx.shared import Pt
import pandas as pd

INPUT = Path(__file__).resolve().parents[1] / 'Вордовские_документы' / '1 день.docx'
OUTPUT = Path(__file__).resolve().parents[1] / 'output' / '1_day_extracted.csv'
OUTPUT_DOCX = Path(__file__).resolve().parents[1] / 'output' / '1_day_extracted.docx'
OUTPUT_XLSX = Path(__file__).resolve().parents[1] / 'output' / '1_day_extracted.xlsx'


def extract_text(document):
    parts = []
    # We'll return a list of tuples (kind, meta, text) where kind is 'p' or 't'
    # meta for 'p' is paragraph index; for 't' is (table_index, row_index)
    # We must preserve original document order (paragraphs and tables interleaved).
    from docx.text.paragraph import Paragraph
    from docx.table import Table

    para_counter = 0
    table_counter = 0
    # iterate over block-level elements in document order
    for block in document.element.body:
        tag = block.tag
        if tag.endswith('}p'):
            p = Paragraph(block, document)
            text = p.text.strip()
            if text:
                parts.append(('p', para_counter, text))
            para_counter += 1
        elif tag.endswith('}tbl'):
            tbl = Table(block, document)
            for ri, row in enumerate(tbl.rows):
                row_text = ' | '.join(cell.text.strip() for cell in row.cells)
                if row_text.strip():
                    parts.append(('t', (table_counter, ri), row_text))
            table_counter += 1
    return parts


def find_products_and_outputs(parts):
    # We'll parse document by technological cards: blocks starting with 'ТЕХНОЛОГИЧЕСКАЯ КАРТА'
    product_cards = []
    # regexes
    out_re = re.compile(r"выход", re.IGNORECASE)
    num_re = re.compile(r"\d+[\.,]?\d*")

    # find indices where a tech card starts
    card_starts = []
    for idx, entry in enumerate(parts):
        kind, meta, line = entry
        if re.search(r"технологическ(ая|ая )? карта", line, re.IGNORECASE) or re.search(r"технологическая\s+карта", line, re.IGNORECASE):
            card_starts.append(idx)

    # if no explicit tech card markers, fallback to previous product-based method
    if not card_starts:
        return []

    # for each card, examine block until next card
    for ci, start_idx in enumerate(card_starts):
        end_idx = card_starts[ci + 1] if ci + 1 < len(card_starts) else len(parts)
        block = parts[start_idx:end_idx]
        # find name in block
        name = ''
        vyh_line = ''
        vyh_nums = []
        for kind, meta, line in block:
            if not name and re.search(r"наименование\s+изделия", line, re.IGNORECASE):
                m = re.split(r"наименование\s+изделия[:\-–]?", line, flags=re.IGNORECASE)
                if len(m) > 1:
                    name = m[1].strip()
                else:
                    name = re.split(r':|-', line, maxsplit=1)[-1].strip()
            # find vyhod row
            if re.search(r"выход", line, re.IGNORECASE):
                vyh_line = line

                # Helper: normalize token (comma->dot)
                def norm(x):
                    return x.replace(',', '.').strip()

                # If this part came from a table (we join cells with ' | '), prefer cell-wise parsing
                seq = []
                if '|' in line:
                    cells = [c.strip() for c in line.split('|')]
                    # find index of the cell that contains the word 'выход'
                    win_idx = None
                    for i, c in enumerate(cells):
                        if re.search(r"выход", c, re.IGNORECASE):
                            win_idx = i
                            break
                    if win_idx is not None:
                        # tokens after the 'ВЫХОД' cell
                        seq = cells[win_idx + 1:win_idx + 5]  # take up to 4 following cells
                    else:
                        # fallback: consider all cells except the first as tokens
                        seq = cells[1:5]
                    # normalize empty strings
                    seq = [s if s != '' else '' for s in seq]
                    # extract numeric-like substrings from each cell (or keep empty)
                    parsed = []
                    for s in seq:
                        if not s:
                            parsed.append('')
                        else:
                            m = num_re.findall(s)
                            parsed.append(norm(m[0]) if m else '')
                    seq_nums = parsed
                else:
                    # paragraph/text mode: extract numbers after the word 'выход'
                    parts_after = re.split(r"выход", line, flags=re.IGNORECASE, maxsplit=1)
                    tail = parts_after[1] if len(parts_after) > 1 else line
                    nums = num_re.findall(tail)
                    seq_nums = [norm(n) for n in nums]

                # mapping rules:
                v1 = ''
                v2 = ''
                # If we have positional (possibly empty) cells (table mode), seq_nums may contain empty strings
                if any(s == '' for s in seq_nums) and len(seq_nums) >= 3:
                    # Prefer rules that account for empty leading cells
                    # If first two empty but third present -> that likely corresponds to second output
                    if seq_nums[0] == '' and seq_nums[1] == '' and seq_nums[2] != '':
                        v1 = ''
                        v2 = seq_nums[2]
                    # If first present, second empty, third present -> first and second may be 1st and 2nd outputs
                    elif seq_nums[0] != '' and seq_nums[1] == '' and seq_nums[2] != '':
                        v1 = seq_nums[0]
                        v2 = seq_nums[2]
                    else:
                        # fallback - take first two non-empty
                        found = [x for x in seq_nums if x != '']
                        if len(found) >= 2:
                            v1, v2 = found[0], found[1]
                        elif len(found) == 1:
                            v1 = found[0]
                            v2 = ''
                else:
                    # no empties (or paragraph mode) - use numbers list
                    if len(seq_nums) >= 4:
                        # common case: if first two equal, but 3rd/4th differ, prefer 3rd as second output
                        if seq_nums[0] == seq_nums[1] and seq_nums[2] != '' and seq_nums[2] != seq_nums[0]:
                            v1 = seq_nums[0]
                            v2 = seq_nums[2]
                        else:
                            v1 = seq_nums[0]
                            v2 = seq_nums[1]
                    elif len(seq_nums) == 3:
                        # take first as v1, third as v2 if middle is duplicate/ambiguous
                        if seq_nums[0] == seq_nums[1] and seq_nums[2] != seq_nums[0]:
                            v1 = seq_nums[0]
                            v2 = seq_nums[2]
                        else:
                            v1 = seq_nums[0]
                            v2 = seq_nums[1]
                    elif len(seq_nums) == 2:
                        v1, v2 = seq_nums[0], seq_nums[1]
                    elif len(seq_nums) == 1:
                        v1 = seq_nums[0]
                        v2 = ''
                    else:
                        v1 = ''
                        v2 = ''

                vyh_nums = [v1, v2]
                break

        # normalize vyh_nums (already chosen according to table or text parsing rules)
        vyh_nums = [n.replace(',', '.') for n in vyh_nums]
        v1 = vyh_nums[0] if len(vyh_nums) >= 1 else ''
        v2 = vyh_nums[1] if len(vyh_nums) >= 2 else ''

        name = name.strip() if name else ''
        product_cards.append((name, v1, v2, vyh_line))

    return product_cards


def parse_docx_file(file_path):
    """Parse a .docx file and return list of cards: (name, v1, v2, source).
    file_path can be a Path or string."""
    doc = Document(str(file_path))
    parts = extract_text(doc)
    cards = find_products_and_outputs(parts)
    return cards

    # deduplicate outputs by (line,val)
    seen = set()
    clean_outputs = []
    for pos, ln, val in outputs:
        key = (ln, val)
        if key in seen:
            continue
        seen.add(key)
        # normalize decimal comma to dot and strip percent
        val_norm = val.replace(',', '.').strip()
        clean_outputs.append((pos, ln, val_norm))

    # Pair outputs to the product by comparing their parts indices
    pairs = []
    if not product_names:
        for idx, kind, meta, ln, val in outputs:
            pairs.append(('', val.replace(',', '.'), ln))
        # deduplicate
        final = []
        seen2 = set()
        for p, v, ln in pairs:
            k = (p.strip(), v.strip())
            if k in seen2:
                continue
            seen2.add(k)
            final.append((p.strip(), v.strip(), ln))
        return final

    # sort products by their parts index
    product_names.sort(key=lambda x: x[0])
    # for each product, consider outputs with index between product idx and next product idx
    for pi, kind, meta, pname in product_names:
        # determine block range
        next_idx = None
        for p2 in product_names:
            if p2[0] > pi:
                next_idx = p2[0]
                break
        start = pi + 1
        end = next_idx if next_idx is not None else len(parts)
        for out in outputs:
            out_idx, okind, ometa, oline, oval = out
            if out_idx is None:
                continue
            if out_idx >= start and out_idx < end:
                pairs.append((pname, oval.replace(',', '.'), oline))

    # deduplicate by (product, value)
    final = []
    seen2 = set()
    for p, v, ln in pairs:
        k = (p.strip(), v.strip())
        if k in seen2:
            continue
        seen2.add(k)
        final.append((p.strip(), v.strip(), ln))

    return final


if __name__ == '__main__':
    doc_obj = Document(str(INPUT))
    parts = extract_text(doc_obj)
    cards = find_products_and_outputs(parts)
    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    # write CSV with two output columns
    with open(OUTPUT, 'w', newline='', encoding='utf-8') as f:
        writer = csv.writer(f)
        writer.writerow(['Изделие','Выход (1-3 лет)','Выход (3-7 лет)','Источник строки'])
        for name, v1, v2, src in cards:
            writer.writerow([name, v1, v2, src])

    # also write to Word
    doc_out = Document()
    doc_out.add_heading('Извлеченные технологические карты — 1 день', level=2)
    table = doc_out.add_table(rows=1, cols=4)
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = 'Изделие'
    hdr_cells[1].text = 'Выход (1-3 лет)'
    hdr_cells[2].text = 'Выход (3-7 лет)'
    hdr_cells[3].text = 'Источник строки'
    for name, v1, v2, src in cards:
        row_cells = table.add_row().cells
        row_cells[0].text = str(name)
        row_cells[1].text = str(v1)
        row_cells[2].text = str(v2)
        row_cells[3].text = str(src)
    # set font size
    style = doc_out.styles['Normal']
    font = style.font
    font.name = 'Times New Roman'
    font.size = Pt(10)
    OUTPUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc_out.save(str(OUTPUT_DOCX))
    # write to Excel using pandas
    try:
        df = pd.DataFrame([{
            'Изделие': name,
            'Выход (1-3 лет)': v1,
            'Выход (3-7 лет)': v2,
            'Источник строки': src
        } for name, v1, v2, src in cards])
        df.to_excel(str(OUTPUT_XLSX), index=False)
        print(f'Wrote Excel to {OUTPUT_XLSX}')
    except Exception as e:
        print('Excel export failed:', e)
    print(f'Wrote {len(cards)} cards to {OUTPUT} and {OUTPUT_DOCX}')

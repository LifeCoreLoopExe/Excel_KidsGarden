#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import os
import re
import shutil
from typing import Dict, Tuple, List

from docx import Document
import xlrd
from xlutils.copy import copy as xl_copy

WORD_DIR = "Вордовские_документы"
EXCEL_DIR = "МЕНЮ требование"

VALUE_KIND = "netto"   # netto|brutto
AGE_GROUP = "3_7"       # 1_3|3_7


def normalize(s: str) -> str:
    return re.sub(r"\s+", "", (s or "").lower()).replace("ё", "е")


def find_headers_and_maps(sheet: xlrd.sheet.Sheet) -> Tuple[int, int, Dict[str, int]]:
    # Найти строку с "наименование" и столбец
    header_row = 0
    product_col = 0
    for r in range(min(100, sheet.nrows)):
        for c in range(min(80, sheet.ncols)):
            if "наимен" in str(sheet.cell_value(r, c)).lower():
                header_row = r
                product_col = c
                break
        if product_col:
            break

    # Найти колонки приёмов пищи. Сканируем полосу строк рядом с шапкой
    col_by_meal: Dict[str, int] = {}
    for r in range(max(0, header_row - 3), min(sheet.nrows, header_row + 15)):
        for c in range(min(80, sheet.ncols)):
            t = normalize(str(sheet.cell_value(r, c)))
            if "завтрак" in t and "ЗАВТРАК" not in col_by_meal:
                col_by_meal["ЗАВТРАК"] = c
            if "обед" in t and "ОБЕД" not in col_by_meal:
                col_by_meal["ОБЕД"] = c
            if "полдник" in t and "ПОЛДНИК" not in col_by_meal:
                col_by_meal["ПОЛДНИК"] = c
            if "ужин" in t and "УЖИН" not in col_by_meal:
                col_by_meal["УЖИН"] = c

    return header_row, product_col, col_by_meal


def build_row_index(sheet: xlrd.sheet.Sheet, header_row: int, product_col: int) -> Dict[str, int]:
    idx: Dict[str, int] = {}
    for r in range(header_row + 1, sheet.nrows):
        name = str(sheet.cell_value(r, product_col)).strip()
        if name:
            idx[normalize(name)] = r
    return idx


def parse_word(day: int) -> List[Dict]:
    path = os.path.join(WORD_DIR, f"{day} день.docx")
    doc = Document(path)
    dishes = []
    for table in doc.tables:
        if len(table.columns) == 5:
            ingredients = []
            for r in range(2, len(table.rows)):
                cells = table.rows[r].cells
                if len(cells) < 5:
                    continue
                prod = cells[0].text.strip()
                if not prod or prod in ("Наименование сырья", "ВЫХОД"):
                    continue
                def num(s):
                    s = (s or "").strip().replace(",", ".")
                    s = re.sub(r"[^0-9.\-]", "", s)
                    try:
                        return float(s) if s else 0
                    except Exception:
                        return 0
                ingredients.append({
                    "product": prod,
                    "netto_3_7": num(cells[4].text),
                    "brutto_3_7": num(cells[3].text),
                    "netto_1_3": num(cells[2].text),
                    "brutto_1_3": num(cells[1].text),
                })
            dishes.append({"meal": "ОБЕД", "ingredients": ingredients})
    return dishes


def write_day(day: int):
    xls = os.path.join(EXCEL_DIR, f"{day}меню.XLS")
    if not os.path.exists(xls):
        print(f"❌ Нет файла: {xls}")
        return

    bak = xls + ".bak"
    if not os.path.exists(bak):
        shutil.copy2(xls, bak)

    rb = xlrd.open_workbook(xls, formatting_info=True)
    rs = rb.sheet_by_index(0)

    header_row, product_col, col_by_meal = find_headers_and_maps(rs)
    row_index = build_row_index(rs, header_row, product_col)
    print(f"header_row={header_row} product_col={product_col} meals={col_by_meal} rows={len(row_index)}")

    from xlutils.copy import copy as xl_copy
    wb = xl_copy(rb)
    ws = wb.get_sheet(0)

    dishes = parse_word(day)
    synonyms = {
        normalize("Крупа пшено"): normalize("Крупа пшенная"),
        normalize("Вода питьевая"): normalize("Вода"),
        normalize("Соль йодированная"): normalize("Соль"),
    }

    value_key = f"{VALUE_KIND}_{AGE_GROUP}"

    written = 0
    # Временная стратегия: пишем в первую числовую колонку после колонки наименования
    # (в шаблоне это соответствует первой колонке блока "ЗАВТРАК").
    target_col = product_col + 2
    for dish in dishes:
        col = target_col
        for ing in dish.get("ingredients", []):
            name_norm = normalize(ing.get("product"))
            r = row_index.get(name_norm)
            if r is None:
                name_norm = synonyms.get(name_norm, name_norm)
                # мягкий поиск по вхождению
                r = next((row for key, row in row_index.items() if name_norm in key), None)
            if r is None:
                continue
            val = ing.get(value_key) or 0
            try:
                ws.write(r, col, float(val))
                written += 1
            except Exception:
                ws.write(r, col, str(val))
                written += 1

    wb.save(xls)
    print(f"written={written} -> {xls}")


def main():
    if not os.path.exists(WORD_DIR) or not os.path.exists(EXCEL_DIR):
        print("❌ Проверьте папки Вордовские_документы и МЕНЮ требование")
        return
    # тестово только день 1
    write_day(1)


if __name__ == "__main__":
    main()



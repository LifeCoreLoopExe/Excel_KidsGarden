#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import os
import re
from typing import Dict, Tuple

from docx import Document
import xlrd

WORD_DIR = "Вордовские_документы"
EXCEL_DIR = "МЕНЮ требование"


def infer_meal_from_title(text: str) -> str:
    t = (text or "").lower()
    if any(k in t for k in ["каша", "овся", "ман", "рисов", "пшенн", "какао", "чай", "бутер", "молок", "омлет"]):
        return "ЗАВТРАК"
    if any(k in t for k in ["суп", "борщ", "щи", "уха", "солян", "рассоль", "второе", "котлет", "гулаш", "тушен", "гарнир", "пюре", "рис ", "греч", "компот", "кисель"]):
        return "ОБЕД"
    if any(k in t for k in ["кефир", "йогурт", "булоч", "печен", "сок", "фрукт"]):
        return "ПОЛДНИК"
    if any(k in t for k in ["ужин", "омлет", "каша", "запеканк", "котлет", "гарнир", "чай"]):
        return "УЖИН"
    return "ОБЕД"


def build_maps(sheet: xlrd.sheet.Sheet) -> Tuple[Dict[str, int], Dict[str, int], int, int]:
    row_by_product: Dict[str, int] = {}
    col_by_meal: Dict[str, int] = {}

    header_row = None
    product_col = 0
    scan_cols = min(80, sheet.ncols)
    scan_rows = min(80, sheet.nrows)
    for r in range(scan_rows):
        row_vals = [str(sheet.cell_value(r, c)).lower() for c in range(scan_cols)]
        if any("наимен" in v for v in row_vals):
            header_row = r
            for c, v in enumerate(row_vals):
                if "наимен" in v:
                    product_col = c
                    break
            break

    if header_row is None:
        header_row = 20

    for c in range(scan_cols):
        text = str(sheet.cell_value(header_row, c)).lower()
        if "завтрак" in text and "ЗАВТРАК" not in col_by_meal:
            col_by_meal["ЗАВТРАК"] = c
        if "обед" in text and "ОБЕД" not in col_by_meал:
            col_by_meal["ОБЕД"] = c
        if "полдник" in text and "ПОЛДНИК" not in col_by_meал:
            col_by_meал["ПОЛДНИК"] = c
        if "ужин" in text and "УЖИН" not in col_by_meал:
            col_by_meал["УЖИН"] = c

    for r in range(header_row + 1, sheet.nrows):
        name = str(sheet.cell_value(r, product_col)).strip()
        if name:
            row_by_product[name.lower()] = r

    return row_by_product, col_by_meal, header_row, product_col


def parse_word(day: int):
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
                product = cells[0].text.strip()
                if not product or product in ("Наименование сырья", "ВЫХОД"):
                    continue
                def num(s):
                    s = (s or "").strip().replace(",", ".")
                    s = re.sub(r"[^0-9.\-]", "", s)
                    try:
                        return float(s) if s else 0
                    except Exception:
                        return 0
                ingredients.append({
                    "product": product,
                    "netto_3_7": num(cells[4].text)
                })
            meal = infer_meal_from_title(ingredients[0]["product"] if ingredients else "")
            dishes.append({"meal": meal, "ingredients": ingredients})
    return dishes


def main():
    day = 1
    xls = os.path.join(EXCEL_DIR, f"{day}меню.XLS")
    if not os.path.exists(xls):
        print(f"❌ Нет файла: {xls}")
        return
    rb = xlrd.open_workbook(xls, formatting_info=True)
    rs = rb.sheet_by_index(0)
    row_map, meal_map, header_row, product_col = build_maps(rs)
    print(f"header_row={header_row} product_col={product_col} meals={meal_map}")
    print(f"rows_detected={len(row_map)} sample_rows={list(row_map.keys())[:10]}")

    dishes = parse_word(day)
    if not dishes:
        print("❌ В Word не распознаны блюда")
        return
    ing = dishes[0]["ingredients"][:10]
    print(f"first_meal={dishes[0]['meal']} first_ingredients={[i['product'] for i in ing]}")
    # Сопоставление первых 10
    for i in ing:
        name = i['product'].lower()
        found = row_map.get(name)
        if not found:
            alt = next((r for k, r in row_map.items() if name.replace('ё','е') in k.replace('ё','е')), None)
            print(f"match: {i['product']} -> {alt}")
        else:
            print(f"match: {i['product']} -> {found}")

if __name__ == "__main__":
    main()



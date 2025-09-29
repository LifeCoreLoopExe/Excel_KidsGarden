#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Заполнение Excel шаблонов (.XLS) по месту с резервной копией.

Источник: Вордовские ТК (docx) вида "N день.docx".
Цель: соответствующий файл "Nменю.XLS" в папке "МЕНЮ требование".

Правила:
- Определение приёма пищи по ключевым словам в названии блюда
- По умолчанию записываем нетто для группы 3–7 (сад). Можно сменить на 1–3 (ясли)

Зависимости: python-docx, xlrd, xlwt, xlutils
"""

import os
import re
import shutil
from typing import Dict, List, Tuple, Optional

from docx import Document
import xlrd
from xlutils.copy import copy as xl_copy


WORD_DIR = "Вордовские_документы"
EXCEL_DIR = "МЕНЮ требование"

# Что писать: "netto" или "brutto"
VALUE_KIND = "netto"  # "netto" | "brutto"

# Для какой группы брать значения из Word: "1_3" (ясли) или "3_7" (сад)
AGE_GROUP = "3_7"  # "1_3" | "3_7"


def infer_meal_from_title(text: str) -> str:
    """Грубое определение приёма пищи по ключевым словам в названии блюда."""
    t = (text or "").lower()
    breakfast = ["каша", "овся", "ман", "рисов", "пшенн", "какао", "чай", "бутер", "молок", "omelet", "омлет"]
    lunch = ["суп", "борщ", "щи", "уха", "солян", "рассоль", "второе", "котлет", "гулаш", "тушен", "гарнир", "пюре", "рис ", "греч", "компот", "кисель"]
    snack = ["кефир", "йогурт", "булоч", "печен", "сок", "фрукт"]
    dinner = ["ужин", "омлет", "каша", "запеканк", "котлет", "гарнир", "чай"]

    if any(k in t for k in breakfast):
        return "ЗАВТРАК"
    if any(k in t for k in lunch):
        return "ОБЕД"
    if any(k in t for k in snack):
        return "ПОЛДНИК"
    if any(k in t for k in dinner):
        return "УЖИН"
    return "ОБЕД"


def parse_word_day(file_path: str) -> List[Dict]:
    """Извлекает блюда и ингредиенты из Word. Возвращает список блюд."""
    doc = Document(file_path)
    dishes: List[Dict] = []

    current: Optional[Dict] = None
    for table in doc.tables:
        # Таблица ингредиентов (ожидаем 5 колонок)
        if len(table.columns) == 5:
            # Первую строку часто занимает заголовок
            rows = table.rows
            # Найдём возможное название блюда в строках над таблицей
            title_text = ""
            # Пытаемся взять текст из ближайших абзацев перед таблицей
            # В python-docx нет прямой привязки; оставим пустым – пользовательские названия обычно в первой колонке ниже
            current = {
                "title": title_text,
                "ingredients": []
            }
            for r in range(2, len(rows)):
                cells = rows[r].cells
                if len(cells) < 5:
                    continue
                product = cells[0].text.strip()
                if not product or product in ("Наименование сырья", "ВЫХОД"):
                    continue

                def clean_num(s: str) -> Optional[float]:
                    s = (s or "").strip().replace(",", ".")
                    s = re.sub(r"[^0-9.\-]", "", s)
                    try:
                        return float(s) if s else None
                    except Exception:
                        return None

                brutto_1_3 = clean_num(cells[1].text)
                netto_1_3 = clean_num(cells[2].text)
                brutto_3_7 = clean_num(cells[3].text)
                netto_3_7 = clean_num(cells[4].text)

                current["ingredients"].append({
                    "product": product,
                    "brutto_1_3": brutto_1_3 or 0,
                    "netto_1_3": netto_1_3 or 0,
                    "brutto_3_7": brutto_3_7 or 0,
                    "netto_3_7": netto_3_7 or 0,
                })

            # Определяем приём пищи по названию блюда (если пусто — по ключам ингредиентов)
            if current is not None:
                guess_source = current["ingredients"][0]["product"] if current["ingredients"] else ""
                meal = infer_meal_from_title(current.get("title") or guess_source)
                current["meal"] = meal
                dishes.append(current)

    return dishes


def build_excel_maps(sheet: xlrd.sheet.Sheet) -> Tuple[Dict[str, int], Dict[str, int]]:
    """Строит карты: название продукта -> строка; приём пищи -> начальный столбец блока.
    Ищем строку заголовков с "наименование" и далее блоками ЗАВТРАК/ОБЕД/ПОЛДНИК/УЖИН.
    Возвращает (row_by_product, col_by_meal)
    """
    row_by_product: Dict[str, int] = {}
    col_by_meal: Dict[str, int] = {}

    header_row = None
    for r in range(min(40, sheet.nrows)):
        row_vals = [str(sheet.cell_value(r, c)).lower() for c in range(min(40, sheet.ncols))]
        if any("наимен" in v for v in row_vals) and any("завтрак" in v or "обед" in v or "полдник" in v or "ужин" in v for v in row_vals):
            header_row = r
            break

    if header_row is None:
        # fallback: часто заголовки на 20-30 строках
        header_row = 20

    # Найдём столбцы приёмов пищи
    for c in range(sheet.ncols):
        text = str(sheet.cell_value(header_row, c)).lower()
        if "завтрак" in text and "ЗАВТРАК" not in col_by_meal:
            col_by_meal["ЗАВТРАК"] = c
        if "обед" in text and "ОБЕД" not in col_by_meal:
            col_by_meal["ОБЕД"] = c
        if "полдник" in text and "ПОЛДНИК" not in col_by_meal:
            col_by_meal["ПОЛДНИК"] = c
        if "ужин" in text and "УЖИН" not in col_by_meal:
            col_by_meal["УЖИН"] = c

    # Построим индекс строк по продуктам — ищем первую колонку с продуктами (ниже заголовка)
    # В шаблоне продукты обычно начинаются на 28-й строке, но найдём автоматически
    for r in range(header_row + 1, sheet.nrows):
        name = str(sheet.cell_value(r, 0)).strip()
        if name:
            row_by_product[name.lower()] = r

    return row_by_product, col_by_meal


def write_into_template(xls_path: str, dishes: List[Dict]) -> str:
    """Записывает данные в шаблон по месту, создавая .bak перед записью."""
    if not os.path.exists(xls_path):
        raise FileNotFoundError(xls_path)

    bak_path = xls_path + ".bak"
    if not os.path.exists(bak_path):
        shutil.copy2(xls_path, bak_path)

    rb = xlrd.open_workbook(xls_path, formatting_info=True)
    rs = rb.sheet_by_index(0)
    row_map, meal_map = build_excel_maps(rs)

    wb = xl_copy(rb)
    ws = wb.get_sheet(0)

    # Вычислим смещение: внутри блока приёма пищи много колонок, но в большинстве случаев первая колонка блока — это и есть нужная ячейка для количества.
    # Если блок отсутствует — пропускаем запись.
    value_key = f"{VALUE_KIND}_{AGE_GROUP}"  # напр. netto_3_7

    for dish in dishes:
        meal = dish.get("meal", "ОБЕД")
        start_col = meal_map.get(meal)
        if start_col is None:
            continue
        for ing in dish.get("ingredients", []):
            product = (ing.get("product") or "").strip().lower()
            if not product:
                continue
            row_idx = row_map.get(product)
            if row_idx is None:
                # попробуем смягчённое сравнение (без лишних пробелов, регистров)
                simplified = product.replace("ё", "е")
                row_idx = next((r for name, r in row_map.items() if simplified in name.replace("ё", "е")), None)
            if row_idx is None:
                continue

            val = ing.get(value_key) or 0
            try:
                ws.write(row_idx, start_col, float(val))
            except Exception:
                try:
                    ws.write(row_idx, start_col, str(val))
                except Exception:
                    pass

    wb.save(xls_path)
    return bak_path


def extract_day_number_from_filename(path: str) -> int:
    name = os.path.basename(path)
    m = re.search(r"(\d+)", name)
    return int(m.group(1)) if m else 0


def process_day(day_num: int) -> Optional[str]:
    word_file = os.path.join(WORD_DIR, f"{day_num} день.docx")
    if not os.path.exists(word_file):
        print(f"❌ Не найден Word: {word_file}")
        return None
    xls_file = os.path.join(EXCEL_DIR, f"{day_num}меню.XLS")
    if not os.path.exists(xls_file):
        print(f"❌ Не найден Excel шаблон: {xls_file}")
        return None

    dishes = parse_word_day(word_file)
    print(f"День {day_num}: блюд найдено {len(dishes)}")
    bak = write_into_template(xls_file, dishes)
    print(f"✅ Заполнен: {xls_file}\n   Резервная копия: {bak}")
    return xls_file


def main():
    print("=== Заполнение по шаблонам (in-place) ===")
    base = os.getcwd()
    print(f"Текущая папка: {base}")

    if not os.path.exists(WORD_DIR):
        print(f"❌ Папка не найдена: {WORD_DIR}")
        return
    if not os.path.exists(EXCEL_DIR):
        print(f"❌ Папка не найдена: {EXCEL_DIR}")
        return

    # Обрабатываем все дни, для которых есть и Word и Excel
    processed = 0
    for day in range(1, 21):
        if process_day(day):
            processed += 1

    print(f"\nГотово. Заполнено дней: {processed}")


if __name__ == "__main__":
    main()



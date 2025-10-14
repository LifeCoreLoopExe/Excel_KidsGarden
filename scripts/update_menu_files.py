import os
import pandas as pd
from openpyxl import load_workbook
from rapidfuzz import process, fuzz

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, "output", "all_days.xlsx")
OUTPUT_DIR = os.path.join(ROOT, "output")

def load_dataset():
    """Загружает данные из json или excel"""
    if DATA.endswith(".xlsx"):
        df = pd.read_excel(DATA)
    elif DATA.endswith(".json"):
        with open(DATA, "r", encoding="utf-8") as f:
            df = pd.read_json(f)
    else:
        raise ValueError("Unsupported format in all_days dataset")
    return df.to_dict("records")

def update_excel(file_path, products):
    try:
        wb = load_workbook(file_path)
        ws = wb.active

        # Найдите диапазон "Изделие" (A19:A27)
        row_start, row_end = 19, 27
        for row in range(row_start, row_end + 1):
            cell = ws[f"A{row}"]  # Изделие

            if cell.value:
                search_name = cell.value.strip().lower()

                # Найти лучшее непрямое совпадение
                match = process.extractOne(
                    search_name,
                    [p["Изделие"].strip().lower() for p in products],
                    scorer=fuzz.WRatio
                )

                if match and match[1] > 85:
                    matched = next(p for p in products if p["Изделие"].strip().lower() == match[0])

                    # Вставим значения
                    ws[f"C{row}"] = matched["Выход (1-3 лет)"]
                    ws[f"D{row}"] = matched["Выход (3-7 лет)"]
                    print(f"✅ Обновлено: {cell.value} → {matched['Изделие']} (точность: {match[1]}%)")

        # Сохранить как _updated версию
        new_path = file_path.replace(".xlsx", "_updated.xlsx")
        wb.save(new_path)
        print(f"📁 Сохранено: {os.path.basename(new_path)}")
    except Exception as e:
        print(f"❌ Ошибка: {str(e)}")

def main():
    # 1. Загрузка данных
    if not os.path.exists(DATA):
        print("🚫 Файл `all_days.xlsx` НЕ НАЙДЕН")
        return

    print("📊 Загрузка данных...")
    data = load_dataset()

    # 2. Обновление меню
    print("🔁 Начало обновления файлов меню...")

    for day_num in range(1, 21):
        filename = f"{day_num}меню.xlsx"
        file_path = os.path.join(OUTPUT_DIR, filename)

        if not os.path.exists(file_path):
            print(f"⚠️ Файл {filename} отсутствует")
            continue

        print(f"\n📄 Обновляю: {filename}")
        update_excel(file_path, data)

    print("✅ Обновление завершено (см. папку output).")

if __name__ == "__main__":
    main()
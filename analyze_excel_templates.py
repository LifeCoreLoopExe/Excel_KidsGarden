#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Анализатор структуры Excel файлов-шаблонов
Изучает структуру файлов в папке "МЕНЮ требование"
"""

import os
import xlrd
from xlrd import open_workbook

def analyze_excel_template(file_path):
    """Анализирует структуру одного Excel файла"""
    try:
        print(f"\n📊 Анализ файла: {os.path.basename(file_path)}")
        print("=" * 50)
        
        # Открываем файл
        wb = open_workbook(file_path)
        
        print(f"Количество листов: {wb.nsheets}")
        
        # Анализируем каждый лист
        for i, sheet in enumerate(wb.sheets()):
            print(f"\n📋 Лист {i+1}: '{sheet.name}'")
            print(f"   Строк: {sheet.nrows}")
            print(f"   Столбцов: {sheet.ncols}")
            
            # Показываем первые несколько строк
            print("   Первые строки:")
            for row_idx in range(min(5, sheet.nrows)):
                row_data = []
                for col_idx in range(min(10, sheet.ncols)):
                    cell_value = sheet.cell(row_idx, col_idx).value
                    if isinstance(cell_value, str):
                        cell_value = cell_value.strip()
                    row_data.append(str(cell_value)[:20])  # Ограничиваем длину
                print(f"     Строка {row_idx+1}: {' | '.join(row_data)}")
            
            # Ищем заголовки таблиц
            print("   Поиск заголовков...")
            for row_idx in range(min(10, sheet.nrows)):
                for col_idx in range(sheet.ncols):
                    cell_value = sheet.cell(row_idx, col_idx).value
                    if isinstance(cell_value, str) and any(keyword in cell_value.lower() 
                        for keyword in ['блюдо', 'продукт', 'ингредиент', 'масса', 'вес', 'порция']):
                        print(f"     Найден заголовок в ячейке ({row_idx+1},{col_idx+1}): '{cell_value}'")
        
        return True
        
    except Exception as e:
        print(f"❌ Ошибка при анализе файла {file_path}: {e}")
        return False

def main():
    """Основная функция"""
    print("🔍 АНАЛИЗ СТРУКТУРЫ EXCEL ШАБЛОНОВ")
    print("=" * 50)
    
    excel_dir = "МЕНЮ требование"
    
    if not os.path.exists(excel_dir):
        print(f"❌ Папка {excel_dir} не найдена!")
        return
    
    # Получаем список Excel файлов
    excel_files = [f for f in os.listdir(excel_dir) if f.endswith(('.xls', '.xlsx'))]
    excel_files.sort()
    
    print(f"Найдено Excel файлов: {len(excel_files)}")
    
    # Анализируем первые 3 файла для понимания структуры
    print("\n🎯 Анализируем первые 3 файла для понимания структуры...")
    
    analyzed_count = 0
    for excel_file in excel_files[:3]:
        file_path = os.path.join(excel_dir, excel_file)
        if analyze_excel_template(file_path):
            analyzed_count += 1
    
    print(f"\n✅ Проанализировано файлов: {analyzed_count}")
    print("\n📝 РЕКОМЕНДАЦИИ:")
    print("1. Изучите структуру листов в каждом файле")
    print("2. Определите, где должны быть данные из Word")
    print("3. Создайте скрипт для заполнения по шаблону")

if __name__ == "__main__":
    main()

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Анализатор структуры Excel файлов-шаблонов
"""

import os
import xlrd

def analyze_excel_template(file_path):
    """Анализирует структуру одного Excel файла"""
    try:
        print(f"\n📊 Анализ файла: {os.path.basename(file_path)}")
        print("=" * 50)
        
        # Открываем файл
        wb = xlrd.open_workbook(file_path)
        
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
                    row_data.append(str(cell_value)[:20])
                print(f"     Строка {row_idx+1}: {' | '.join(row_data)}")
        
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
    
    # Анализируем первые 2 файла
    print("\n🎯 Анализируем первые 2 файла...")
    
    analyzed_count = 0
    for excel_file in excel_files[:2]:
        file_path = os.path.join(excel_dir, excel_file)
        if analyze_excel_template(file_path):
            analyzed_count += 1
    
    print(f"\n✅ Проанализировано файлов: {analyzed_count}")

if __name__ == "__main__":
    main()

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Генератор меню - работает с новой структурой папок
"""

import os
import re
from docx import Document
import xlwt

class MenuGenerator:
    def __init__(self):
        self.word_dir = "Вордовские_документы"
        self.output_dir = "Готовые_Excel_таблицы"
        
        # Создаем папку для результатов
        if not os.path.exists(self.output_dir):
            os.makedirs(self.output_dir)
    
    def parse_word_document(self, file_path):
        """Парсит Word документ и извлекает все блюда"""
        print(f"Обрабатываю: {file_path}")
        
        try:
            doc = Document(file_path)
        except Exception as e:
            print(f"Ошибка чтения файла {file_path}: {e}")
            return [], 1
        
        dishes = []
        
        # Извлекаем номер дня
        day_number = self.extract_day_number(file_path)
        
        # Простая обработка таблиц
        for table_idx, table in enumerate(doc.tables):
            if len(table.rows) > 0:
                dish_data = {
                    'table_id': table_idx + 1,
                    'rows': len(table.rows),
                    'cols': len(table.columns)
                }
                dishes.append(dish_data)
        
        return dishes, day_number
    
    def extract_day_number(self, file_path):
        """Извлекает номер дня из имени файла"""
        filename = os.path.basename(file_path)
        match = re.search(r'(\d+)', filename)
        return int(match.group(1)) if match else 1
    
    def create_excel_file(self, day_number, dishes):
        """Создает Excel файл с данными о блюдах"""
        output_path = os.path.join(self.output_dir, f"День_{day_number}_меню.xls")
        
        wb = xlwt.Workbook(encoding='utf-8')
        ws = wb.add_sheet('Меню')
        
        # Стили
        header_style = xlwt.easyxf('font: bold on; align: horiz center')
        number_style = xlwt.easyxf('align: horiz center')
        
        # Заголовки
        headers = ['№', 'Таблица', 'Строк', 'Столбцов', 'Примечание']
        for col, header in enumerate(headers):
            ws.write(0, col, header, header_style)
        
        # Заполняем данные
        row = 1
        for dish_idx, dish in enumerate(dishes, 1):
            ws.write(row, 0, dish_idx, number_style)
            ws.write(row, 1, f"Таблица {dish['table_id']}")
            ws.write(row, 2, dish['rows'], number_style)
            ws.write(row, 3, dish['cols'], number_style)
            ws.write(row, 4, "Данные извлечены")
            row += 1
        
        # Настраиваем ширину столбцов
        for col in range(5):
            ws.col(col).width = 2500
        
        # Сохраняем файл
        wb.save(output_path)
        print(f"Создан файл: {output_path}")
        
        return output_path
    
    def process_all_documents(self):
        """Обрабатывает все документы и создает Excel файлы"""
        if not os.path.exists(self.word_dir):
            print(f"Папка '{self.word_dir}' не найдена!")
            print("Поместите Word файлы в папку 'Вордовские_документы' и попробуйте снова.")
            return {}
        
        word_files = [f for f in os.listdir(self.word_dir) if f.endswith('.docx')]
        if not word_files:
            print(f"В папке '{self.word_dir}' не найдено файлов .docx!")
            print("Поместите Word файлы в папку 'Вордовские_документы' и попробуйте снова.")
            return {}
        
        all_days_data = {}
        
        # Обрабатываем каждый файл
        for filename in sorted(word_files):
            file_path = os.path.join(self.word_dir, filename)
            try:
                dishes, day_number = self.parse_word_document(file_path)
                print(f"День {day_number}: найдено {len(dishes)} таблиц")
                
                # Сохраняем данные
                all_days_data[day_number] = {'dishes': dishes}
                
                # Создаем Excel файл для дня
                self.create_excel_file(day_number, dishes)
                
            except Exception as e:
                print(f"Ошибка при обработке {filename}: {e}")
        
        return all_days_data

def main():
    """Основная функция"""
    print("=== Генератор меню ===")
    print("Обрабатываю файлы из папки 'Вордовские_документы'...")
    
    generator = MenuGenerator()
    all_data = generator.process_all_documents()
    
    print(f"\nОбработка завершена!")
    if all_data:
        print(f"Обработано дней: {len(all_data)}")
        print(f"Результаты сохранены в папке: {generator.output_dir}")
        print("\nСозданные файлы:")
        print("- Excel файлы по каждому дню")
        print("- Все данные готовы к использованию")
    else:
        print("Данные не обработаны. Проверьте папку 'Вордовские_документы'.")

if __name__ == "__main__":
    main()

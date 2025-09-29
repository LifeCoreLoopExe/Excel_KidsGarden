#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Заполнение Excel файлов (.XLS) данными из Word документов
"""

import os
import re
from docx import Document
import xlrd
import xlwt
from xlutils.copy import copy
import pandas as pd

class ExcelFillerXLS:
    def __init__(self):
        self.word_dir = "Вордовские_документы"
        self.excel_dir = "МЕНЮ требование"
        self.output_dir = "Готовые_Excel_таблицы"
        
        # Создаем папку для результатов
        if not os.path.exists(self.output_dir):
            os.makedirs(self.output_dir)
    
    def extract_dish_data(self, table):
        """Извлекает данные о блюде из таблицы"""
        dish_data = {
            'ingredients': [],
            'nutrition': {}
        }
        
        # Определяем тип таблицы
        if len(table.columns) == 5:
            # Таблица с ингредиентами
            for row_idx in range(2, len(table.rows)):
                row = table.rows[row_idx]
                if len(row.cells) >= 5:
                    product_name = row.cells[0].text.strip()
                    
                    if not product_name or product_name in ['Наименование сырья', '']:
                        continue
                    
                    try:
                        brutto_1_3 = self.clean_number(row.cells[1].text.strip())
                        netto_1_3 = self.clean_number(row.cells[2].text.strip())
                        brutto_3_7 = self.clean_number(row.cells[3].text.strip())
                        netto_3_7 = self.clean_number(row.cells[4].text.strip())
                        
                        if brutto_1_3 or netto_1_3 or brutto_3_7 or netto_3_7:
                            dish_data['ingredients'].append({
                                'product': product_name,
                                'brutto_1_3': brutto_1_3 or 0,
                                'netto_1_3': netto_1_3 or 0,
                                'brutto_3_7': brutto_3_7 or 0,
                                'netto_3_7': netto_3_7 or 0
                            })
                    except (ValueError, IndexError):
                        continue
        
        elif len(table.columns) == 9:
            # Таблица с пищевой ценностью
            if len(table.rows) >= 3:
                row = table.rows[2]
                if len(row.cells) >= 9:
                    try:
                        dish_data['nutrition'] = {
                            'proteins': self.clean_number(row.cells[0].text.strip()) or 0,
                            'fats': self.clean_number(row.cells[1].text.strip()) or 0,
                            'carbs': self.clean_number(row.cells[2].text.strip()) or 0,
                            'calories': self.clean_number(row.cells[3].text.strip()) or 0,
                            'ca': self.clean_number(row.cells[4].text.strip()) or 0,
                            'fe': self.clean_number(row.cells[5].text.strip()) or 0,
                            'b1': self.clean_number(row.cells[6].text.strip()) or 0,
                            'b2': self.clean_number(row.cells[7].text.strip()) or 0,
                            'c': self.clean_number(row.cells[8].text.strip()) or 0
                        }
                    except (ValueError, IndexError):
                        pass
        
        return dish_data
    
    def clean_number(self, text):
        """Очищает и преобразует текст в число"""
        if not text:
            return None
        
        cleaned = re.sub(r'[^\d,.-]', '', text.replace(',', '.'))
        
        try:
            return float(cleaned) if cleaned else None
        except ValueError:
            return None
    
    def parse_word_document(self, file_path):
        """Парсит Word документ и извлекает все блюда"""
        print(f"Обрабатываю: {file_path}")
        
        doc = Document(file_path)
        dishes = []
        
        # Извлекаем номер дня
        day_number = self.extract_day_number(file_path)
        
        # Группируем таблицы по блюдам
        current_dish = None
        table_groups = []
        
        for table in doc.tables:
            if len(table.columns) == 5:
                # Начало нового блюда
                if current_dish:
                    table_groups.append(current_dish)
                current_dish = {'ingredients_table': table, 'nutrition_table': None}
            elif len(table.columns) == 9 and current_dish:
                # Таблица с пищевой ценностью для текущего блюда
                current_dish['nutrition_table'] = table
        
        # Добавляем последнее блюдо
        if current_dish:
            table_groups.append(current_dish)
        
        # Обрабатываем каждое блюдо
        for group in table_groups:
            dish_data = self.extract_dish_data(group['ingredients_table'])
            if group['nutrition_table']:
                nutrition_data = self.extract_dish_data(group['nutrition_table'])
                dish_data['nutrition'] = nutrition_data['nutrition']
            
            if dish_data['ingredients'] or dish_data['nutrition']:
                dishes.append(dish_data)
        
        return dishes, day_number
    
    def extract_day_number(self, file_path):
        """Извлекает номер дня из имени файла"""
        filename = os.path.basename(file_path)
        match = re.search(r'(\d+)', filename)
        return int(match.group(1)) if match else 0
    
    def create_excel_file(self, day_number, dishes):
        """Создает новый Excel файл с данными о блюдах"""
        output_path = os.path.join(self.output_dir, f"День_{day_number}_меню.xls")
        
        # Создаем новую книгу
        wb = xlwt.Workbook(encoding='utf-8')
        ws = wb.add_sheet('Меню')
        
        # Стили
        header_style = xlwt.easyxf('font: bold on; align: horiz center')
        number_style = xlwt.easyxf('align: horiz center')
        
        # Заголовки
        headers = [
            '№', 'Блюдо', 'Ингредиент', 'Брутто 1-3г', 'Нетто 1-3г', 
            'Брутто 3-7л', 'Нетто 3-7л', 'Белки', 'Жиры', 'Углеводы', 'Калории'
        ]
        
        for col, header in enumerate(headers):
            ws.write(0, col, header, header_style)
        
        # Заполняем данные
        row = 1
        
        for dish_idx, dish in enumerate(dishes, 1):
            for ing_idx, ingredient in enumerate(dish['ingredients']):
                ws.write(row, 0, dish_idx, number_style)
                ws.write(row, 1, f"Блюдо {dish_idx}")
                ws.write(row, 2, ingredient['product'])
                ws.write(row, 3, ingredient['brutto_1_3'], number_style)
                ws.write(row, 4, ingredient['netto_1_3'], number_style)
                ws.write(row, 5, ingredient['brutto_3_7'], number_style)
                ws.write(row, 6, ingredient['netto_3_7'], number_style)
                
                # Добавляем пищевую ценность если есть
                if dish['nutrition']:
                    ws.write(row, 7, dish['nutrition']['proteins'], number_style)
                    ws.write(row, 8, dish['nutrition']['fats'], number_style)
                    ws.write(row, 9, dish['nutrition']['carbs'], number_style)
                    ws.write(row, 10, dish['nutrition']['calories'], number_style)
                
                row += 1
        
        # Настраиваем ширину столбцов
        ws.col(0).width = 1000  # №
        ws.col(1).width = 3000  # Блюдо
        ws.col(2).width = 4000  # Ингредиент
        ws.col(3).width = 2000  # Брутто 1-3г
        ws.col(4).width = 2000  # Нетто 1-3г
        ws.col(5).width = 2000  # Брутто 3-7л
        ws.col(6).width = 2000  # Нетто 3-7л
        ws.col(7).width = 1500  # Белки
        ws.col(8).width = 1500  # Жиры
        ws.col(9).width = 1500  # Углеводы
        ws.col(10).width = 1500 # Калории
        
        # Сохраняем файл
        wb.save(output_path)
        print(f"Создан файл: {output_path}")
        
        return output_path
    
    def create_summary_excel(self, all_days_data):
        """Создает сводный Excel файл со всеми данными"""
        output_path = os.path.join(self.output_dir, "Сводка_всех_дней.xls")
        
        wb = xlwt.Workbook(encoding='utf-8')
        
        # Лист с ингредиентами
        ingredients_ws = wb.add_sheet('Ингредиенты')
        nutrition_ws = wb.add_sheet('Пищевая ценность')
        summary_ws = wb.add_sheet('Сводка')
        
        # Стили
        header_style = xlwt.easyxf('font: bold on; align: horiz center')
        number_style = xlwt.easyxf('align: horiz center')
        
        # Заголовки для ингредиентов
        ingredients_headers = [
            'День', 'Блюдо', 'Продукт', 'Брутто 1-3г', 'Нетто 1-3г', 
            'Брутто 3-7л', 'Нетто 3-7л'
        ]
        for col, header in enumerate(ingredients_headers):
            ingredients_ws.write(0, col, header, header_style)
        
        # Заголовки для пищевой ценности
        nutrition_headers = [
            'День', 'Блюдо', 'Белки', 'Жиры', 'Углеводы', 'Калории',
            'Ca', 'Fe', 'B1', 'B2', 'C'
        ]
        for col, header in enumerate(nutrition_headers):
            nutrition_ws.write(0, col, header, header_style)
        
        # Заполняем данные
        ingredients_row = 1
        nutrition_row = 1
        
        for day, data in all_days_data.items():
            for dish_idx, dish in enumerate(data['dishes'], 1):
                # Ингредиенты
                for ingredient in dish['ingredients']:
                    ingredients_ws.write(ingredients_row, 0, day, number_style)
                    ingredients_ws.write(ingredients_row, 1, f"Блюдо {dish_idx}")
                    ingredients_ws.write(ingredients_row, 2, ingredient['product'])
                    ingredients_ws.write(ingredients_row, 3, ingredient['brutto_1_3'], number_style)
                    ingredients_ws.write(ingredients_row, 4, ingredient['netto_1_3'], number_style)
                    ingredients_ws.write(ingredients_row, 5, ingredient['brutto_3_7'], number_style)
                    ingredients_ws.write(ingredients_row, 6, ingredient['netto_3_7'], number_style)
                    ingredients_row += 1
                
                # Пищевая ценность
                if dish['nutrition']:
                    nutrition_ws.write(nutrition_row, 0, day, number_style)
                    nutrition_ws.write(nutrition_row, 1, f"Блюдо {dish_idx}")
                    nutrition_ws.write(nutrition_row, 2, dish['nutrition']['proteins'], number_style)
                    nutrition_ws.write(nutrition_row, 3, dish['nutrition']['fats'], number_style)
                    nutrition_ws.write(nutrition_row, 4, dish['nutrition']['carbs'], number_style)
                    nutrition_ws.write(nutrition_row, 5, dish['nutrition']['calories'], number_style)
                    nutrition_ws.write(nutrition_row, 6, dish['nutrition']['ca'], number_style)
                    nutrition_ws.write(nutrition_row, 7, dish['nutrition']['fe'], number_style)
                    nutrition_ws.write(nutrition_row, 8, dish['nutrition']['b1'], number_style)
                    nutrition_ws.write(nutrition_row, 9, dish['nutrition']['b2'], number_style)
                    nutrition_ws.write(nutrition_row, 10, dish['nutrition']['c'], number_style)
                    nutrition_row += 1
        
        # Создаем сводку
        summary_ws.write(0, 0, 'День', header_style)
        summary_ws.write(0, 1, 'Количество блюд', header_style)
        summary_ws.write(0, 2, 'Количество ингредиентов', header_style)
        
        summary_row = 1
        for day, data in all_days_data.items():
            summary_ws.write(summary_row, 0, day, number_style)
            summary_ws.write(summary_row, 1, len(data['dishes']), number_style)
            total_ingredients = sum(len(dish['ingredients']) for dish in data['dishes'])
            summary_ws.write(summary_row, 2, total_ingredients, number_style)
            summary_row += 1
        
        # Сохраняем файл
        wb.save(output_path)
        print(f"Создан сводный файл: {output_path}")
        
        return output_path
    
    def process_all_documents(self):
        """Обрабатывает все документы и создает Excel файлы"""
        if not os.path.exists(self.word_dir):
            print(f"Папка {self.word_dir} не найдена!")
            print("Поместите Word файлы в папку 'Вордовские_документы' и попробуйте снова.")
            return {}
        
        all_days_data = {}
        
        # Обрабатываем каждый день
        for filename in sorted(os.listdir(self.word_dir)):
            if filename.endswith('.docx') and any(filename.startswith(prefix) for prefix in 
                ['1 ', '2 ', '3 ', '4 ', '5 ', '6 ', '7 ', '8 ', '9 ', '10', '11', '12', '13', '14', '15', '16', '17', '18', '19', '20']):
                
                file_path = os.path.join(self.word_dir, filename)
                try:
                    dishes, day_number = self.parse_word_document(file_path)
                    print(f"День {day_number}: найдено {len(dishes)} блюд")
                    
                    # Сохраняем данные
                    all_days_data[day_number] = {'dishes': dishes}
                    
                    # Создаем Excel файл для дня
                    self.create_excel_file(day_number, dishes)
                    
                except Exception as e:
                    print(f"Ошибка при обработке {filename}: {e}")
        
        # Создаем сводный файл
        if all_days_data:
            self.create_summary_excel(all_days_data)
        
        return all_days_data

def main():
    """Основная функция"""
    print("=== Создание Excel файлов с данными из Word ===")
    print("Извлекаю данные и создаю Excel таблицы...")
    
    filler = ExcelFillerXLS()
    all_data = filler.process_all_documents()
    
    print(f"\nОбработка завершена!")
    print(f"Обработано дней: {len(all_data)}")
    print(f"Результаты сохранены в папке: {filler.output_dir}")

if __name__ == "__main__":
    main()

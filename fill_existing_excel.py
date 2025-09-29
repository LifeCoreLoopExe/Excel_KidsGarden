#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Заполнение существующих Excel файлов данными из Word документов
"""

import os
import re
from docx import Document
import xlrd
import xlwt
from xlutils.copy import copy
import pandas as pd

class ExcelFiller:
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
    
    def analyze_excel_structure(self, excel_path):
        """Анализирует структуру существующего Excel файла"""
        try:
            # Читаем существующий файл
            rb = xlrd.open_workbook(excel_path)
            sheet = rb.sheet_by_index(0)
            
            print(f"Анализирую структуру: {excel_path}")
            print(f"Размер: {sheet.nrows} строк x {sheet.ncols} столбцов")
            
            # Показываем первые несколько строк
            print("Первые строки:")
            for row_idx in range(min(5, sheet.nrows)):
                row_data = []
                for col_idx in range(min(10, sheet.ncols)):
                    cell_value = sheet.cell_value(row_idx, col_idx)
                    row_data.append(str(cell_value)[:20] if cell_value else "")
                print(f"  {row_data}")
            
            return sheet.nrows, sheet.ncols
            
        except Exception as e:
            print(f"Ошибка при анализе {excel_path}: {e}")
            return 0, 0
    
    def fill_excel_file(self, day_number, dishes):
        """Заполняет существующий Excel файл данными"""
        excel_filename = f"{day_number}меню.XLS"
        excel_path = os.path.join(self.excel_dir, excel_filename)
        
        if not os.path.exists(excel_path):
            print(f"Файл {excel_filename} не найден!")
            return
        
        # Анализируем структуру
        rows, cols = self.analyze_excel_structure(excel_path)
        
        # Создаем новый файл на основе существующего
        output_path = os.path.join(self.output_dir, f"День_{day_number}_заполнен.xls")
        
        try:
            # Читаем существующий файл
            rb = xlrd.open_workbook(excel_path)
            sheet = rb.sheet_by_index(0)
            
            # Создаем копию для записи
            wb = copy(rb)
            ws = wb.get_sheet(0)
            
            # Определяем, где начинать заполнение
            start_row = 1  # Начинаем с 2-й строки (индекс 1)
            
            # Заполняем данные по блюдам
            current_row = start_row
            
            for dish_idx, dish in enumerate(dishes, 1):
                # Записываем номер блюда
                ws.write(current_row, 0, dish_idx)
                ws.write(current_row, 1, f"Блюдо {dish_idx}")
                
                # Записываем ингредиенты
                for ing_idx, ingredient in enumerate(dish['ingredients']):
                    if current_row >= rows:
                        break
                    
                    ws.write(current_row, 2, ingredient['product'])
                    ws.write(current_row, 3, ingredient['brutto_1_3'])
                    ws.write(current_row, 4, ingredient['netto_1_3'])
                    ws.write(current_row, 5, ingredient['brutto_3_7'])
                    ws.write(current_row, 6, ingredient['netto_3_7'])
                    
                    # Добавляем пищевую ценность если есть
                    if dish['nutrition']:
                        ws.write(current_row, 7, dish['nutrition']['proteins'])
                        ws.write(current_row, 8, dish['nutrition']['fats'])
                        ws.write(current_row, 9, dish['nutrition']['carbs'])
                        ws.write(current_row, 10, dish['nutrition']['calories'])
                    
                    current_row += 1
                
                # Добавляем пустую строку между блюдами
                current_row += 1
                
                if current_row >= rows:
                    break
            
            # Сохраняем файл
            wb.save(output_path)
            print(f"Создан заполненный файл: {output_path}")
            
        except Exception as e:
            print(f"Ошибка при заполнении {excel_filename}: {e}")
    
    def create_summary_excel(self, all_days_data):
        """Создает сводный Excel файл со всеми данными"""
        output_path = os.path.join(self.output_dir, "Сводка_всех_заполненных_меню.xls")
        
        wb = xlwt.Workbook(encoding='utf-8')
        ws = wb.add_sheet('Сводка')
        
        # Стили
        header_style = xlwt.easyxf('font: bold on; align: horiz center')
        number_style = xlwt.easyxf('align: horiz center')
        
        # Заголовки
        headers = [
            'День', 'Количество блюд', 'Общие белки (г)', 'Общие жиры (г)', 
            'Общие углеводы (г)', 'Общие калории', 'Количество ингредиентов'
        ]
        for col, header in enumerate(headers):
            ws.write(0, col, header, header_style)
        
        # Заполняем данные
        row = 1
        for day, data in all_days_data.items():
            total_proteins = sum(dish['nutrition'].get('proteins', 0) for dish in data['dishes'])
            total_fats = sum(dish['nutrition'].get('fats', 0) for dish in data['dishes'])
            total_carbs = sum(dish['nutrition'].get('carbs', 0) for dish in data['dishes'])
            total_calories = sum(dish['nutrition'].get('calories', 0) for dish in data['dishes'])
            total_ingredients = sum(len(dish['ingredients']) for dish in data['dishes'])
            
            ws.write(row, 0, day, number_style)
            ws.write(row, 1, len(data['dishes']), number_style)
            ws.write(row, 2, round(total_proteins, 2), number_style)
            ws.write(row, 3, round(total_fats, 2), number_style)
            ws.write(row, 4, round(total_carbs, 2), number_style)
            ws.write(row, 5, round(total_calories, 2), number_style)
            ws.write(row, 6, total_ingredients, number_style)
            row += 1
        
        # Настраиваем ширину столбцов
        for col in range(7):
            ws.col(col).width = 2500
        
        # Сохраняем файл
        wb.save(output_path)
        print(f"Создана сводка: {output_path}")
        
        return output_path
    
    def process_all_documents(self):
        """Обрабатывает все документы и заполняет Excel файлы"""
        if not os.path.exists(self.word_dir):
            print(f"Папка {self.word_dir} не найдена!")
            print("Поместите Word файлы в папку 'Вордовские_документы' и попробуйте снова.")
            return {}
        
        if not os.path.exists(self.excel_dir):
            print(f"Папка {self.excel_dir} не найдена!")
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
                    
                    # Заполняем соответствующий Excel файл
                    self.fill_excel_file(day_number, dishes)
                    
                except Exception as e:
                    print(f"Ошибка при обработке {filename}: {e}")
        
        # Создаем сводный файл
        if all_days_data:
            self.create_summary_excel(all_days_data)
        
        return all_days_data

def main():
    """Основная функция"""
    print("=== Заполнение существующих Excel файлов ===")
    print("Извлекаю данные из Word и заполняю ваши Excel таблицы...")
    
    filler = ExcelFiller()
    all_data = filler.process_all_documents()
    
    print(f"\nОбработка завершена!")
    print(f"Обработано дней: {len(all_data)}")
    print(f"Результаты сохранены в папке: {filler.output_dir}")
    print("\nСозданные файлы:")
    print("- Заполненные Excel файлы по каждому дню")
    print("- Сводка по всем дням")
    print("- Все данные структурированы и готовы к использованию")

if __name__ == "__main__":
    main()

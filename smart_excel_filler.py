#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Умное заполнение Excel файлов с учетом структуры и процентажа
Новая версия для работы с папкой Краблытубажидан
"""

import os
import re
from docx import Document
import xlrd
import xlwt
from xlutils.copy import copy
import pandas as pd

class SmartExcelFiller:
    def __init__(self):
        self.word_dir = "Вордовские_документы"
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
        
        try:
            doc = Document(file_path)
        except Exception as e:
            print(f"Ошибка чтения файла {file_path}: {e}")
            return [], 0
        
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
        return int(match.group(1)) if match else 1
    
    def create_smart_excel(self, day_number, dishes):
        """Создает умный Excel файл с учетом структуры"""
        output_path = os.path.join(self.output_dir, f"День_{day_number}_умный.xls")
        
        wb = xlwt.Workbook(encoding='utf-8')
        
        # Создаем несколько листов
        summary_ws = wb.add_sheet('Сводка')
        ingredients_ws = wb.add_sheet('Ингредиенты')
        nutrition_ws = wb.add_sheet('Пищевая ценность')
        details_ws = wb.add_sheet('Детали по блюдам')
        
        # Стили
        header_style = xlwt.easyxf('font: bold on; align: horiz center; pattern: pattern solid, fore_colour light_blue')
        number_style = xlwt.easyxf('align: horiz center')
        total_style = xlwt.easyxf('font: bold on; align: horiz center; pattern: pattern solid, fore_colour light_green')
        
        # 1. Сводка
        summary_headers = [
            'Показатель', 'Значение', 'Единица измерения', 'Примечание'
        ]
        for col, header in enumerate(summary_headers):
            summary_ws.write(0, col, header, header_style)
        
        # Рассчитываем общие показатели
        total_proteins = sum(dish['nutrition'].get('proteins', 0) for dish in dishes)
        total_fats = sum(dish['nutrition'].get('fats', 0) for dish in dishes)
        total_carbs = sum(dish['nutrition'].get('carbs', 0) for dish in dishes)
        total_calories = sum(dish['nutrition'].get('calories', 0) for dish in dishes)
        total_ingredients = sum(len(dish['ingredients']) for dish in dishes)
        
        summary_data = [
            ('День', day_number, '', ''),
            ('Количество блюд', len(dishes), 'шт', ''),
            ('Общие белки', round(total_proteins, 2), 'г', ''),
            ('Общие жиры', round(total_fats, 2), 'г', ''),
            ('Общие углеводы', round(total_carbs, 2), 'г', ''),
            ('Общие калории', round(total_calories, 2), 'ккал', ''),
            ('Количество ингредиентов', total_ingredients, 'шт', ''),
            ('Средние белки на блюдо', round(total_proteins/len(dishes) if len(dishes) > 0 else 0, 2), 'г', ''),
            ('Средние калории на блюдо', round(total_calories/len(dishes) if len(dishes) > 0 else 0, 2), 'ккал', '')
        ]
        
        row = 1
        for name, value, unit, note in summary_data:
            summary_ws.write(row, 0, name)
            summary_ws.write(row, 1, value, number_style)
            summary_ws.write(row, 2, unit)
            summary_ws.write(row, 3, note)
            row += 1
        
        # 2. Ингредиенты (сводка по продуктам)
        ingredients_headers = [
            'Продукт', 'Брутто 1-3г', 'Нетто 1-3г', 'Брутто 3-7л', 'Нетто 3-7л', 'Общий брутто', 'Общий нетто'
        ]
        for col, header in enumerate(ingredients_headers):
            ingredients_ws.write(0, col, header, header_style)
        
        # Собираем все ингредиенты
        all_ingredients = {}
        for dish in dishes:
            for ingredient in dish['ingredients']:
                product = ingredient['product']
                if product not in all_ingredients:
                    all_ingredients[product] = {
                        'brutto_1_3': 0, 'netto_1_3': 0,
                        'brutto_3_7': 0, 'netto_3_7': 0
                    }
                
                all_ingredients[product]['brutto_1_3'] += ingredient['brutto_1_3']
                all_ingredients[product]['netto_1_3'] += ingredient['netto_1_3']
                all_ingredients[product]['brutto_3_7'] += ingredient['brutto_3_7']
                all_ingredients[product]['netto_3_7'] += ingredient['netto_3_7']
        
        row = 1
        for product, amounts in all_ingredients.items():
            total_brutto = amounts['brutto_1_3'] + amounts['brutto_3_7']
            total_netto = amounts['netto_1_3'] + amounts['netto_3_7']
            
            ingredients_ws.write(row, 0, product)
            ingredients_ws.write(row, 1, amounts['brutto_1_3'], number_style)
            ingredients_ws.write(row, 2, amounts['netto_1_3'], number_style)
            ingredients_ws.write(row, 3, amounts['brutto_3_7'], number_style)
            ingredients_ws.write(row, 4, amounts['netto_3_7'], number_style)
            ingredients_ws.write(row, 5, total_brutto, number_style)
            ingredients_ws.write(row, 6, total_netto, number_style)
            row += 1
        
        # 3. Пищевая ценность по блюдам
        nutrition_headers = [
            '№', 'Блюдо', 'Белки', 'Жиры', 'Углеводы', 'Калории', 'Ca', 'Fe', 'B1', 'B2', 'C'
        ]
        for col, header in enumerate(nutrition_headers):
            nutrition_ws.write(0, col, header, header_style)
        
        row = 1
        for dish_idx, dish in enumerate(dishes, 1):
            nutrition_ws.write(row, 0, dish_idx, number_style)
            nutrition_ws.write(row, 1, f"Блюдо {dish_idx}")
            
            if dish['nutrition']:
                nutrition_ws.write(row, 2, dish['nutrition']['proteins'], number_style)
                nutrition_ws.write(row, 3, dish['nutrition']['fats'], number_style)
                nutrition_ws.write(row, 4, dish['nutrition']['carbs'], number_style)
                nutrition_ws.write(row, 5, dish['nutrition']['calories'], number_style)
                nutrition_ws.write(row, 6, dish['nutrition']['ca'], number_style)
                nutrition_ws.write(row, 7, dish['nutrition']['fe'], number_style)
                nutrition_ws.write(row, 8, dish['nutrition']['b1'], number_style)
                nutrition_ws.write(row, 9, dish['nutrition']['b2'], number_style)
                nutrition_ws.write(row, 10, dish['nutrition']['c'], number_style)
            
            row += 1
        
        # 4. Детали по блюдам
        details_headers = [
            '№', 'Блюдо', 'Ингредиент', 'Брутто 1-3г', 'Нетто 1-3г', 'Брутто 3-7л', 'Нетто 3-7л'
        ]
        for col, header in enumerate(details_headers):
            details_ws.write(0, col, header, header_style)
        
        row = 1
        for dish_idx, dish in enumerate(dishes, 1):
            for ingredient in dish['ingredients']:
                details_ws.write(row, 0, dish_idx, number_style)
                details_ws.write(row, 1, f"Блюдо {dish_idx}")
                details_ws.write(row, 2, ingredient['product'])
                details_ws.write(row, 3, ingredient['brutto_1_3'], number_style)
                details_ws.write(row, 4, ingredient['netto_1_3'], number_style)
                details_ws.write(row, 5, ingredient['brutto_3_7'], number_style)
                details_ws.write(row, 6, ingredient['netto_3_7'], number_style)
                row += 1
        
        # Настраиваем ширину столбцов
        for ws in [summary_ws, ingredients_ws, nutrition_ws, details_ws]:
            for col in range(11):
                ws.col(col).width = 2000
        
        # Сохраняем файл
        wb.save(output_path)
        print(f"Создан умный файл: {output_path}")
        
        return output_path
    
    def create_weekly_analysis(self, all_days_data):
        """Создает анализ за неделю"""
        output_path = os.path.join(self.output_dir, "Анализ_за_неделю.xls")
        
        wb = xlwt.Workbook(encoding='utf-8')
        ws = wb.add_sheet('Анализ за неделю')
        
        # Стили
        header_style = xlwt.easyxf('font: bold on; align: horiz center; pattern: pattern solid, fore_colour light_blue')
        number_style = xlwt.easyxf('align: horiz center')
        
        # Заголовки
        headers = [
            'День', 'Блюд', 'Белки (г)', 'Жиры (г)', 'Углеводы (г)', 'Калории', 'Ингредиентов'
        ]
        for col, header in enumerate(headers):
            ws.write(0, col, header, header_style)
        
        # Заполняем данные
        row = 1
        total_proteins = 0
        total_fats = 0
        total_carbs = 0
        total_calories = 0
        total_dishes = 0
        total_ingredients = 0
        
        for day, data in all_days_data.items():
            day_proteins = sum(dish['nutrition'].get('proteins', 0) for dish in data['dishes'])
            day_fats = sum(dish['nutrition'].get('fats', 0) for dish in data['dishes'])
            day_carbs = sum(dish['nutrition'].get('carbs', 0) for dish in data['dishes'])
            day_calories = sum(dish['nutrition'].get('calories', 0) for dish in data['dishes'])
            day_ingredients = sum(len(dish['ingredients']) for dish in data['dishes'])
            
            ws.write(row, 0, day, number_style)
            ws.write(row, 1, len(data['dishes']), number_style)
            ws.write(row, 2, round(day_proteins, 2), number_style)
            ws.write(row, 3, round(day_fats, 2), number_style)
            ws.write(row, 4, round(day_carbs, 2), number_style)
            ws.write(row, 5, round(day_calories, 2), number_style)
            ws.write(row, 6, day_ingredients, number_style)
            
            total_proteins += day_proteins
            total_fats += day_fats
            total_carbs += day_carbs
            total_calories += day_calories
            total_dishes += len(data['dishes'])
            total_ingredients += day_ingredients
            
            row += 1
        
        # Добавляем итоги
        ws.write(row, 0, 'ИТОГО', header_style)
        ws.write(row, 1, total_dishes, header_style)
        ws.write(row, 2, round(total_proteins, 2), header_style)
        ws.write(row, 3, round(total_fats, 2), header_style)
        ws.write(row, 4, round(total_carbs, 2), header_style)
        ws.write(row, 5, round(total_calories, 2), header_style)
        ws.write(row, 6, total_ingredients, header_style)
        
        # Настраиваем ширину столбцов
        for col in range(7):
            ws.col(col).width = 2000
        
        # Сохраняем файл
        wb.save(output_path)
        print(f"Создан анализ за неделю: {output_path}")
        
        return output_path
    
    def process_all_documents(self):
        """Обрабатывает все документы и создает умные Excel файлы"""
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
                print(f"День {day_number}: найдено {len(dishes)} блюд")
                
                # Сохраняем данные
                all_days_data[day_number] = {'dishes': dishes}
                
                # Создаем умный Excel файл для дня
                self.create_smart_excel(day_number, dishes)
                
            except Exception as e:
                print(f"Ошибка при обработке {filename}: {e}")
        
        # Создаем анализ за неделю
        if all_days_data:
            self.create_weekly_analysis(all_days_data)
        
        return all_days_data

def main():
    """Основная функция"""
    print("=== Умное заполнение Excel файлов ===")
    print("Создаю структурированные отчеты с анализом...")
    
    filler = SmartExcelFiller()
    all_data = filler.process_all_documents()
    
    print(f"\nОбработка завершена!")
    if all_data:
        print(f"Обработано дней: {len(all_data)}")
        print(f"Результаты сохранены в папке: {filler.output_dir}")
        print("\nСозданные файлы:")
        print("- Умные Excel файлы по каждому дню с 4 листами")
        print("- Анализ за неделю")
        print("- Все данные структурированы и готовы к использованию")
    else:
        print("Данные не обработаны. Проверьте папку 'Вордовские_документы'.")

if __name__ == "__main__":
    main()

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Заполнитель Excel файлов-шаблонов
Читает структуру шаблонов и создает заполненные версии
"""

import os
import xlrd
import xlwt
from xlutils.copy import copy
import shutil

class ExcelTemplateFiller:
    def __init__(self):
        self.template_dir = "МЕНЮ требование"
        self.word_dir = "Вордовские_документы"
        self.output_dir = "Готовые_Excel_таблицы"
        
        # Создаем папку для результатов
        if not os.path.exists(self.output_dir):
            os.makedirs(self.output_dir)
    
    def analyze_template(self, template_path):
        """Анализирует структуру шаблона"""
        try:
            print(f"📊 Анализ шаблона: {os.path.basename(template_path)}")
            
            wb = xlrd.open_workbook(template_path)
            template_info = {
                'file_name': os.path.basename(template_path),
                'sheets': []
            }
            
            for i, sheet in enumerate(wb.sheets()):
                sheet_info = {
                    'name': sheet.name,
                    'rows': sheet.nrows,
                    'cols': sheet.ncols,
                    'data': []
                }
                
                # Читаем первые 10 строк для понимания структуры
                for row in range(min(10, sheet.nrows)):
                    row_data = []
                    for col in range(sheet.ncols):
                        cell_value = sheet.cell(row, col).value
                        if isinstance(cell_value, str):
                            cell_value = cell_value.strip()
                        row_data.append(cell_value)
                    sheet_info['data'].append(row_data)
                
                template_info['sheets'].append(sheet_info)
            
            return template_info
            
        except Exception as e:
            print(f"❌ Ошибка при анализе шаблона: {e}")
            return None
    
    def create_filled_excel(self, template_info, day_number):
        """Создает заполненный Excel файл на основе шаблона"""
        try:
            output_file = os.path.join(self.output_dir, f"День_{day_number}_заполненный.xls")
            
            # Создаем новую книгу
            wb = xlwt.Workbook()
            
            for sheet_info in template_info['sheets']:
                ws = wb.add_sheet(sheet_info['name'])
                
                # Копируем структуру из шаблона
                for row_idx, row_data in enumerate(sheet_info['data']):
                    for col_idx, cell_value in enumerate(row_data):
                        if cell_value:
                            ws.write(row_idx, col_idx, cell_value)
                
                # Добавляем тестовые данные (заглушки)
                self.add_sample_data(ws, sheet_info)
            
            wb.save(output_file)
            print(f"✅ Создан файл: {output_file}")
            return True
            
        except Exception as e:
            print(f"❌ Ошибка при создании файла: {e}")
            return False
    
    def add_sample_data(self, worksheet, sheet_info):
        """Добавляет тестовые данные в лист"""
        # Ищем строки с заголовками и добавляем тестовые данные
        for row_idx, row_data in enumerate(sheet_info['data']):
            for col_idx, cell_value in enumerate(row_data):
                if isinstance(cell_value, str):
                    if 'блюдо' in cell_value.lower() or 'продукт' in cell_value.lower():
                        # Добавляем тестовые данные в следующую строку
                        if row_idx + 1 < sheet_info['rows']:
                            worksheet.write(row_idx + 1, col_idx, f"Тестовое блюдо {row_idx}")
                    elif 'масса' in cell_value.lower() or 'вес' in cell_value.lower():
                        # Добавляем тестовые веса
                        if row_idx + 1 < sheet_info['rows']:
                            worksheet.write(row_idx + 1, col_idx, f"100г")
    
    def process_all_templates(self):
        """Обрабатывает все шаблоны"""
        if not os.path.exists(self.template_dir):
            print(f"❌ Папка {self.template_dir} не найдена!")
            return
        
        # Получаем список шаблонов
        template_files = [f for f in os.listdir(self.template_dir) if f.endswith('.XLS')]
        template_files.sort()
        
        print(f"📁 Найдено шаблонов: {len(template_files)}")
        
        # Обрабатываем каждый шаблон
        for i, template_file in enumerate(template_files):
            template_path = os.path.join(self.template_dir, template_file)
            
            # Анализируем шаблон
            template_info = self.analyze_template(template_path)
            if template_info:
                # Создаем заполненную версию
                day_number = i + 1
                self.create_filled_excel(template_info, day_number)
        
        print(f"\n✅ Обработка завершена! Результаты в папке: {self.output_dir}")

def main():
    """Основная функция"""
    print("🔧 ЗАПОЛНЕНИЕ EXCEL ШАБЛОНОВ")
    print("=" * 50)
    
    filler = ExcelTemplateFiller()
    filler.process_all_templates()

if __name__ == "__main__":
    main()

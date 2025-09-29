import os
import xlrd
import xlwt

def process_excel_templates():
    print("Обработка Excel шаблонов")
    
    template_dir = "МЕНЮ требование"
    output_dir = "Готовые_Excel_таблицы"
    
    # Создаем папку для результатов
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
        print(f"Создана папка: {output_dir}")
    
    if not os.path.exists(template_dir):
        print(f"Папка {template_dir} не найдена!")
        return
    
    # Получаем список файлов
    files = [f for f in os.listdir(template_dir) if f.endswith('.XLS')]
    files.sort()
    
    print(f"Найдено файлов: {len(files)}")
    
    # Обрабатываем каждый файл
    for i, file_name in enumerate(files):
        template_path = os.path.join(template_dir, file_name)
        output_path = os.path.join(output_dir, f"День_{i+1}_заполненный.xls")
        
        try:
            print(f"Обрабатываю: {file_name}")
            
            # Читаем шаблон
            wb = xlrd.open_workbook(template_path)
            
            # Создаем новую книгу
            new_wb = xlwt.Workbook()
            
            # Копируем каждый лист
            for sheet_idx, sheet in enumerate(wb.sheets()):
                new_sheet = new_wb.add_sheet(sheet.name)
                
                # Копируем данные
                for row in range(sheet.nrows):
                    for col in range(sheet.ncols):
                        cell_value = sheet.cell(row, col).value
                        if cell_value:
                            new_sheet.write(row, col, cell_value)
                
                # Добавляем тестовые данные
                add_test_data(new_sheet, sheet)
            
            # Сохраняем файл
            new_wb.save(output_path)
            print(f"  Создан: {output_path}")
            
        except Exception as e:
            print(f"  Ошибка: {e}")
    
    print("Обработка завершена!")

def add_test_data(worksheet, original_sheet):
    """Добавляет тестовые данные в лист"""
    # Ищем строки с заголовками
    for row in range(min(10, original_sheet.nrows)):
        for col in range(original_sheet.ncols):
            cell_value = original_sheet.cell(row, col).value
            if isinstance(cell_value, str):
                if 'блюдо' in cell_value.lower() or 'продукт' in cell_value.lower():
                    # Добавляем тестовые данные
                    if row + 1 < original_sheet.nrows:
                        worksheet.write(row + 1, col, f"Тестовое блюдо {row}")
                elif 'масса' in cell_value.lower() or 'вес' in cell_value.lower():
                    # Добавляем тестовые веса
                    if row + 1 < original_sheet.nrows:
                        worksheet.write(row + 1, col, "100г")

if __name__ == "__main__":
    process_excel_templates()

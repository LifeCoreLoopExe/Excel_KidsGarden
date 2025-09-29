import os
import xlrd

print("Тест чтения Excel файлов")
print("Текущая папка:", os.getcwd())

# Проверяем папку с шаблонами
template_dir = "МЕНЮ требование"
if os.path.exists(template_dir):
    print(f"Папка {template_dir} найдена")
    files = os.listdir(template_dir)
    print(f"Файлов в папке: {len(files)}")
    
    # Пробуем прочитать первый файл
    xls_files = [f for f in files if f.endswith('.XLS')]
    if xls_files:
        first_file = os.path.join(template_dir, xls_files[0])
        print(f"Пробуем прочитать: {first_file}")
        
        try:
            wb = xlrd.open_workbook(first_file)
            print(f"Успешно! Листов: {wb.nsheets}")
            
            for i, sheet in enumerate(wb.sheets()):
                print(f"Лист {i+1}: {sheet.name} ({sheet.nrows} строк, {sheet.ncols} столбцов)")
        except Exception as e:
            print(f"Ошибка: {e}")
    else:
        print("XLS файлы не найдены")
else:
    print(f"Папка {template_dir} не найдена")

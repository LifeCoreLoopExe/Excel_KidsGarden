import os
import xlrd

def read_excel_file(file_path):
    try:
        print(f"Читаю файл: {file_path}")
        wb = xlrd.open_workbook(file_path)
        print(f"Количество листов: {wb.nsheets}")
        
        for i, sheet in enumerate(wb.sheets()):
            print(f"Лист {i+1}: {sheet.name}")
            print(f"  Строк: {sheet.nrows}, Столбцов: {sheet.ncols}")
            
            # Показываем первые 3 строки
            for row in range(min(3, sheet.nrows)):
                row_data = []
                for col in range(min(5, sheet.ncols)):
                    cell = sheet.cell(row, col)
                    row_data.append(str(cell.value)[:15])
                print(f"  Строка {row+1}: {' | '.join(row_data)}")
        
        return True
    except Exception as e:
        print(f"Ошибка: {e}")
        return False

# Проверяем папку
excel_dir = "МЕНЮ требование"
if os.path.exists(excel_dir):
    files = [f for f in os.listdir(excel_dir) if f.endswith('.XLS')]
    print(f"Найдено файлов: {len(files)}")
    
    # Читаем первый файл
    if files:
        first_file = os.path.join(excel_dir, files[0])
        read_excel_file(first_file)
else:
    print("Папка не найдена")

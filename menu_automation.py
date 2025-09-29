#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Универсальный скрипт автоматизации меню
Простой запуск всех функций
"""

import os
import sys
from smart_excel_filler import SmartExcelFiller
from fill_existing_excel import ExcelFiller

def show_menu():
    """Показывает меню выбора"""
    print("=" * 50)
    print("    АВТОМАТИЗАЦИЯ МЕНЮ - ГЛАВНОЕ МЕНЮ")
    print("=" * 50)
    print()
    print("Выберите действие:")
    print()
    print("1. Создать умные Excel отчеты (рекомендуется)")
    print("2. Заполнить ваши существующие Excel файлы")
    print("3. Создать базовые Excel файлы")
    print("4. Показать статистику")
    print("5. Выход")
    print()
    print("=" * 50)

def show_statistics():
    """Показывает статистику"""
    print("\n📊 СТАТИСТИКА ОБРАБОТКИ")
    print("=" * 30)
    
    # Проверяем папки
    word_dir = "Вордовские_документы"
    excel_dir = "МЕНЮ требование"
    
    if os.path.exists(word_dir):
        word_files = [f for f in os.listdir(word_dir) if f.endswith('.docx')]
        print(f"Word документов: {len(word_files)}")
    else:
        print("❌ Папка с Word документами не найдена")
    
    if os.path.exists(excel_dir):
        excel_files = [f for f in os.listdir(excel_dir) if f.endswith(('.xls', '.xlsx'))]
        print(f"Excel файлов: {len(excel_files)}")
    else:
        print("❌ Папка с Excel файлами не найдена")
    
    # Проверяем результаты
    result_dirs = [
        "Готовые_Excel_таблицы",
        "../Умные_заполненные_меню",
        "../Заполненные_меню_готовые", 
        "../Заполненные_меню_XLS",
        "../Финальные_отчеты"
    ]
    
    print("\n📁 РЕЗУЛЬТАТЫ:")
    for dir_name in result_dirs:
        if os.path.exists(dir_name):
            files = os.listdir(dir_name)
            print(f"  {dir_name}: {len(files)} файлов")
        else:
            print(f"  {dir_name}: не создана")
    
    print()

def create_smart_reports():
    """Создает умные отчеты"""
    print("\n🚀 Создание умных Excel отчетов...")
    print("=" * 40)
    
    try:
        filler = SmartExcelFiller()
        all_data = filler.process_all_documents()
        
        print(f"\n✅ Готово! Обработано дней: {len(all_data)}")
        print("📁 Результаты в папке: Умные_заполненные_меню/")
        
    except Exception as e:
        print(f"❌ Ошибка: {e}")

def fill_existing_files():
    """Заполняет существующие файлы"""
    print("\n📝 Заполнение ваших Excel файлов...")
    print("=" * 40)
    
    try:
        filler = ExcelFiller()
        all_data = filler.process_all_documents()
        
        print(f"\n✅ Готово! Обработано дней: {len(all_data)}")
        print("📁 Результаты в папке: Заполненные_меню_готовые/")
        
    except Exception as e:
        print(f"❌ Ошибка: {e}")

def create_basic_reports():
    """Создает базовые отчеты"""
    print("\n📊 Создание базовых Excel файлов...")
    print("=" * 40)
    
    try:
        from excel_filler_xls import ExcelFillerXLS
        filler = ExcelFillerXLS()
        all_data = filler.process_all_documents()
        
        print(f"\n✅ Готово! Обработано дней: {len(all_data)}")
        print("📁 Результаты в папке: Заполненные_меню_XLS/")
        
    except Exception as e:
        print(f"❌ Ошибка: {e}")

def main():
    """Основная функция"""
    while True:
        show_menu()
        
        try:
            choice = input("Введите номер (1-5): ").strip()
            
            if choice == "1":
                create_smart_reports()
            elif choice == "2":
                fill_existing_files()
            elif choice == "3":
                create_basic_reports()
            elif choice == "4":
                show_statistics()
            elif choice == "5":
                print("\n👋 До свидания!")
                break
            else:
                print("\n❌ Неверный выбор. Попробуйте снова.")
            
            input("\nНажмите Enter для продолжения...")
            print("\n" + "=" * 50)
            
        except KeyboardInterrupt:
            print("\n\n👋 До свидания!")
            break
        except Exception as e:
            print(f"\n❌ Ошибка: {e}")
            input("\nНажмите Enter для продолжения...")

if __name__ == "__main__":
    main()

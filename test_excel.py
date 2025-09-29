import os
print("Тест Python")
print("Текущая папка:", os.getcwd())
print("Содержимое папки:")
for item in os.listdir("."):
    print(f"  {item}")

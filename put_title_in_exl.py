import os
import json
import sys
from docx import Document
from openpyxl import Workbook
from openpyxl.worksheet.worksheet import Worksheet
from typing import cast


if __name__ == "__main__":

    # Папка, где лежит скрипт
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

    # Файлы ресурсов
    resources = os.path.join(BASE_DIR, "resources")
    template_coordinates = os.path.join(resources, "template_coordinates.json")

    # Загружаем координаты
    with open(template_coordinates, "r", encoding="utf-8") as file:
        coords = json.load(file)
        
    input_files = [f for f in os.listdir(BASE_DIR) if f.endswith(".docx")]
    
        
    if len(input_files) != 1:
        print("⚠️ В папке со скриптом должен находиться ровно ОДИН DOCX-файл.")
        print("   Если хотите обработать новый документ — удалите предыдущий DOCX.")
        print(f"   Найдено файлов: {len(input_files)} → {input_files}")
        sys.exit(0)

    # Находим входной DOCX
    input_file = input_files[0]
    input_path = os.path.join(BASE_DIR, input_file)

    # Имя выходного XLSX
    output_file = input_file.rsplit(".", 1)[0] + ".xlsx"
    output_path = os.path.join(BASE_DIR, output_file)

    # Загружаем документ
    doc = Document(input_path)
    tables = doc.tables
    


    TITLE_TABLE, TITLE_ROW, TITLE_CELL = coords["{TITLE}"]

    wb = Workbook()
    ws = cast(Worksheet, wb.active)

    print(f"Найдено {len(tables)} таблиц.")

    for i, table in enumerate(tables):
        try:
            header_text = table.rows[TITLE_ROW].cells[TITLE_CELL].text.strip()
        except Exception:
            header_text = "(нет данных)"

        ws.append([f"Страница {i + 1}", header_text])

    wb.save(output_path)

    print(f"Готово: {output_file}")

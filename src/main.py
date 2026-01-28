import docx
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os
from datetime import datetime
from deep_translator import GoogleTranslator

# --- НАСТРОЙКИ ---
SOURCE_FILE = r"C:\Users\MaidarG\OneDrive - Science and Technology Foundation\Maidar ajil 2025\2026\01\hiisen agil.docx"
OUTPUT_FILENAME = "Official_Report_Jan2026_Final.docx"

# 1. ОБЯЗАТЕЛЬНЫЙ РАЗДЕЛ (Всегда первый)
SECTION_SYSTEMS = {
    "title_base": "Цахим систем болон вэб сайт",
    "keywords": ["сайт", "website", "база", "database", "систем", "аудит", "audit", "proposal", "тендер", "экспертиз"]
}

# 2. ПЕРЕМЕННЫЕ РАЗДЕЛЫ (Можешь менять этот список каждый месяц)
# Если задач по категории не найдется, раздел просто не создастся
VARIABLE_SECTIONS = {
    "PLANNING": {
        "title_base": "Төлөвлөгөө",
        "keywords": ["план", "төлөвлөгөө", "бюджет", "budget", "төсөв", "санал"]
    },
    "TRAINING": {
        "title_base": "Мэргэжил дээшлүүлэх сургалт",
        "keywords": ["сургалт", "training", "iso", "exam", "экзамен", "сертификат", "kaspersky", "шалгалт"]
    }
}

# 3. ОБЯЗАТЕЛЬНЫЙ РАЗДЕЛ (Всегда последний, собирает всё остальное)
SECTION_SUPPORT = {
    "title_base": "Цаг үеийн бусад ажил"
}

def set_cell_border(cell):
    """Рисуем рамки таблицы"""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    for border_name in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        tag = f'w:{border_name}'
        element = OxmlElement(tag)
        element.set(qn('w:val'), 'single')
        element.set(qn('w:sz'), '4')
        tcPr.append(element)

def translate_to_mongolian(text):
    """Перевод на монгольский"""
    if any(char in text.lower() for char in ['ө', 'ү', 'ё']):
        return text
    try:
        return GoogleTranslator(source='auto', target='mn').translate(text)
    except:
        return text

def create_official_table():
    if not os.path.exists(SOURCE_FILE):
        print(f"❌ Файл не найден: {SOURCE_FILE}")
        return

    print("📂 Читаю задачи...")
    source_doc = docx.Document(SOURCE_FILE)
    
    # --- СОРТИРОВКА ЗАДАЧ ---
    # Создаем "корзины" для задач
    tasks_systems = []
    tasks_variable = {key: [] for key in VARIABLE_SECTIONS}
    tasks_support = []

    for para in source_doc.paragraphs:
        text = para.text.strip()
        if len(text) < 5: continue
        
        text_lower = text.lower()
        found = False
        
        # 1. Проверяем "Системы"
        if any(k in text_lower for k in SECTION_SYSTEMS["keywords"]):
            tasks_systems.append(text)
            continue # Переходим к следующей строке

        # 2. Проверяем переменные разделы
        for key, config in VARIABLE_SECTIONS.items():
            if any(k in text_lower for k in config["keywords"]):
                tasks_variable[key].append(text)
                found = True
                break
        
        if found: continue

        # 3. Всё остальное -> "Поддержка"
        tasks_support.append(text)

    # --- СОЗДАНИЕ ДОКУМЕНТА ---
    print("📝 Генерирую отчет...")
    doc = docx.Document()
    
    # Шапка
    header_text = "МЭДЭЭЛЛИЙН САН, МАРКЕТИНГИЙН ХЭЛТСИЙН\nМЭДЭЭЛЛИЙН САН ХАРИУЦСАН МЭРГЭЖИЛТЭН\nГ. МАЙДАРЫН 2026 ОНЫ 1 ДҮГЭЭР САРЫН ГҮЙЦЭТГЭЛИЙН ТӨЛӨВЛӨГӨӨНИЙ БИЕЛЭЛТ"
    p = doc.add_paragraph(header_text)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in p.runs:
        run.bold = True
        run.font.size = Pt(10)
        run.font.name = 'Arial'

    doc.add_paragraph(datetime.now().strftime("%Y.%m.%d")).alignment = WD_ALIGN_PARAGRAPH.RIGHT

    # Таблица
    table = doc.add_table(rows=1, cols=3)
    table.style = 'Table Grid'
    
    # Заголовки таблицы
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = "Д/д"
    hdr_cells[1].text = "Зорилтыг хэрэгжүүлэх арга хэмжээ"
    hdr_cells[2].text = "Хүрсэн түвшин"
    for c in hdr_cells:
        set_cell_border(c)
        c.paragraphs[0].runs[0].bold = True

    # --- ФУНКЦИЯ ДЛЯ ДОБАВЛЕНИЯ РАЗДЕЛА ---
    current_number = 1

    def add_section_to_table(title_base, tasks_list):
        nonlocal current_number
        if not tasks_list: return # Если задач нет, раздел не создаем
        
        # Заголовок раздела (объединяем ячейки)
        full_title = f"{current_number}. {title_base}"
        row = table.add_row().cells
        row[0].merge(row[2])
        row[0].text = full_title
        row[0].paragraphs[0].runs[0].bold = True
        set_cell_border(row[0])

        # Задачи
        for task in tasks_list:
            mn_text = translate_to_mongolian(task)
            r_cells = table.add_row().cells
            r_cells[0].text = "" # Пусто в первой колонке
            r_cells[1].text = title_base # Повторяем название раздела
            r_cells[2].text = mn_text
            for c in r_cells: set_cell_border(c)
        
        current_number += 1 # Увеличиваем номер для следующего раздела

    # --- ЗАПОЛНЯЕМ ПО ПОРЯДКУ ---
    
    # 1. Системы (Всегда есть)
    add_section_to_table(SECTION_SYSTEMS["title_base"], tasks_systems)

    # 2. Переменные разделы (В том порядке, как они в словаре)
    for key in VARIABLE_SECTIONS:
        add_section_to_table(VARIABLE_SECTIONS[key]["title_base"], tasks_variable[key])

    # 3. Поддержка (Всегда есть)
    add_section_to_table(SECTION_SUPPORT["title_base"], tasks_support)

    # Подпись
    doc.add_paragraph("\n")
    doc.add_paragraph("ТАЙЛАН БИЧСЭН:\t\t\t\t\t\tГ. МАЙДАР")

    output_path = os.path.join(os.path.dirname(SOURCE_FILE), OUTPUT_FILENAME)
    doc.save(output_path)
    print(f"✅ Готово! Файл: {output_path}")

if __name__ == "__main__":
    create_official_table()
    
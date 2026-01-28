import docx
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.section import WD_ORIENT # Для поворота страницы
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os
from datetime import datetime
from deep_translator import GoogleTranslator

# --- НАСТРОЙКИ ---
SOURCE_FILE = r"C:\Users\MaidarG\OneDrive - Science and Technology Foundation\Maidar ajil 2025\2026\01\hiisen agil.docx"
OUTPUT_FILENAME = "Official_Report_Landscape_Final.docx"

# КАТЕГОРИИ
SECTION_SYSTEMS = {
    "key": "SYSTEMS",
    "title": "Цахим систем\nболон вэб сайт",
    "keywords": ["сайт", "website", "база", "database", "систем", "аудит", "audit", "proposal", "тендер", "экспертиз", "проект"]
}
SECTION_TRAINING = {
    "key": "TRAINING",
    "title": "Мэргэжил дээшлүүлэх\nсургалт",
    "keywords": ["сургалт", "training", "iso", "exam", "экзамен", "сертификат", "kaspersky", "шалгалт", "учёба", "курс", "passed"]
}
SECTION_PLANNING = {
    "key": "PLANNING",
    "title": "Төлөвлөгөө",
    "keywords": ["план", "төлөвлөгөө", "бюджет", "budget", "төсөв", "санал", "үнэ", "price"]
}

# Функция для рамок
def set_cell_border(cell):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    for border_name in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        tag = f'w:{border_name}'
        element = OxmlElement(tag)
        element.set(qn('w:val'), 'single')
        element.set(qn('w:sz'), '4')
        tcPr.append(element)

def translate_text(text):
    try:
        return GoogleTranslator(source='auto', target='mn').translate(text)
    except:
        return text

def create_report():
    if not os.path.exists(SOURCE_FILE):
        print(f"❌ Файл не найден: {SOURCE_FILE}")
        return

    print("📂 Анализирую задачи...")
    source_doc = docx.Document(SOURCE_FILE)
    
    # Сортировка
    buckets = {"SYSTEMS": [], "PLANNING": [], "TRAINING": [], "SUPPORT": []}

    for para in source_doc.paragraphs:
        text = para.text.strip()
        if len(text) < 5: continue
        text_lower = text.lower()
        found = False
        for section in [SECTION_TRAINING, SECTION_PLANNING, SECTION_SYSTEMS]:
            if any(k in text_lower for k in section["keywords"]):
                buckets[section["key"]].append(text)
                found = True
                break
        if not found: buckets["SUPPORT"].append(text)

    # --- СОЗДАНИЕ ДОКУМЕНТА ---
    doc = docx.Document()

    # 1. ДЕЛАЕМ АЛЬБОМНУЮ ОРИЕНТАЦИЮ (LANDSCAPE)
    section = doc.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    # Меняем размеры местами (A4 Landscape)
    section.page_width = Cm(29.7)
    section.page_height = Cm(21.0)
    # Поля (отступы)
    section.left_margin = Cm(2.0)
    section.right_margin = Cm(2.0)

    # Шрифт
    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style.font.size = Pt(11)

    # ШАПКА
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run("МЭДЭЭЛЛИЙН САН, МАРКЕТИНГИЙН ХЭЛТСИЙН\n").bold = True
    p.add_run("МЭДЭЭЛЛИЙН САН ХАРИУЦСАН МЭРГЭЖИЛТЭН\n").bold = True
    p.add_run("Г. МАЙДАРЫН 2026 ОНЫ 1 ДҮГЭЭР САРЫН ГҮЙЦЭТГЭЛИЙН ТӨЛӨВЛӨГӨӨНИЙ БИЕЛЭЛТ").bold = True
    
    doc.add_paragraph(datetime.now().strftime("%Y.%m.%d")).alignment = WD_ALIGN_PARAGRAPH.RIGHT

    # ТАБЛИЦА
    table = doc.add_table(rows=1, cols=3)
    table.style = 'Table Grid'
    table.autofit = False 
    
    # Ширина колонок (Для Landscape можно сделать шире)
    table.columns[0].width = Cm(1.5)  # Д/д
    table.columns[1].width = Cm(6.0)  # Категория
    table.columns[2].width = Cm(18.0) # Задачи (самая широкая)

    # Заголовки
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = "Д/д"
    hdr_cells[1].text = "Зорилтыг хэрэгжүүлэх\nарга хэмжээ"
    hdr_cells[2].text = "Хүрсэн түвшин"
    for c in hdr_cells:
        set_cell_border(c)
        c.paragraphs[0].runs[0].bold = True
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

    # --- ФУНКЦИЯ: ОДНА СТРОКА НА КАТЕГОРИЮ ---
    section_counter = 1
    
    def add_single_row_section(title, tasks):
        nonlocal section_counter
        if not tasks: return

        # Создаем ОДНУ строку
        row = table.add_row()
        cells = row.cells
        
        # 1. Номер
        cells[0].text = str(section_counter)
        cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # 2. Название категории
        cells[1].text = title
        cells[1].paragraphs[0].runs[0].bold = True
        
        # 3. Список задач (в одну ячейку)
        # Очищаем ячейку (на всякий случай)
        cells[2].text = "" 
        
        for i, task in enumerate(tasks):
            print(f"   Translating: {task[:15]}...")
            mn_text = translate_text(task)
            
            # Добавляем задачу как параграф внутрь ТОЙ ЖЕ ячейки
            p = cells[2].add_paragraph(f"- {mn_text}")
            # Делаем маленький отступ между задачами, если нужно
            p.paragraph_format.space_after = Pt(2)

        # Выравнивание по вертикали (чтобы текст был посередине высоты)
        for c in cells:
            set_cell_border(c)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

        section_counter += 1

    # ЗАПУСК
    print("🔄 Заполняю таблицу (Landscape)...")
    add_single_row_section(SECTION_SYSTEMS["title"], buckets["SYSTEMS"])
    add_single_row_section(SECTION_PLANNING["title"], buckets["PLANNING"])
    add_single_row_section(SECTION_TRAINING["title"], buckets["TRAINING"])
    add_single_row_section("Цаг үеийн\nбусад ажил", buckets["SUPPORT"])

    # ПОДВАЛ
    doc.add_paragraph("\n")
    doc.add_paragraph("ТАЙЛАН БИЧСЭН:\t\t\t\t\t\tГ. МАЙДАР")
    
    output_path = os.path.join(os.path.dirname(SOURCE_FILE), OUTPUT_FILENAME)
    doc.save(output_path)
    print(f"✅ ОТЧЕТ ГОТОВ!\nФайл: {output_path}")

if __name__ == "__main__":
    create_report()
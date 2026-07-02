from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from .formatter import (
    set_run_font, set_para_fmt, setup_document_styles,
    remove_table_borders, add_toc_field
)


def add_paragraph(doc, text, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                  font_size=14, italic=False, underline=False, bold=False,
                  first_line_indent=Cm(1.25), space_before=0, space_after=6):
    """Добавляет абзац"""
    p = doc.add_paragraph()
    set_para_fmt(p, alignment=alignment, first_line_indent=first_line_indent,
                 space_before=space_before, space_after=space_after)
    run = p.add_run(text)
    set_run_font(run, font_size=font_size, italic=italic, 
                 underline=underline, bold=bold)
    return p


def add_heading(doc, text, level=1):
    """Добавляет заголовок главы"""
    if level == 1:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Pt(0)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(6)
        run = p.add_run(text.upper())
        set_run_font(run, font_size=14, bold=True)
    else:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.first_line_indent = Pt(0)
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(6)
        run = p.add_run(text)
        set_run_font(run, font_size=14, bold=True)
    return p


def add_list(doc, items, numbered=True):
    """Добавляет список"""
    for i, item in enumerate(items, 1):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.first_line_indent = Pt(0)
        p.paragraph_format.left_indent = Cm(1.25)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing_rule = 4  # multiple
        p.paragraph_format.line_spacing = 1.5
        
        prefix = f'{i}. ' if numbered else '– '
        run = p.add_run(prefix + item)
        set_run_font(run, font_size=14)


def add_table(doc, caption, headers, rows):
    """Добавляет таблицу"""
    # Добавляем подпись
    if caption:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.first_line_indent = Pt(0)
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(3)
        run = p.add_run(caption)
        set_run_font(run, font_size=14)
    
    # Создаем таблицу
    table = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    table.style = 'Table Grid'
    
    # Заголовки
    for i, header in enumerate(headers):
        cell = table.cell(0, i)
        cell.paragraphs[0].clear()
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(header)
        set_run_font(run, font_size=12, bold=True)
    
    # Данные
    for r, row_data in enumerate(rows, 1):
        for c, cell_text in enumerate(row_data):
            cell = table.cell(r, c)
            cell.paragraphs[0].clear()
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            run = p.add_run(str(cell_text))
            set_run_font(run, font_size=12)


def add_title_page(doc, meta):
    """Создает титульный лист"""
    # Универсальный титульник - можно доработать под свой ВУЗ
    add_paragraph(doc, meta.get('university', 'УНИВЕРСИТЕТ'),
                  alignment=WD_ALIGN_PARAGRAPH.CENTER,
                  space_after=16, first_line_indent=None)
    
    add_paragraph(doc, 'ДИПЛОМНАЯ РАБОТА',
                  alignment=WD_ALIGN_PARAGRAPH.CENTER,
                  font_size=16, bold=True, space_after=12)
    
    add_paragraph(doc, f'на тему: {meta.get("topic", "ТЕМА")}',
                  alignment=WD_ALIGN_PARAGRAPH.CENTER,
                  space_after=20)
    
    # Подписи
    add_paragraph(doc, f'Студент: {meta.get("student", "ФИО")}',
                  alignment=WD_ALIGN_PARAGRAPH.RIGHT)
    add_paragraph(doc, f'Руководитель: {meta.get("supervisor", "ФИО")}',
                  alignment=WD_ALIGN_PARAGRAPH.RIGHT)
    
    add_paragraph(doc, f'{meta.get("city", "Город")}, {meta.get("year", 2026)}',
                  alignment=WD_ALIGN_PARAGRAPH.CENTER, space_before=20)
    
    doc.add_page_break()
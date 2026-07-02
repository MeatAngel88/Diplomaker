from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


def set_run_font(run, font_size=14, italic=False, underline=False, bold=False):
    """Настройка шрифта для run"""
    run.font.name = 'Times New Roman'
    run.font.size = Pt(font_size)
    run.bold = bold
    run.italic = italic
    run.underline = underline
    
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn('w:eastAsia'), 'Times New Roman')
    rFonts.set(qn('w:ascii'), 'Times New Roman')
    rFonts.set(qn('w:hAnsi'), 'Times New Roman')
    rFonts.set(qn('w:cs'), 'Times New Roman')


def set_para_fmt(p, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                 first_line_indent=None,
                 space_before=0, space_after=6):
    """Настройка абзаца"""
    p.alignment = alignment
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    
    if first_line_indent is not None:
        p.paragraph_format.first_line_indent = first_line_indent
    else:
        p.paragraph_format.first_line_indent = Pt(0)


def setup_document_styles(doc):
    """Настройка документа по ГОСТу"""
    for section in doc.sections:
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(1.5)
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
    
    # Настройка стилей заголовков
    for style_name in ['Heading 1', 'Heading 2']:
        if style_name in doc.styles:
            style = doc.styles[style_name]
            style.font.name = 'Times New Roman'
            style.font.size = Pt(14)
            style.font.bold = False
            style.font.color.rgb = RGBColor(0, 0, 0)
            style.paragraph_format.space_before = Pt(0)
            style.paragraph_format.space_after = Pt(6)
            style.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
            style.paragraph_format.line_spacing = 1.5


def remove_table_borders(table):
    """Убирает границы у таблицы"""
    tbl = table._tbl
    tblBorders = OxmlElement('w:tblBorders')
    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'none')
        tblBorders.append(border)
    tblPr = tbl.tblPr
    if tblPr is not None:
        tblPr.append(tblBorders)


def add_toc_field(doc):
    """Добавляет поле оглавления"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.space_after = Pt(12)
    run = p.add_run('СОДЕРЖАНИЕ')
    set_run_font(run, font_size=14, bold=True)
    
    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.first_line_indent = Pt(0)
    run = paragraph.add_run()
    
    fldChar = OxmlElement('w:fldChar')
    fldChar.set(qn('w:fldCharType'), 'begin')
    run._r.append(fldChar)
    
    instrText = OxmlElement('w:instrText')
    instrText.set(qn('xml:space'), 'preserve')
    instrText.text = 'TOC \\o "1-2" \\h \\z \\u'
    run._r.append(instrText)
    
    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'separate')
    run._r.append(fldChar2)
    
    fldChar3 = OxmlElement('w:fldChar')
    fldChar3.set(qn('w:fldCharType'), 'end')
    run._r.append(fldChar3)
    
    p_note = doc.add_paragraph()
    p_note.paragraph_format.first_line_indent = Pt(0)
    p_note.paragraph_format.space_before = Pt(12)
    run_note = p_note.add_run(
        'После открытия в Word: Ссылки - Обновить таблицу - Обновить все'
    )
    set_run_font(run_note, font_size=11, italic=True)
    run_note.font.color.rgb = RGBColor(128, 128, 128)
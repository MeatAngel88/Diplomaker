import yaml
import argparse
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from .formatter import setup_document_styles, add_toc_field
from .renderers import (
    add_paragraph, add_heading, add_list, add_table, add_title_page
)


# Маппинг строк в enum значения
ALIGNMENT_MAP = {
    'LEFT': WD_ALIGN_PARAGRAPH.LEFT,
    'CENTER': WD_ALIGN_PARAGRAPH.CENTER,
    'RIGHT': WD_ALIGN_PARAGRAPH.RIGHT,
    'JUSTIFY': WD_ALIGN_PARAGRAPH.JUSTIFY,
}


def render_block(doc, block):
    """Рендерит один блок контента"""
    block_type = block.get('type')
    
    if block_type == 'paragraph':
        alignment_str = block.get('alignment', 'JUSTIFY')
        alignment = ALIGNMENT_MAP.get(alignment_str, WD_ALIGN_PARAGRAPH.JUSTIFY)
        
        add_paragraph(
            doc, 
            block.get('text', ''),
            alignment=alignment,
            font_size=block.get('font_size', 14),
            italic=block.get('italic', False),
            bold=block.get('bold', False),
            space_before=block.get('space_before', 0),
            space_after=block.get('space_after', 6)
        )
    
    elif block_type == 'heading':
        add_heading(doc, block.get('text', ''), level=1)
    
    elif block_type == 'subheading':
        add_heading(doc, block.get('text', ''), level=2)
    
    elif block_type == 'list':
        add_list(
            doc, 
            block.get('items', []),
            numbered=block.get('numbered', True)
        )
    
    elif block_type == 'table':
        add_table(
            doc,
            block.get('caption', ''),
            block.get('headers', []),
            block.get('rows', [])
        )
    
    elif block_type == 'page_break':
        doc.add_page_break()


def generate_diploma(config_path, output_path):
    """Генерирует диплом из конфигурации"""
    with open(config_path, 'r', encoding='utf-8') as f:
        data = yaml.safe_load(f)
    
    doc = Document()
    setup_document_styles(doc)
    
    meta = data.get('meta', {})
    add_title_page(doc, meta)
    
    add_toc_field(doc)
    doc.add_page_break()
    
    for block in data.get('content', []):
        render_block(doc, block)
    
    doc.save(output_path)
    print(f'✅ Готово! Файл сохранен: {output_path}')
    print('📌 Не забудь в Word: Ссылки → Обновить таблицу → Обновить все')


def main():
    parser = argparse.ArgumentParser(
        description='Генератор дипломов по ГОСТу'
    )
    parser.add_argument(
        '--config', '-c',
        required=True,
        help='Путь к YAML конфигурации'
    )
    parser.add_argument(
        '--output', '-o',
        default='diploma.docx',
        help='Имя выходного файла (по умолчанию: diploma.docx)'
    )
    
    args = parser.parse_args()
    generate_diploma(args.config, args.output)


if __name__ == '__main__':
    main()
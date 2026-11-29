import os
import sys
import argparse
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, Cm

import config
import math_converter
import docx_utils as utils
from document_builder import add_body
from markdown_parser import strip_front_matter, collapse_display_math, normalize_latex_delimiters


def process_project_folder(project_dir):
    """Сканирует папку проекта и настраивает пути в config."""
    if not os.path.isdir(project_dir):
        print(f"ОШИБКА: Папка '{project_dir}' не найдена.")
        sys.exit(1)

    print(f"Сканирую папку проекта: {project_dir}...")
    files = os.listdir(project_dir)

    # 1. Ищем файл .md или .txt
    md_files = [f for f in files if f.endswith('.md')]
    txt_files = [f for f in files if f.endswith('.txt') and f != 'requirements.txt']
    
    if len(md_files) == 1:
        config.INPUT_MD = os.path.join(project_dir, md_files[0])
    elif len(md_files) > 1:
        print("ОШИБКА: В папке найдено несколько .md файлов. Оставьте только один.")
        sys.exit(1)
    elif len(txt_files) == 1:
        config.INPUT_MD = os.path.join(project_dir, txt_files[0])
    elif len(txt_files) > 1:
        print("ОШИБКА: В папке найдено несколько .txt файлов. Оставьте только один.")
        sys.exit(1)
    else:
        print("ОШИБКА: В папке не найдено ни одного .md или .txt файла.")
        sys.exit(1)

    # 2. Ищем титульный лист (.docx)
    output_filename = os.path.basename(config.OUTPUT_DOCX) if config.OUTPUT_DOCX else "output.docx"
    all_docx = [f for f in files if f.endswith('.docx') and f != output_filename]
    underscore_docx = [f for f in all_docx if f.startswith('_')]
    
    if len(underscore_docx) == 1:
        config.TEMPLATE_DOCX = os.path.join(project_dir, underscore_docx[0])
        print(f"  Найден титульный лист: {underscore_docx[0]}")
    elif len(underscore_docx) > 1:
        print("\nНайдено несколько файлов-титульников (начинаются с '_'):")
        for idx, f in enumerate(underscore_docx): print(f"  {idx + 1}. {f}")
        try:
            choice = int(input("Выберите номер шаблона (по умолчанию 1): ") or "1")
            config.TEMPLATE_DOCX = os.path.join(project_dir, underscore_docx[choice - 1])
        except (ValueError, IndexError):
            config.TEMPLATE_DOCX = os.path.join(project_dir, underscore_docx[0])
    elif len(all_docx) >= 1:
        config.TEMPLATE_DOCX = os.path.join(project_dir, all_docx[0])
    else:
        print("ОШИБКА: В папке не найден файл титульного листа (.docx).")
        sys.exit(1)

    # 3. Настраиваем папку с картинками и выходной файл
    config.IMAGES_DIR = os.path.join(project_dir, "images")
    config.OUTPUT_DOCX = os.path.join(project_dir, "output.docx")

    print(f"  - Входной текст:   {os.path.basename(config.INPUT_MD)}")
    print(f"  - Папка картинок:  {config.IMAGES_DIR}")


def parse_args():
    parser = argparse.ArgumentParser(
        description="Генератор реферата в .docx по ГОСТ.",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter
    )
    parser.add_argument("-p", "--project", default=None,
                        help="Имя папки с проектом (где лежат .md, _Титульник.docx и images)")
    parser.add_argument("-m", "--md", default=None, 
                        help="Путь к конкретному .md/.txt файлу (перекрывает -p)")
    parser.add_argument("-o", "--output", default=None, 
                        help="Имя выходного .docx файла (перекрывает -p)")
    parser.add_argument("-i", "--images", default=None, 
                        help="Путь к папке с картинками (перекрывает -p)")
    parser.add_argument("-t", "--template", default=None, 
                        help="Путь к титульному листу (перекрывает -p)")
    parser.add_argument("--libre", action="store_true", default=None, 
                        help="Включить фиксы для LibreOffice")
    parser.add_argument("--no-libre", action="store_false", dest="libre", 
                        help="Отключить фиксы (чистый документ для MS Word)")
    return parser.parse_args()


def main():
    args = parse_args()
    
    if args.libre is not None:
        config.LIBRE_COMPAT_MODE = args.libre
        
    if args.project:
        process_project_folder(args.project)
        
    if args.md: config.INPUT_MD = args.md
    if args.images: config.IMAGES_DIR = args.images
    if args.template: config.TEMPLATE_DOCX = args.template
    if args.output: config.OUTPUT_DOCX = args.output

    if not os.path.exists(config.INPUT_MD):
        print(f"ОШИБКА: не найден файл '{config.INPUT_MD}'.")
        sys.exit(1)
    if not os.path.exists(config.TEMPLATE_DOCX):
        print(f"ОШИБКА: не найден '{config.TEMPLATE_DOCX}'.")
        sys.exit(1)

    print("=" * 60)
    print(f"pandoc:            {'найден' if math_converter.PANDOC else 'НЕ найден'}")
    print(f"Шаблон:            {config.TEMPLATE_DOCX}")
    print(f"Вход:              {config.INPUT_MD}")
    print(f"Выход:             {config.OUTPUT_DOCX}")
    print("=" * 60)

    with open(config.INPUT_MD, "r", encoding="utf-8") as f:
        text = f.read()

    body = strip_front_matter(text)
    body = normalize_latex_delimiters(body)
    body = collapse_display_math(body)

    doc = Document(config.TEMPLATE_DOCX)

    # 1. Добавляем секцию для текста, если в шаблоне только одна
    if len(doc.sections) == 1:
        doc.add_section(WD_SECTION.NEW_PAGE)

    sec0 = doc.sections[0]
    sec1 = doc.sections[1]

    # 2. Извлекаем текст "Санкт-Петербург"
    city_lines = []
    for p in sec0.first_page_footer.paragraphs:
        clean_text = p.text.replace('\t', ' ').strip()
        if clean_text and not clean_text.isdigit():
            city_lines.append(clean_text)
            
    if not city_lines:
        for p in sec0.footer.paragraphs:
            clean_text = p.text.replace('\t', ' ').strip()
            if clean_text and not clean_text.isdigit():
                city_lines.append(clean_text)

    # 3. НАСТРАИВАЕМ СЕКЦИЮ 0 (ТИТУЛЬНИК)
    sec0.different_first_page_header_footer = False
    
    sec0.footer.is_linked_to_previous = False
    for el in list(sec0.footer._element): sec0.footer._element.remove(el)
    
    if city_lines:
        for line in city_lines:
            # Создаем новый абзац для каждой строки
            p_city = sec0.footer.add_paragraph()
            
            # САМОЕ ВАЖНОЕ: убираем стиль "Footer", который содержит табуляции!
            p_city.style = doc.styles['Normal']
            
            p_city.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_city.paragraph_format.space_before = Pt(0)
            p_city.paragraph_format.space_after = Pt(0)
            p_city.paragraph_format.first_line_indent = Cm(0)
            p_city.paragraph_format.left_indent = Cm(0)
            p_city.paragraph_format.right_indent = Cm(0)
            p_city.paragraph_format.tab_stops.clear_all()
            
            run = p_city.add_run(line)
            utils.set_run_font(run)
    else:
        sec0.footer.add_paragraph()

    sec0.header.is_linked_to_previous = False
    for el in list(sec0.header._element): sec0.header._element.remove(el)
    sec0.header.add_paragraph()


    # 4. НАСТРАИВАЕМ СЕКЦИЮ 1 (ТЕКСТ)
    sec1.different_first_page_header_footer = False

    sec1.header.is_linked_to_previous = False
    for el in list(sec1.header._element): sec1.header._element.remove(el)
    sec1.header.add_paragraph()

    sec1.footer.is_linked_to_previous = False
    for el in list(sec1.footer._element): sec1.footer._element.remove(el)
    
    sectPr1 = sec1._sectPr
    pgNumType = sectPr1.find(qn('w:pgNumType'))
    if pgNumType is None:
        pgNumType = OxmlElement('w:pgNumType')
        sectPr1.insert_element_before(pgNumType, 'w:cols', 'w:formProt', 'w:vAlign', 'w:noEndnote', 'w:titlePg', 'w:textDirection', 'w:bidi', 'w:rtlGutter', 'w:docGrid')
    pgNumType.set(qn('w:start'), '1')

    utils.add_page_number_footer(sec1)

    # =================================================================

    utils.set_default_language(doc)
    utils.ensure_heading_styles(doc)
    utils.configure_heading_styles(doc)
    utils.configure_toc_styles(doc)

    utils.add_toc_page(doc)
    add_body(doc, body)

    utils.force_russian_language_on_all_runs(doc)
    utils.set_update_fields(doc)
    
    doc.save(config.OUTPUT_DOCX)

    print("=" * 60)
    print(f"Готово: {config.OUTPUT_DOCX}")


if __name__ == "__main__":
    main()
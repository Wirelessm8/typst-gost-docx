#!/usr/bin/env python3
"""Типографика modern-g7-32 / ГОСТ для DOCX, полученного из tydo.

Все параметры — флаги; значения по умолчанию соответствуют ГОСТ 7.32-2017
и шаблону modern-g7-32:
  --font-main NAME      шрифт основного стиля        (default: Times New Roman)
  --size-main PT        кегль основного стиля        (default: 14)
  --font-caption NAME   шрифт подписей рис./табл.    (default: Times New Roman)
  --size-caption PT     кегль подписей               (default: 12)
  --size-bib PT         кегль списка литературы      (default: 14)
  --indent CM           отступ первой строки         (default: 1.25)
  --line-spacing X      межстрочный интервал         (default: 1.5)
  --margin-l/r/t/b CM   поля страницы                (default: 3 / 1.5 / 2 / 2)
  --bib-heading TEXT    заголовок списка литературы  (default: СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ)
  --no-bib-heading      не вставлять заголовок библиографии
  --no-page-breaks      не разрывать страницы между главами
                       (аналог add-pagebreaks шаблона; default: разрывы ВКЛ)
"""
import argparse, sys
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# структурные заголовки modern-g7-32 (headings.typ) — центрируются и капсом
STRUCTURAL_TITLES = {
    "список исполнителей", "реферат", "содержание", "термины и определения",
    "перечень сокращений и обозначений", "введение", "заключение",
    "список использованных источников", "приложение", "приложения",
}

def set_font(style, name, size, bold=None, italic=None):
    f = style.font
    f.name = name; f.size = Pt(size)
    if bold is not None: f.bold = bold
    if italic is not None: f.italic = italic
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.find(qn('w:rFonts'))
    if rfonts is None:
        rfonts = OxmlElement('w:rFonts'); rpr.append(rfonts)
    for attr in ('w:ascii', 'w:hAnsi', 'w:cs', 'w:eastAsia'):
        rfonts.set(qn(attr), name)
    for attr in ('w:asciiTheme', 'w:hAnsiTheme', 'w:cstheme', 'w:eastAsiaTheme'):
        if rfonts.get(qn(attr)): del rfonts.attrib[qn(attr)]

def set_par(style, first_line=None, align=None, line=1.5, before=None, after=None):
    pf = style.paragraph_format
    if first_line is not None: pf.first_line_indent = Cm(first_line)
    if align is not None: pf.alignment = align
    if line: pf.line_spacing = line; pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    if before is not None: pf.space_before = Pt(before)
    if after is not None: pf.space_after = Pt(after)

def strip_markup(s):
    """Убрать разметку для сравнения текста заголовка."""
    import re
    s = re.sub(r'\$[^$]*\$', '', s)
    s = re.sub(r'\*([^*]+)\*', r'\1', s)
    return re.sub(r'\s+', ' ', s).strip().lower()

def add_page_number_footer(section, font, size):
    footer = section.footer
    footer.is_linked_to_previous = False
    fp = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    fp.text = ''
    fp.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = fp.add_run()
    el = OxmlElement('w:fldChar'); el.set(qn('w:fldCharType'), 'begin'); run._r.append(el)
    it = OxmlElement('w:instrText'); it.set(qn('xml:space'), 'preserve'); it.text = ' PAGE '
    run._r.append(it)
    el2 = OxmlElement('w:fldChar'); el2.set(qn('w:fldCharType'), 'end'); run._r.append(el2)
    run.font.name = font; run.font.size = Pt(size)

def insert_bib_heading(doc, text):
    """Вставить заголовок библиографии перед первым Bibliography-абзацем."""
    bib_paras = [p for p in doc.paragraphs if p.style.name == 'Bibliography']
    if not bib_paras:
        return False
    first = bib_paras[0]
    # ищем предыдущий абзац, пропуская bookmarkStart/bookmarkEnd и прочие вставки
    node = first._p.getprevious()
    steps = 0
    while node is not None and steps < 6:
        if node.tag == qn('w:p'):
            ptxt = ''.join(t.text or '' for t in node.iter(qn('w:t')))
            if strip_markup(ptxt) == strip_markup(text):
                return False  # заголовок библиографии уже есть
            break
        node = node.getprevious()
        steps += 1
    new_p = doc.add_paragraph(text)
    try:
        new_p.style = doc.styles['Heading 1']
    except KeyError:
        pass  # заголовок без стиля Heading 1 — допустимо
    first._p.addprevious(new_p._p)
    return True

def apply_alignments(doc, opts):
    """Выравнивание по правилам modern-g7-32 (style.typ)."""
    JUST = WD_ALIGN_PARAGRAPH.JUSTIFY
    CENTER = WD_ALIGN_PARAGRAPH.CENTER
    LEFT = WD_ALIGN_PARAGRAPH.LEFT

    def try_style(name):
        try: return doc.styles[name]
        except KeyError: return None

    # 1. Основной текст — выравнивание по ширине (set par(justify: true))
    for name in ('Normal', 'Body Text', 'First Paragraph'):
        st = try_style(name)
        if st is not None:
            st.paragraph_format.alignment = JUST

    # 2. Заголовок статьи — по центру (title page)
    title = try_style('Title')
    if title is not None:
        title.paragraph_format.alignment = CENTER

    # 3. Абзацы с изображениями — по центру (show image: set align(center))
    for p in doc.paragraphs:
        has_image = p._p.findall(qn('w:r') + '/' + qn('w:drawing'))
        if not has_image:
            has_image = p._p.findall(qn('w:r') + '/' + qn('w:object'))
        if has_image:
            p.paragraph_format.alignment = CENTER

    # 4. Подписи рисунков — по центру (как в tydo и PDF)
    for name in ('Caption', 'Image Caption', 'Captioned Figure'):
        st = try_style(name)
        if st is not None:
            st.paragraph_format.alignment = CENTER

    # 5. Табличные ячейки — слева (show table.cell: set align(left))
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    if p.paragraph_format.alignment is None:
                        p.paragraph_format.alignment = LEFT


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('input'); ap.add_argument('output')
    ap.add_argument('--font-main', default='Times New Roman')
    ap.add_argument('--size-main', type=float, default=14)
    ap.add_argument('--font-caption', default='Times New Roman')
    ap.add_argument('--size-caption', type=float, default=12)
    ap.add_argument('--size-bib', type=float, default=14)
    ap.add_argument('--indent', type=float, default=1.25)
    ap.add_argument('--line-spacing', type=float, default=1.5)
    ap.add_argument('--margin-l', type=float, default=3.0)
    ap.add_argument('--margin-r', type=float, default=1.5)
    ap.add_argument('--margin-t', type=float, default=2.0)
    ap.add_argument('--margin-b', type=float, default=2.0)
    ap.add_argument('--bib-heading', default='СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ')
    ap.add_argument('--no-bib-heading', action='store_true')
    ap.add_argument('--no-page-breaks', action='store_true')
    a = ap.parse_args()

    doc = Document(a.input)

    # 1. Поля страницы
    for section in doc.sections:
        section.left_margin = Cm(a.margin_l); section.right_margin = Cm(a.margin_r)
        section.top_margin = Cm(a.margin_t); section.bottom_margin = Cm(a.margin_b)
        if not a.no_page_breaks:
            add_page_number_footer(section, a.font_main, max(a.size_caption - 2, 8))

    # 2. Основные стили
    def try_style(name):
        try: return doc.styles[name]
        except KeyError: return None

    normal = try_style('Normal')
    if normal is not None:
        set_font(normal, a.font_main, a.size_main)
        set_par(normal, first_line=a.indent, line=a.line_spacing)
    for name in ('Body Text', 'First Paragraph'):
        s = try_style(name)
        if s is not None:
            set_font(s, a.font_main, a.size_main)
            set_par(s, first_line=a.indent, line=a.line_spacing)
    compact = try_style('Compact')
    if compact is not None:
        set_font(compact, a.font_main, a.size_main)
        set_par(compact, first_line=None, line=a.line_spacing)
    for name in ('Caption', 'Image Caption', 'Captioned Figure'):
        s = try_style(name)
        if s is not None:
            set_font(s, a.font_caption, a.size_caption, italic=False)
            set_par(s, first_line=None)
    bib = try_style('Bibliography')
    if bib is not None:
        set_font(bib, a.font_main, a.size_bib)
        set_par(bib, first_line=None, line=a.line_spacing)
    title = try_style('Title')
    if title is not None:
        set_font(title, a.font_main, a.size_main + 2, bold=True)
        set_par(title, first_line=None, align=WD_ALIGN_PARAGRAPH.CENTER)
    for i in range(1, 8):
        s = try_style(f'Heading {i}')
        if s is not None:
            set_font(s, a.font_main, a.size_main if i <= 2 else a.size_main - 2, bold=True)
            set_par(s, first_line=None, before=12, after=6)

    # 2b. Выравнивание по правилам шаблона
    apply_alignments(doc, a)

    # 3. Заголовок библиографии
    if not a.no_bib_heading:
        if insert_bib_heading(doc, a.bib_heading):
            print(f"  + вставлен заголовок: {a.bib_heading}")
        else:
            print("  заголовок библиографии уже есть (или нет источников)")

    # 4. Структурные заголовки — по центру капсом (structure-heading-style шаблона)
    for p in doc.paragraphs:
        if p.style.name == 'Heading 1' and strip_markup(p.text) in STRUCTURAL_TITLES:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for r in p.runs:
                r.font.bold = True

    # 5. Разрывы страниц между главами (аналог add-pagebreaks)
    if not a.no_page_breaks:
        n = 0
        for p in doc.paragraphs:
            if p.style.name == 'Heading 1':
                p.paragraph_format.page_break_before = True
                n += 1
        print(f"  + разрывы страниц перед {n} заголовками 1-го уровня")

    # 6. Снять theme-шрифт с run'ов (Word может подставить свой)
    for para in doc.paragraphs:
        for run in para.runs:
            rpr = run._element.find(qn('w:rPr'))
            if rpr is not None:
                rfonts = rpr.find(qn('w:rFonts'))
                if rfonts is not None:
                    for attr in ('w:asciiTheme', 'w:hAnsiTheme', 'w:cstheme', 'w:eastAsiaTheme'):
                        if rfonts.get(qn(attr)): del rfonts.attrib[qn(attr)]

    doc.save(a.output)
    print(f"Стили применены: {a.output}")

if __name__ == "__main__":
    main()

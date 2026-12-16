#!/usr/bin/env python3
"""Восстанавливает figure с grid(...), которые HTML-экспорт Typst потерял.

Typst 0.15.1 HTML-экспорт не рендерит image() внутри grid() (проверено:
0 <img> в HTML). Поэтому convert.sh вызывает этот скрипт после tydo:
он находит в исходнике #figure с grid, извлекает пути картинок и подпись,
находит в DOCX абзац с этой подписью и вставляет таблицу с картинками
перед ней.
"""
import os, re, sys
from docx import Document
from docx.shared import Cm
from docx.oxml.ns import qn

def normalize(s):
    s = re.sub(r'Рисунок\s*\d+\s*[—\-–]\s*', '', s)
    s = re.sub(r'[\s\u00a0]+', ' ', s).strip().lower()
    s = ''.join(ch for ch in s if ch not in '"\'«»:;,.!?()«»“”‘’')
    return s

def find_grid_figures(src_text):
    """Возвращает список (caption_text, [image_paths]) для figure с grid."""
    out = []
    i = 0
    while True:
        m = re.compile(r'#figure\(').search(src_text, i)
        if not m: break
        # балансировка скобок
        depth, j = 0, m.end() - 1
        while j < len(src_text):
            c = src_text[j]
            if c == '(': depth += 1
            elif c == ')':
                depth -= 1
                if depth == 0: break
            j += 1
        block = src_text[m.end():j]
        if 'grid(' in block:
            imgs = re.findall(r'image\(\s*"([^"]+)"', block)
            cm = re.search(r'caption:\s*\[(.*?)\]', block, re.S)
            cap = cm.group(1) if cm else ''
            cap = re.sub(r'\$[^$]*\$', '', cap)          # убрать инлайн-формулы
            cap = re.sub(r'\*([^*]+)\*', r'\1', cap)      # убрать bold
            cap = re.sub(r'#[a-z-]+\([^)]*\)', '', cap)   # убрать функции
            cap = re.sub(r'\s+', ' ', cap).strip()
            out.append((cap, imgs))
        i = j + 1
    return out

def main():
    if len(sys.argv) < 4 or len(sys.argv) > 5:
        print("Использование: repair_grids.py input.typ input.docx output.docx [root]")
        sys.exit(2)
    src, src_docx, dst = sys.argv[1], sys.argv[2], sys.argv[3]
    root = sys.argv[4] if len(sys.argv) > 4 else os.path.dirname(os.path.abspath(src))
    src_text = open(src, encoding='utf-8').read()
    figs = find_grid_figures(src_text)
    if not figs:
        print("grid-фигур не найдено — пропуск")
        if os.path.abspath(src_docx) != os.path.abspath(dst):
            os.system(f'cp "{src_docx}" "{dst}"')
        return
    doc = Document(src_docx)
    repaired = 0
    for cap, imgs in figs:
        ncap = normalize(cap)
        target = None
        for p in doc.paragraphs:
            if normalize(p.text) == ncap or (ncap and ncap[:40] in normalize(p.text)):
                target = p; break
        if target is None:
            print(f"  ! подпись не найдена в DOCX: {cap[:50]}")
            continue
        paths = [os.path.join(root, im.lstrip('./')) for im in imgs]
        paths = [p for p in paths if os.path.exists(p)]
        if not paths:
            print(f"  ! файлы картинок не найдены: {imgs}")
            continue
        tbl = doc.add_table(rows=1, cols=len(paths))
        target._p.addprevious(tbl._tbl)
        for idx, (cell, path) in enumerate(zip(tbl.rows[0].cells, paths)):
            para = cell.paragraphs[0]
            run = para.add_run()
            run.add_picture(path, width=Cm(7.5 if len(paths) == 1 else 6.5))
        repaired += 1
        print(f"  + восстановлен figure: {cap[:50]} ({len(paths)} карт.)")
    doc.save(dst)
    print(f"Результат: восстановлено {repaired} из {len(figs)}")

if __name__ == "__main__":
    main()

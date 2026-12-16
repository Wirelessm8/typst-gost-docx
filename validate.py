#!/usr/bin/env python3
"""Валидация DOCX: сравнение ожиданий из исходника Typst с результатом."""
import re, sys, zipfile

def src_stats(path):
    text = open(path, encoding="utf-8").read()
    text = re.sub(r"//[^\n]*", "", text)
    display_math = len(re.findall(r"(?m)^\s*\$[^$].*\$\s*$", text))
    inline_math = len(re.findall(r"(?<!\$)\$(?!\$)[^$]+\$(?!\$)", text))
    images = len(re.findall(r"\bimage\(", text))
    tables = len(re.findall(r"#table\(", text))
    return display_math, inline_math, images, tables

def docx_stats(path):
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        xml = z.read("word/document.xml").decode("utf-8", "replace")
    text = re.sub(r"<[^>]+>", "", xml)
    return {
        "paragraphs": xml.count("<w:p>") + xml.count("<w:p "),
        "tables": xml.count("<w:tbl>"),
        "images": len([n for n in names if n.startswith("word/media/")]),
        "omath": xml.count("<m:oMath"),
        "bookmarks": xml.count("<w:bookmarkStart"),
        "text_len": len(text),
    }

def main():
    if len(sys.argv) != 3:
        print("Использование: validate.py input.typ output.docx"); sys.exit(2)
    src, out = sys.argv[1], sys.argv[2]
    dm, im, imgs, tbls = src_stats(src)
    d = docx_stats(out)
    print(f"Источник: display-формул={dm}, inline={im}, image()={imgs}, #table={tbls}")
    print(f"DOCX:      абзацев={d['paragraphs']}, таблиц={d['tables']}, "
          f"картинок={d['images']}, oMath={d['omath']}, меток={d['bookmarks']}, "
          f"текст={d['text_len']} симв.")
    problems = []
    if d["paragraphs"] == 0: problems.append("DOCX не содержит абзацев")
    if d["text_len"] < 100: problems.append("DOCX почти пуст")
    if dm > 0 and d["omath"] == 0:
        problems.append(f"В источнике {dm} display-формул, в DOCX 0 oMath (формулы потеряны!)")
    if imgs > 0 and d["images"] == 0:
        problems.append(f"В источнике {imgs} изображений, в DOCX 0 медиафайлов")
    if tbls > 0 and d["tables"] == 0:
        problems.append(f"В источнике {tbls} таблиц, в DOCX 0 таблиц")
    if problems:
        for p in problems: print("ПРОБЛЕМА:", p)
        sys.exit(1)
    print("ВАЛИДАЦИЯ ПРОЙДЕНА")
    sys.exit(0)

if __name__ == "__main__":
    main()

# -*- coding: utf-8 -*-
"""Точная проверка вёрстки готового .docx: считаем страницы по метрикам Word.

Читаем реальные абзацы из файла (а не из content.py), учитываем:
размер шрифта, межстрочный интервал, отступы, красную строку, поля страницы,
pageBreakBefore, таблицу и её подпись.
"""
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Emu

from check_layout import (A4_W, A4_H, text_width_pt, wrap_lines, line_height)

import os
_HERE = os.path.dirname(os.path.abspath(__file__))
SRC = sys.argv[1] if len(sys.argv) > 1 else os.path.join(_HERE, "..", "output", "Реферат_Критики_о_Отцах_и_детях.docx")


def twips(v):
    return (v.pt if v is not None else 0)


def main():
    doc = Document(SRC)

    sec = doc.sections[-1]
    left = sec.left_margin.pt
    right = sec.right_margin.pt
    top = sec.top_margin.pt
    bottom = sec.bottom_margin.pt
    content_w = sec.page_width.pt - left - right
    body_h = sec.page_height.pt - top - bottom

    pages = []
    used = 0.0
    info = []

    def newpage():
        nonlocal used
        pages.append(used)
        used = 0.0

    def add(h, what, break_before=False, keep_next_h=0.0):
        nonlocal used
        if break_before:
            newpage()
        # перенос, если не влезает вместе с «неразрывным» следующим блоком
        if used + h + keep_next_h > body_h:
            newpage()
        used += h
        info.append((what, round(h, 1), round(used, 1)))

    # ── обходим тело в порядке документа ──
    body = doc.element.body
    t_id = 0
    tbl_idx = 0
    tables = doc.tables

    for child in body.iterchildren():
        if child.tag == qn("w:tbl"):
            # таблица: 7 строк, ~2 строки текста 11pt, + отступы ячеек
            t = tables[tbl_idx]
            tbl_idx += 1
            rows_h = 0.0
            for row in t.rows:
                max_lines = 1
                for cell in row.cells:
                    cell_w = cell.width.pt if cell.width else 120
                    txt = cell.text
                    sizes = [r.font.size.pt for p in cell.paragraphs
                             for r in p.runs if r.font.size]
                    sz = sizes[0] if sizes else 11
                    n = wrap_lines(txt, sz, cell_w - 11, 0)
                    max_lines = max(max_lines, n)
                rows_h += max_lines * 11 * 1.15 * 1.0 + 4
            add(rows_h, f"ТАБЛИЦА ({rows_h:.0f} pt)")
            continue

        if child.tag != qn("w:p"):
            continue

        # абзац
        from docx.text.paragraph import Paragraph
        par = Paragraph(child, doc)

        text = par.text
        sizes = [r.font.size.pt for r in par.runs if r.font.size]
        sz = sizes[0] if sizes else 14
        ls = par.paragraph_format.line_spacing or 1.5
        before = twips(par.paragraph_format.space_before)
        after = twips(par.paragraph_format.space_after)
        pbb = par.paragraph_format.page_break_before
        fli = (par.paragraph_format.first_line_indent.pt
               if par.paragraph_format.first_line_indent else 0)
        li = par.paragraph_format.left_indent.pt if par.paragraph_format.left_indent else 0
        ri = par.paragraph_format.right_indent.pt if par.paragraph_format.right_indent else 0

        avail = content_w - li - ri
        if not text.strip():
            add(before + sz * 1.15 * ls + after, "пустой", break_before=pbb)
            continue

        n = wrap_lines(text, sz, avail, fli)
        h = before + n * sz * 1.15 * ls + after
        add(h, f"{text[:45]}…", break_before=pbb)

    pages.append(used)

    print(f"Файл: {SRC}")
    print(f"Площадь текста: {content_w:.0f}×{body_h:.0f} pt "
          f"(поля {top:.0f}/{bottom:.0f}/{left:.0f}/{right:.0f})")
    print(f"Страниц в документе: {len(pages) + 1} (1 титул + {len(pages)} тела)")
    for i, u in enumerate(pages, 2):
        flag = "  ← недозаполнена" if u < body_h * 0.25 else ""
        print(f"  стр.{i:2d}: {u/body_h*100:5.1f}%{flag}")
    empties = [i for i, u in enumerate(pages, 2) if u < 1]
    if empties:
        print("!! пустые страницы:", empties)


if __name__ == "__main__":
    main()

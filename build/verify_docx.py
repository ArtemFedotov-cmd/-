# -*- coding: utf-8 -*-
"""Точная проверка вёрстки .docx: страницы, заполнение, «висячие» заголовки.

Моделирует то, что делает Word:
  • поля, размер шрифта, межстрочный интервал, отступы;
  • keep_with_next — заголовок не остаётся в конце страницы без текста;
  • widow/orphan control — не оставляет одну строку абзаца на странице;
  • page_break_before — принудительный разрыв.
"""
import os
import sys

from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from check_layout import wrap_lines  # noqa: E402

_HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT = os.path.join(_HERE, "..", "output", "Реферат_Критики_о_Отцах_и_детях.docx")


def block_height(par, content_w):
    sizes = [r.font.size.pt for r in par.runs if r.font.size]
    sz = sizes[0] if sizes else 14
    ls = par.paragraph_format.line_spacing or 1.5
    before = par.paragraph_format.space_before.pt if par.paragraph_format.space_before else 0
    after = par.paragraph_format.space_after.pt if par.paragraph_format.space_after else 0
    fli = (par.paragraph_format.first_line_indent.pt
           if par.paragraph_format.first_line_indent else 0)
    li = par.paragraph_format.left_indent.pt if par.paragraph_format.left_indent else 0
    ri = par.paragraph_format.right_indent.pt if par.paragraph_format.right_indent else 0
    lh = sz * 1.15 * ls
    n = wrap_lines(par.text, sz, content_w - li - ri, fli) if par.text.strip() else 1
    return before + n * lh + after, n, lh


def next_content(par):
    """Следующий непустой абзац в той же секции — для keep_with_next."""
    nxt = par._p.getnext()
    while nxt is not None:
        if nxt.tag == qn("w:sectPr"):
            return None
        if nxt.tag == qn("w:tbl"):
            return None
        if nxt.tag == qn("w:p"):
            # абзац, завершающий секцию (внутри pPr есть sectPr), — тоже граница
            ppr = nxt.find(qn("w:pPr"))
            if ppr is not None and ppr.find(qn("w:sectPr")) is not None:
                return None
            p2 = Paragraph(nxt, par._parent)
            if p2.text.strip():
                return p2
        nxt = nxt.getnext()
    return None


def layout(path, verbose=True, bh_override=None):
    doc = Document(path)
    sec = doc.sections[-1]
    cw = sec.page_width.pt - sec.left_margin.pt - sec.right_margin.pt
    bh = bh_override or (sec.page_height.pt - sec.top_margin.pt - sec.bottom_margin.pt)

    pages = [{"items": [], "h": 0.0}]
    tables = doc.tables
    ti = 0

    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:tbl"):
            t = tables[ti]
            ti += 1
            # Word разрывает таблицу ПО СТРОКАМ (между строками), поэтому
            # считаем построчно, а не переносим таблицу целиком.
            for row in t.rows:
                best = 1
                for cell in row.cells:
                    w = cell.width.pt if cell.width else 120
                    sizes = [r.font.size.pt for p in cell.paragraphs
                             for r in p.runs if r.font.size]
                    sz = sizes[0] if sizes else 11
                    best = max(best, wrap_lines(cell.text, sz, w - 11, 0))
                rh = best * sz * 1.15 + 4
                if pages[-1]["h"] + rh > bh and pages[-1]["h"] > 0:
                    pages.append({"items": [], "h": 0.0})
                pages[-1]["h"] += rh
                pages[-1]["items"].append("<ТАБЛИЦА>")
            continue

        if child.tag != qn("w:p"):
            continue

        par = Paragraph(child, doc)
        h, n, lh = block_height(par, cw)
        _sz = ([r.font.size.pt for r in par.runs if r.font.size] or [14])[0]
        _af = par.paragraph_format.space_after
        _bf = par.paragraph_format.space_before
        before_after = (_bf.pt if _bf else 0) + (_af.pt if _af else 0)
        pbb = par.paragraph_format.page_break_before
        # разрыв в конце ЭТОГО абзаца → разрыв ПОСЛЕ него
        br_after = any(br.get(qn("w:type")) == "page" for br in child.iter(qn("w:br")))

        # keep_with_next: заголовок не должен отрываться от первой строки
        # следующего абзаца — добавляем только одну строку, как делает Word
        if par.paragraph_format.keep_with_next and par.text.strip():
            nxt = next_content(par)
            if nxt is not None:
                _, _, lh_next = block_height(nxt, cw)
                h = h + lh_next

        ppr = child.find(qn("w:pPr"))
        ends_section = ppr is not None and ppr.find(qn("w:sectPr")) is not None

        # page_break_before — разрыв ДО этого абзаца
        if pbb and pages[-1]["h"] > 0:
            pages.append({"items": [], "h": 0.0})

        # ── Word разрывает абзац ПО СТРОКАМ ───────────────────────────
        # (widow/orphan: минимум 2 строки снизу и 2 сверху)
        if pages[-1]["h"] + h > bh and pages[-1]["h"] > 0:
            remaining = bh - pages[-1]["h"]
            fits = int((remaining - before_after) // lh) if lh else 0
            can_split = (n >= 4 and fits >= 2 and (n - fits) >= 2
                         and not par.paragraph_format.keep_with_next)
            if can_split:
                pages[-1]["h"] += before_after + fits * lh
                pages[-1]["items"].append(par.text[:58] + "…")
                pages.append({"items": [], "h": 0.0})
                _a = par.paragraph_format.space_after
                h = (n - fits) * lh + (_a.pt if _a else 0)
            else:
                pages.append({"items": [], "h": 0.0})
                # висячий подзаголовок: заголовок не остаётся последним на странице
                if (par.paragraph_format.keep_with_next and par.text.strip()
                        and (bh - h) < lh * 1.2):
                    pages[-1]["h"] += h
                    pages[-1]["items"].append(par.text[:58])
                    continue

        pages[-1]["h"] += h
        pages[-1]["items"].append(par.text[:58] if par.text.strip() else "·")

        # sectPr внутри абзаца = конец секции ПОСЛЕ этого абзаца
        if ends_section or br_after:
            pages.append({"items": [], "h": 0.0})

    if verbose:
        print(f"Файл: {os.path.basename(path)}")
        print(f"Площадь текста: {cw:.0f}×{bh:.0f} pt")
        print(f"Страниц: {len(pages)}")
        bad = []
        for i, pg in enumerate(pages, 1):
            pct = pg["h"] / bh * 100
            mark = ""
            if pct < 30:
                mark = "  ← почти пустая"
                bad.append(i)
            print(f"  стр.{i:2d}: {pct:5.1f}%  ({len(pg['items'])} блоков){mark}")
        if bad:
            print(f"!! недозаполненные страницы: {bad}")
        return pages, bh
    return pages, bh


if __name__ == "__main__":
    src = sys.argv[1] if len(sys.argv) > 1 else DEFAULT
    layout(src)

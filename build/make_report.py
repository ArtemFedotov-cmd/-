# -*- coding: utf-8 -*-
"""Сборка реферата в .docx по требованиям кафедры.

Формат: Times New Roman 14 pt, интервал 1,5, поля 2/2/3/1 см,
выравнивание по ширине, абзацный отступ 1,25 см, нумерация страниц внизу справа,
титульный лист без номера.
"""
import os
import re
import sys

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import content as C  # noqa: E402

OUT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                   "output", "Реферат_Критики_о_Отцах_и_детях.docx")

FONT = "Times New Roman"
INDENT = Cm(1.25)
LINE = 1.5
PT_PER_CM = 28.3465  # 1 см в пунктах


# ─────────────────────────── вспомогательные ───────────────────────────
def set_run(run, size=14, bold=False, italic=False, color=None, font=FONT):
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    if color:
        run.font.color.rgb = color
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), font)
    return run


def para(doc, text="", size=14, bold=False, italic=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
         first_line=None, left=None, right=None, before=0, after=0,
         spacing=LINE, keep_with_next=False, color=None):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = align
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if spacing is not None:
        pf.line_spacing = spacing
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    if first_line is not None:
        pf.first_line_indent = first_line
    if left is not None:
        pf.left_indent = left
    if right is not None:
        pf.right_indent = right
    pf.keep_with_next = keep_with_next
    pf.widow_control = True
    if text:
        set_run(p.add_run(text), size=size, bold=bold, italic=italic, color=color)
    return p


def add_page_number_footer(section):
    """Номер страницы внизу справа, Times New Roman 14."""
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run()
    set_run(run, size=14)
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    txt = OxmlElement("w:t")
    txt.text = "2"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    for el in (fld_begin, instr, fld_sep, txt, fld_end):
        run._r.append(el)


def clear_footer(section):
    section.footer.is_linked_to_previous = False
    for p in section.footer.paragraphs:
        p.text = ""


def hrule(paragraph, size=8, color="000000"):
    """Горизонтальная линия под абзацем (для титульного листа)."""
    pPr = paragraph._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), color)
    pbdr.append(bottom)
    pPr.append(pbdr)



def break_before(paragraph, doc):
    """Явный разрыв страницы перед абзацем — без лишнего абзаца-держателя.

    Дописываем <w:br w:type="page"/> в конец предыдущего абзаца: это самый
    совместимый способ (Google Docs, WPS, Word, LibreOffice понимают его
    одинаково), и он не создаёт пустых строк. Если предыдущего абзаца нет
    (заголовок сразу после sectPr), добавляем отдельный минимальный абзац.
    """
    prev = paragraph._p.getprevious()
    if prev is not None and prev.tag == qn("w:p"):
        # последний run предыдущего абзаца (или создаём run)
        runs = prev.findall(qn("w:r"))
        if runs:
            run = runs[-1]
        else:
            run = OxmlElement("w:r")
            prev.append(run)
        br = OxmlElement("w:br")
        br.set(qn("w:type"), "page")
        run.append(br)
    else:
        brk = doc.add_paragraph()
        brk.paragraph_format.space_before = Pt(0)
        brk.paragraph_format.space_after = Pt(0)
        brk.paragraph_format.line_spacing = 1.0
        r = brk.add_run()
        r.font.size = Pt(1)
        br = OxmlElement("w:br")
        br.set(qn("w:type"), "page")
        r._r.append(br)
        paragraph._p.addprevious(brk._p)
    # на всякий случай дублируем стандартным свойством
    paragraph.paragraph_format.page_break_before = True


# ─────────────────────────── документ ───────────────────────────
def build():
    doc = Document()

    # базовый стиль
    normal = doc.styles["Normal"]
    normal.font.name = FONT
    normal.font.size = Pt(14)
    rpr = normal.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), FONT)
    normal.paragraph_format.line_spacing = LINE
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.space_before = Pt(0)

    # ── секция 1: титульный лист (без номера страницы) ──
    s1 = doc.sections[0]
    s1.page_width, s1.page_height = Cm(21), Cm(29.7)
    s1.top_margin, s1.bottom_margin = Cm(2), Cm(2)
    s1.left_margin, s1.right_margin = Cm(3), Cm(1)
    s1.header_distance, s1.footer_distance = Cm(1.27), Cm(1.27)
    s1.different_first_page_header_footer = False

    # ── ТИТУЛЬНЫЙ ЛИСТ ────────────────────────────────────────────────
    # Никаких абзацев-«распорок»: нужные просветы задаются полями абзаца,
    # поэтому на листе нет пустых строк, которые «гуляют» при печати.
    t = para(doc, C.UNIVERSITY_1, size=12, align=WD_ALIGN_PARAGRAPH.CENTER,
             spacing=1.0, after=0)
    para(doc, C.UNIVERSITY_2, size=12, align=WD_ALIGN_PARAGRAPH.CENTER,
         spacing=1.0, after=8)
    ul = para(doc, "", size=10, spacing=1.0, after=0)
    hrule(ul)

    para(doc, "Реферат по литературе", size=16, bold=True,
         align=WD_ALIGN_PARAGRAPH.CENTER, spacing=1.0,
         before=PT_PER_CM * 3.6, after=2)
    para(doc, "(шифр и наименование специальности)", size=12,
         align=WD_ALIGN_PARAGRAPH.CENTER, spacing=1.0, after=0)

    para(doc, "Тема:", size=14, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT,
         spacing=1.0, before=PT_PER_CM * 3.2, after=4)
    para(doc, C.TITLE, size=14, bold=True,
         align=WD_ALIGN_PARAGRAPH.CENTER, spacing=1.0, after=0)

    # блок «Выполнил / Проверил» — справа
    right = Cm(7.6)
    rows = (("Выполнил:", PT_PER_CM * 6.2),
            ("студент гр. ______________________", 0),
            ("Проверил преподаватель", PT_PER_CM * 0.9),
            (C.TEACHER, 0))
    for txt, gap in rows:
        para(doc, txt, size=14, align=WD_ALIGN_PARAGRAPH.LEFT, left=right,
             spacing=1.0, before=gap, after=0)

    para(doc, "Нижний Новгород", size=14, align=WD_ALIGN_PARAGRAPH.CENTER,
         spacing=1.0, before=PT_PER_CM * 2.7, after=0)
    para(doc, "2025", size=14, align=WD_ALIGN_PARAGRAPH.CENTER,
         spacing=1.0, after=0)

    # ── секция 2: сам реферат (сквозная нумерация с 2) ──
    s2 = doc.add_section(WD_SECTION.NEW_PAGE)
    # add_section дописывает пустой абзац-держатель sectPr; он оказывается
    # последним на титуле и уводит «2025» на новую страницу. Удаляем его:
    # sectPr переносим в абзац «2025».
    _body = doc.element.body
    _paras = [el for el in _body.iterchildren() if el.tag == qn("w:p")]
    if len(_paras) >= 2:
        _holder, _prev = _paras[-1], _paras[-2]
        _holder_ppr = _holder.find(qn("w:pPr"))
        _prev_ppr = _prev.find(qn("w:pPr"))
        if (_holder_ppr is not None and _holder.find(qn("w:r")) is None
                and _holder_ppr.find(qn("w:sectPr")) is not None):
            _prev_ppr.append(_holder_ppr.find(qn("w:sectPr")))
            _body.remove(_holder)
    s2.page_width, s2.page_height = Cm(21), Cm(29.7)
    s2.top_margin, s2.bottom_margin = Cm(2), Cm(2)
    s2.left_margin, s2.right_margin = Cm(3), Cm(1)
    s2.header_distance, s2.footer_distance = Cm(1.27), Cm(1.27)
    s2.footer.is_linked_to_previous = False
    add_page_number_footer(s2)

    first_heading = True
    for kind, value in C.BODY:
        if kind == "pagebreak":
            continue

        if kind == "h1":
            # каждый крупный раздел — с новой страницы
            h = para(doc, value, size=14, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
                     first_line=None, before=0, after=8, keep_with_next=True)
            if first_heading:
                first_heading = False          # секция 2 уже начата с новой страницы
            else:
                break_before(h, doc)

        elif kind == "h2":
            para(doc, value, size=14, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT,
                 first_line=None, before=10, after=4, keep_with_next=True)

        elif kind == "p":
            para(doc, value, size=14, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                 first_line=INDENT, after=0)

        elif kind == "q":
            para(doc, value, size=14, italic=True, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                 left=Cm(1.0), right=Cm(1.0), first_line=INDENT, before=4, after=0)

        elif kind == "src":
            para(doc, value, size=12, italic=False, align=WD_ALIGN_PARAGRAPH.RIGHT,
                 left=Cm(1.0), right=Cm(1.0), before=0, after=6)

        elif kind == "li":
            par = para(doc, "– " + value, size=14, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                       first_line=Cm(-0.6), left=Cm(1.25), after=0)
            par.paragraph_format.line_spacing = 1.5

        elif kind == "num":
            m = re.match(r"^(\d+)\.\s*(.*)$", value)
            para(doc, value, size=14, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                 first_line=INDENT, after=0)

        elif kind == "table":
            # по ГОСТ 7.32 подпись таблицы — над таблицей
            para(doc, "Таблица 1 — Отклики на роман «Отцы и дети» (1862–1869)",
                 size=11, align=WD_ALIGN_PARAGRAPH.LEFT, first_line=None,
                 before=8, after=3, spacing=1.0, keep_with_next=True)
            add_table(doc, value)

    doc.save(OUT)
    print("saved:", OUT)


def add_table(doc, rows):
    n_rows, n_cols = len(rows), len(rows[0])
    table = doc.add_table(rows=n_rows, cols=n_cols)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True

    widths = [Cm(3.3), Cm(3.6), Cm(3.4), Cm(6.5)]
    for r_i, row in enumerate(rows):
        for c_i, cell_text in enumerate(row):
            cell = table.cell(r_i, c_i)
            cell.width = widths[c_i]
            cell.text = ""
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0.5)
            p.paragraph_format.space_after = Pt(0.5)
            p.paragraph_format.line_spacing = 1.0
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            run = p.add_run(cell_text)
            set_run(run, size=10, bold=(r_i == 0))
    # шапка повторяется при переносе
    tr = table.rows[0]._tr
    trPr = tr.get_or_add_trPr()
    tblHeader = OxmlElement("w:tblHeader")
    tblHeader.set(qn("w:val"), "true")
    trPr.append(tblHeader)


if __name__ == "__main__":
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    build()

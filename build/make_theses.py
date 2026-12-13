# -*- coding: utf-8 -*-
"""Тезисы и памятка к защите — без заготовленного текста.

Лёгкий запасной файл на случай, если не подойдёт план с готовым текстом:
только опорные тезисы и.keyword-памятки, без тайминга, подсказок,
готовых ответов и чеклистов. Формат: .docx, Times New Roman, поля 2 см.
"""
import os

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

OUT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                   "output", "Защита_реферата_тезисы_памятка.docx")

FONT = "Times New Roman"
ACCENT = RGBColor(0x1F, 0x3C, 0x8A)
GREY = RGBColor(0x5A, 0x5A, 0x5A)


def run_fmt(run, size=14, bold=False, italic=False, color=None):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    if color is not None:
        run.font.color.rgb = color
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(a), FONT)


def p(doc, text="", size=14, bold=False, italic=False, color=None,
      align=WD_ALIGN_PARAGRAPH.LEFT, before=0, after=4, spacing=1.15):
    par = doc.add_paragraph()
    pf = par.paragraph_format
    pf.alignment = align
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = spacing
    if text:
        run_fmt(par.add_run(text), size, bold, italic, color)
    return par


def h1(doc, text):
    p(doc, text.upper(), size=14, bold=True, color=ACCENT, before=12, after=4,
      spacing=1.0)


def item(doc, lead, cue, size=13):
    """Тезис: жирное начало + keyword-памятка через тире."""
    par = doc.add_paragraph()
    pf = par.paragraph_format
    pf.left_indent = Cm(0.8)
    pf.first_line_indent = Cm(-0.4)
    pf.space_before = Pt(0)
    pf.space_after = Pt(3)
    pf.line_spacing = 1.15
    if lead:
        run_fmt(par.add_run("— " + lead + " "), size, bold=True, color=ACCENT)
        run_fmt(par.add_run(cue), size)
    else:
        run_fmt(par.add_run("— " + cue), size)


def build():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.top_margin = sec.bottom_margin = Cm(2)
    sec.left_margin = sec.right_margin = Cm(2)

    st = doc.styles["Normal"]
    st.font.name = FONT
    st.font.size = Pt(14)
    rpr = st.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(a), FONT)

    # ── шапка ──
    p(doc, "ТЕЗИСЫ И ПАМЯТКА К ЗАЩИТЕ", size=16, bold=True, color=ACCENT,
      align=WD_ALIGN_PARAGRAPH.CENTER, after=2, spacing=1.0)
    p(doc, "Критики о романе И. С. Тургенева «Отцы и дети» · тема № 16",
      size=13, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, after=10, spacing=1.0)

    # ── 1. вход ──
    h1(doc, "1. Вход")
    item(doc, "Тезис:",
         "один роман — четыре прочтения; спор не о книге, а о праве на прочтение.")
    item(doc, "Имена:",
         "Антонович · Писарев · Страхов · Анненков (плюс Катков, Герцен, Тургенев).")

    # ── 2. контекст ──
    h1(doc, "2. Контекст")
    item(doc, "Памятка:", "1860 — замысел, о. Уайт, молодой врач.")
    item(doc, "", "1862 — «Русский вестник», февраль; год реформ, отмена крепостного права.")
    item(doc, "", "«нигилист» — слово было до романа, стало ругательством после.")

    # ── 3. четыре статьи 1862 ──
    h1(doc, "3. Четыре статьи 1862 года")
    item(doc, "Антонович:",
         "«Современник» · «Асмодей нашего времени» · карикатура, клевета на молодёжь · "
         "обида: уход Тургенева, смерть Добролюбова.")
    item(doc, "Писарев:",
         "«Русское слово» · 21 год, своё поколение · «хотел разбить в прах — "
         "отдал полную дань уважения» · художник сильнее симпатий.")
    item(doc, "Страхов:",
         "«Время» · читал обоих · Базаров — тип эпохи · отрицает примирение, "
         "а на нём держится искусство · сила = трагедия.")
    item(doc, "Анненков:",
         "«Базаров и Обломов» · одно зерно: у одного нет дела, у другого нет цели · "
         "позиция не стала популярной, но точная.")

    # ── 4. вне лагерей ──
    h1(doc, "4. Вне двух лагерей")
    item(doc, "Катков:",
         "«Русский вестник» (и печатал роман) · возмущён, что возвысил молодёжь · "
         "«спустил флаг перед радикалом».")
    item(doc, "Герцен:",
         "«Ещё раз Базаров» · Писарев узнал в Базарове себя · «блудные дети».")
    item(doc, "Тургенев:", "1869 — «разделяю почти все убеждения, кроме искусства» "
                           "· не «отец» и не «нигилист», а автор.")

    # ── 5. почему разошлись ──
    h1(doc, "5. Почему разошлись")
    item(doc, "Вопросы:",
         "Антонович — оскорбляет ли книга · Писарев — похож ли и хорош ли · "
         "Страхов — что значит для культуры · Анненков — из какого типа вырос.")
    item(doc, "Причины:", "в романе нет «правого» · критике нужен «свой/чужой» · "
                          "журнал — партия · личные обиды.")

    # ── 6. вывод ──
    h1(doc, "6. Вывод")
    item(doc, "Тезис:", "правых не оказалось — прав автор; спор 1862 года — спор "
                        "не о романе, а о времени и о себе.")

    # ── 7. числа ──
    h1(doc, "7. Числа на память")
    item(doc, "", "1860 — замысел · 1862 — роман и статьи · 1869 — объяснение Тургенева.")
    item(doc, "", "4 журнала: «Современник» · «Русское слово» · «Время» · «Русский вестник».")
    item(doc, "", "20 источников в списке литературы.")

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    doc.save(OUT)
    print("saved:", OUT)


if __name__ == "__main__":
    build()

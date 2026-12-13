# -*- coding: utf-8 -*-
"""Сборка презентации к реферату по образцу UNN_prezentation.pptx.

Образец задаёт:
  • формат 16:9 (13,333 × 7,5 дюйма);
  • верхнюю «шапку» — скруглённый прямоугольник-рамку с названием работы,
    разделом, логотипами университета и партнёра;
  • нижний колонтитул — дата (повёрнутая на 90°) и номер слайда с чертой;
  • шрифт Arial (заголовки bold 32–36 pt цвета #FA4012, текст 16–18 pt);
  • палитру со слайда «Цветовая гамма».
"""
import os
import sys

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Inches, Pt

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TPL = os.path.join(ROOT, "UNN_prezentation.pptx")
OUT = os.path.join(ROOT, "output", "Презентация_Критики_о_Отцах_и_детях.pptx")
ASSETS = os.path.join(ROOT, "assets")

# ── палитра из образца (слайд «Цветовая гамма») ─────────────────────────────
BLUE = RGBColor(0x17, 0x3C, 0x90)     # основной
RED = RGBColor(0xFA, 0x40, 0x12)      # основной акцент
GREEN = RGBColor(0x2B, 0x65, 0x58)    # доп. № 1
ORANGE = RGBColor(0xDF, 0x83, 0x31)   # доп. № 2
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x00, 0x00, 0x00)
GREY = RGBColor(0x59, 0x59, 0x59)     # нейтральный серый для подписей
TINT = RGBColor(0xF2, 0xF4, 0xF9)     # светлый оттенок основного синего

# псевдонимы: в макете остаются прежние имена, но цветов ровно четыре
CRIMSON = RED
NAVY = GREY
PURPLE = BLUE
YELLOW = WHITE
TEAL = GREEN
SKY = BLUE
OLIVE = GREEN

FONT = "Arial"
DATE = "12.2025"
W, H = Inches(13.333), Inches(7.5)


# ───────────────────────────── примитивы ─────────────────────────────
def textbox(slide, x, y, w, h, text="", size=18, bold=False, color=BLACK,
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, italic=False,
            line_spacing=1.0, space_after=0, wrap=True):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = wrap
    tf.auto_size = None
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    tf.auto_size = None
    lines = text.split("\n") if text else [""]
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        p.space_after = Pt(space_after)
        run = p.add_run()
        run.text = line
        f = run.font
        f.name = FONT
        f.size = Pt(size)
        f.bold = bold
        f.italic = italic
        f.color.rgb = color
    return box


def rect(slide, x, y, w, h, fill=None, line=None, line_w=1.5,
         shape=MSO_SHAPE.ROUNDED_RECTANGLE, adj=None):
    shp = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if adj is not None:
        try:
            shp.adjustments[0] = adj
        except Exception:
            pass
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line
        shp.line.width = Pt(line_w)
    shp.shadow.inherit = False
    tf = shp.text_frame
    tf.margin_left = tf.margin_right = Inches(0.08)
    tf.margin_top = tf.margin_bottom = Inches(0.04)
    tf.word_wrap = True
    return shp


def shape_text(shp, text, size=16, bold=False, color=WHITE, align=PP_ALIGN.CENTER,
               anchor=MSO_ANCHOR.MIDDLE, italic=False, spacing=1.0):
    tf = shp.text_frame
    tf.vertical_anchor = anchor
    lines = text.split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = spacing
        p.space_after = Pt(0)
        run = p.add_run()
        run.text = line
        f = run.font
        f.name = FONT
        f.size = Pt(size)
        f.bold = bold
        f.italic = italic
        f.color.rgb = color


def hline(slide, x, y, w, color=BLUE, width=1.5):
    ln = slide.shapes.add_connector(1, Inches(x), Inches(y), Inches(x + w), Inches(y))
    ln.line.color.rgb = color
    ln.line.width = Pt(width)


def vline(slide, x, y, h, color=BLUE, width=1.5):
    ln = slide.shapes.add_connector(1, Inches(x), Inches(y), Inches(x), Inches(y + h))
    ln.line.color.rgb = color
    ln.line.width = Pt(width)


def bullet_list(slide, x, y, w, items, size=17, color=BLACK, gap=0.42,
                marker_color=RED, line_spacing=1.0, bold_lead=None):
    """Список с квадратными маркерами в цвете-акценте."""
    for i, item in enumerate(items):
        yy = y + i * gap
        rect(slide, x, yy + 0.09, 0.13, 0.13, fill=marker_color,
             shape=MSO_SHAPE.RECTANGLE)
        textbox(slide, x + 0.30, yy, w - 0.30, gap, item, size=size,
                color=color, line_spacing=line_spacing)


# ─────────────────────── «шапка» и «подвал» ───────────────────────
def header(slide, section, num, section2=None):
    """Верхняя панель как в образце: рамка, название работы, раздел, логотипы."""
    bar = rect(slide, 0.32, 0.25, 12.69, 0.84, fill=None, line=BLUE, line_w=1.5,
               adj=0.5)
    textbox(slide, 0.41, 0.36, 1.9, 0.62, "РЕФЕРАТ\nпо литературе", size=12,
            bold=True, color=BLUE, line_spacing=0.95)
    vline(slide, 2.30, 0.45, 0.45, color=BLUE, width=1.0)
    if section2:
        textbox(slide, 2.50, 0.36, 3.0, 0.62, section, size=12, color=BLUE,
                line_spacing=0.95)
        textbox(slide, 5.55, 0.36, 3.2, 0.62, section2, size=12, color=BLUE,
                line_spacing=0.95)
    else:
        textbox(slide, 2.50, 0.36, 4.8, 0.62, section, size=12, color=BLUE,
                line_spacing=0.95)
    vline(slide, 9.42, 0.45, 0.45, color=BLUE, width=1.0)
    # логотипы (университет + «Приоритет 2030») — из образца, без наложения
    slide.shapes.add_picture(os.path.join(ASSETS, "logo_unn.png"),
                             Inches(9.60), Inches(0.50), height=Inches(0.36))
    slide.shapes.add_picture(os.path.join(ASSETS, "logo_prior.png"),
                             Inches(11.35), Inches(0.56), height=Inches(0.24))
    footer(slide, num)


def footer(slide, num):
    # повёрнутая на 90° дата — как в образце
    tb = slide.shapes.add_textbox(Inches(12.20), Inches(6.02), Inches(1.15), Inches(0.32))
    tb.rotation = 90
    tf = tb.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = DATE
    r.font.name = FONT
    r.font.size = Pt(12)
    r.font.color.rgb = RED

    hline(slide, 12.66, 6.82, 0.32, color=BLUE, width=1.5)
    textbox(slide, 12.45, 6.88, 0.60, 0.28, str(num), size=12, color=BLUE,
            align=PP_ALIGN.CENTER)


def section_title(slide, text, y=1.55, size=32, color=RED, x=0.40, w=12.4):
    return textbox(slide, x, y, w, 1.1, text, size=size, bold=True, color=color,
                   line_spacing=0.95)


# ───────────────────────────── слайды ─────────────────────────────
def slide_title(prs):
    s = prs.slides.add_slide(prs.slide_layouts[0])
    # фон-картинка из образца (синий с «сеткой» и градиентом)
    s.shapes.add_picture(os.path.join(ASSETS, "title_bg.jpg"), 0, 0, W, H)

    frame = rect(s, 0.76, 0.69, 11.80, 1.14, fill=None, line=WHITE, line_w=2.0,
                 adj=0.5)
    s.shapes.add_picture(os.path.join(ASSETS, "logo_unn_white.png"),
                         Inches(1.12), Inches(0.98), height=Inches(0.56))
    s.shapes.add_picture(os.path.join(ASSETS, "logo_prior_white.png"),
                         Inches(3.86), Inches(1.05), height=Inches(0.42))
    textbox(s, 11.62, 1.04, 0.95, 0.35, "2025", size=18, color=WHITE,
            align=PP_ALIGN.RIGHT)

    textbox(s, 0.76, 2.02, 8.6, 0.40, "МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ",
            size=13, color=WHITE)
    textbox(s, 0.76, 2.28, 8.6, 0.40, "ННГУ им. Н. И. Лобачевского · отделение СПО "
            "Института экономики", size=13, color=WHITE)

    textbox(s, 0.76, 2.80, 8.9, 2.10,
            "КРИТИКИ\nО РОМАНЕ ТУРГЕНЕВА\n«ОТЦЫ И ДЕТИ»",
            size=44, bold=True, color=WHITE, line_spacing=0.92)
    rect(s, 0.78, 5.02, 2.30, 0.06, fill=RED, shape=MSO_SHAPE.RECTANGLE)
    textbox(s, 0.76, 5.22, 8.4, 0.40, "Реферат по литературе · тема № 16",
            size=20, color=WHITE)
    textbox(s, 0.76, 5.68, 9.2, 0.34,
            "Выполнил: студент гр. ____________          Проверил: С. В. Ханова",
            size=13, color=WHITE)
    textbox(s, 0.76, 6.86, 6.0, 0.32, "Нижний Новгород, 2025", size=14, color=WHITE)
    return s


def slide_intro(prs, num):
    s = prs.slides.add_slide(prs.slide_layouts[1])
    header(s, "ВВЕДЕНИЕ", num)
    section_title(s, "ОДИН РОМАН — ЧЕТЫРЕ РАЗНЫХ ПРОЧТЕНИЯ")

    # левая колонка — тезисы
    textbox(s, 0.40, 2.40, 5.9, 0.36, "Что нужно доказать", size=18, bold=True,
            color=BLUE)
    hline(s, 0.40, 2.78, 5.6, color=BLUE, width=1.0)
    bullet_list(s, 0.40, 2.95, 5.75, [
        "Критики 1862 года читали одну книгу — и увидели четыре разных романа.",
        "Спор шёл не о Базарове, а о праве говорить от имени поколения.",
        "Роман шире любой схемы: в нём нет «правого» и «виноватого».",
    ], size=14, gap=0.62, marker_color=RED)

    textbox(s, 0.40, 5.05, 5.9, 0.36, "Цель работы", size=18, bold=True, color=BLUE)
    hline(s, 0.40, 5.43, 5.6, color=BLUE, width=1.0)
    textbox(s, 0.40, 5.58, 5.75, 1.20,
            "Разобраться, как оценивали «Отцов и детей» критики 1862 года "
            "и почему их оценки так сильно расходятся.",
            size=14, color=BLACK, line_spacing=1.12)

    # правая колонка — четыре голоса
    rect(s, 6.55, 2.28, 5.95, 4.62, fill=None, line=BLUE, line_w=1.25, adj=0.03)
    textbox(s, 6.85, 2.48, 5.8, 0.34, "ЧЕТЫРЕ ГОЛОСА ОДНОГО ГОДА", size=14,
            bold=True, color=RED)
    voices = [
        ("Антонович", "«карикатура»", CRIMSON),
        ("Писарев", "«герой своего времени»", GREEN),
        ("Страхов", "«тип эпохи»", BLUE),
        ("Анненков", "«переродившийся Обломов»", ORANGE),
    ]
    for i, (name, quote, col) in enumerate(voices):
        y = 2.95 + i * 0.95
        rect(s, 6.85, y, 0.16, 0.62, fill=col, shape=MSO_SHAPE.RECTANGLE)
        textbox(s, 7.15, y - 0.02, 2.05, 0.34, name, size=17, bold=True, color=col)
        textbox(s, 7.15, y + 0.30, 5.15, 0.34, quote, size=14, color=BLACK)
    return s


def slide_context(prs, num):
    s = prs.slides.add_slide(prs.slide_layouts[1])
    header(s, "ГЛАВА 1", num, "КАК ВСЁ НАЧАЛОСЬ")
    section_title(s, "РОМАН, ИЗ-ЗА КОТОРОГО ВСЁ НАЧАЛОСЬ", size=30)

    # таймлайн
    hline(s, 0.50, 2.86, 12.25, color=BLUE, width=2.0)
    steps = [
        ("1860", "о. Уайт, Англия", "Замысел: знакомство\nс молодым врачом"),
        ("1860–61", "Париж → Россия", "Первые главы зимой,\nфинал — летом 1861"),
        ("март 1862", "«Русский вестник»", "Публикация романа\nв № 2 журнала"),
        ("1862", "«Современник»,\n«Русское слово»", "Первые статьи\nАнтоновича и Писарева"),
    ]
    for i, (year, place, desc) in enumerate(steps):
        cx = 0.55 + i * 3.10
        rect(s, cx + 1.02, 2.71, 0.30, 0.30, fill=RED, shape=MSO_SHAPE.OVAL)
        textbox(s, cx, 3.14, 2.35, 0.38, year, size=22, bold=True, color=RED,
                align=PP_ALIGN.CENTER)
        textbox(s, cx, 3.58, 2.35, 0.62, place, size=12, bold=True, color=BLUE,
                align=PP_ALIGN.CENTER, line_spacing=0.95)
        textbox(s, cx, 4.22, 2.35, 0.62, desc, size=12, color=BLACK,
                align=PP_ALIGN.CENTER, line_spacing=1.0)

    # нижний блок — почему такой шум
    rect(s, 0.40, 4.95, 6.05, 1.95, fill=None, line=BLUE, line_w=1.25, adj=0.05)
    textbox(s, 0.62, 5.12, 5.6, 0.32, "ПОЧЕМУ ПОДНЯЛСЯ ШУМ", size=13, bold=True,
            color=RED)
    bullet_list(s, 0.62, 5.48, 5.65, [
        "Год «великих реформ»: отмена крепостного права, ждут перемен.",
        "В литературу входят разночинцы — «новые люди».",
        "Дворянин Тургенев пишет роман о молодом нигилисте.",
    ], size=12, gap=0.44, marker_color=ORANGE)

    rect(s, 6.78, 4.95, 5.72, 1.95, fill=BLUE, line=None, adj=0.05)
    textbox(s, 7.02, 5.12, 5.25, 0.32, "СЛОВО, КОТОРОЕ РАЗОШЛОСЬ", size=13,
            bold=True, color=YELLOW)
    textbox(s, 7.02, 5.48, 5.25, 1.25,
            "«Нигилист» существовал и до романа, но после него стал почти "
            "ругательством. Автор: его «превратили в орудие доноса… почти "
            "в клеймо позора».",
            size=12, color=WHITE, line_spacing=1.12)
    return s


def slide_map(prs, num):
    s = prs.slides.add_slide(prs.slide_layouts[1])
    header(s, "ГЛАВА 1", num, "КАРТА КРИТИКИ")
    section_title(s, "КТО И ГДЕ ВЫСТУПИЛ В 1862 ГОДУ")

    rows = [
        ("М. А. Антонович", "«Асмодей нашего времени»", "«Современник», № 3",
         "Базаров — злая карикатура на молодёжь", CRIMSON),
        ("Д. И. Писарев", "«Базаров»", "«Русское слово», № 3",
         "Базаров — сильный «человек дела»", GREEN),
        ("Н. Н. Страхов", "«И. С. Тургенев. „Отцы и дети“»", "«Время», № 4",
         "Базаров — тип эпохи, трагедия отрицания", BLUE),
        ("П. В. Анненков", "«Базаров и Обломов»", "периодика 1862 г.",
         "«Зерно» одно: Базаров и Обломов", ORANGE),
        ("М. Н. Катков", "«О нашем нигилизме…»", "«Русский вестник», июль",
         "Нигилизм — болезнь, герой опасен", NAVY),
    ]
    y0 = 2.30
    # шапка таблицы
    textbox(s, 0.40, y0, 2.45, 0.30, "КРИТИК", size=11, bold=True, color=BLUE)
    textbox(s, 2.90, y0, 3.50, 0.30, "СТАТЬЯ", size=11, bold=True, color=BLUE)
    textbox(s, 6.45, y0, 2.75, 0.30, "ЖУРНАЛ", size=11, bold=True, color=BLUE)
    textbox(s, 9.18, y0, 3.10, 0.30, "ГЛАВНАЯ МЫСЛЬ", size=11, bold=True, color=BLUE)
    hline(s, 0.40, y0 + 0.32, 12.12, color=BLUE, width=1.5)

    for i, (who, art, journal, idea, col) in enumerate(rows):
        y = y0 + 0.46 + i * 0.82
        if i % 2 == 1:
            rect(s, 0.28, y - 0.10, 12.24, 0.78, fill=TINT,
                 line=None, shape=MSO_SHAPE.RECTANGLE)
        rect(s, 0.40, y + 0.02, 0.12, 0.46, fill=col, shape=MSO_SHAPE.RECTANGLE)
        textbox(s, 0.62, y, 2.20, 0.55, who, size=14, bold=True, color=col,
                line_spacing=0.95)
        textbox(s, 2.90, y, 3.45, 0.60, art, size=12, color=BLACK, line_spacing=0.95)
        textbox(s, 6.45, y, 2.62, 0.60, journal, size=12, color=GREY, line_spacing=0.95)
        textbox(s, 9.18, y, 3.10, 0.60, idea, size=12, color=BLACK, line_spacing=0.95)

    textbox(s, 0.40, 6.62, 12.4, 0.34,
            "Две статьи вышли почти одновременно — и сделали противоположные выводы.",
            size=13, bold=True, color=RED)
    return s


def slide_antonovich(prs, num):
    s = prs.slides.add_slide(prs.slide_layouts[1])
    header(s, "ГЛАВА 2", num, "АНТОНОВИЧ")
    section_title(s, "М. А. АНТОНОВИЧ: «АСМОДЕЙ НАШЕГО ВРЕМЕНИ»", y=1.45, size=28)

    # портрет
    s.shapes.add_picture(os.path.join(ASSETS, "antonovich.jpg"),
                         Inches(0.40), Inches(2.30), height=Inches(2.30))
    rect(s, 0.40, 4.72, 1.85, 0.30, fill=RED, line=None, adj=0.2)
    textbox(s, 0.40, 4.75, 1.85, 0.26, "«Современник»", size=11, bold=True,
            color=WHITE, align=PP_ALIGN.CENTER)

    textbox(s, 0.40, 5.20, 3.6, 1.60,
            "Позиция журнала была личной: уход Тургенева из «Современника», "
            "смерть Добролюбова, слухи о «памфлете».",
            size=12, color=BLACK, line_spacing=1.12)

    # цитата
    rect(s, 4.35, 2.20, 8.10, 2.05, fill=None, line=CRIMSON, line_w=1.5, adj=0.05)
    textbox(s, 4.60, 2.36, 7.62, 1.42,
            "«…в романе, за исключением одной старушки, нет ни одного живого "
            "лица и живой души, а всё только отвлечённые идеи и разные "
            "направления, олицетворённые и названные собственными именами».",
            size=14, italic=True, color=BLACK, line_spacing=1.10)
    textbox(s, 6.60, 3.92, 5.62, 0.28, "М. А. Антонович. Асмодей нашего времени",
            size=10, color=GREY, align=PP_ALIGN.RIGHT)

    textbox(s, 4.35, 4.55, 7.98, 0.32, "ДВЕ ПРЕТЕНЗИИ К РОМАНУ", size=13,
            bold=True, color=RED)
    bullet_list(s, 4.35, 4.92, 7.98, [
        "Художественная: не роман, а трактат в разговорах.",
        "Личная: автор «мстит» герою и рисует его карикатурой.",
        "Итог: роман — панегирик «отцам» и клевета на «детей».",
    ], size=13, gap=0.50, marker_color=CRIMSON)
    return s


def slide_pisarev(prs, num):
    s = prs.slides.add_slide(prs.slide_layouts[1])
    header(s, "ГЛАВА 2", num, "ПИСАРЕВ")
    section_title(s, "Д. И. ПИСАРЕВ: «БАЗАРОВ»", y=1.45, size=28)

    s.shapes.add_picture(os.path.join(ASSETS, "pisarev.jpg"),
                         Inches(0.40), Inches(2.30), height=Inches(2.30))
    rect(s, 0.40, 4.72, 1.85, 0.30, fill=GREEN, line=None, adj=0.2)
    textbox(s, 0.40, 4.75, 1.85, 0.26, "«Русское слово»", size=11, bold=True,
            color=WHITE, align=PP_ALIGN.CENTER)
    textbox(s, 0.40, 5.20, 3.6, 1.60,
            "Ему 21 год, он сам из «молодого поколения» и защищает Базарова — "
            "и заодно Тургенева от самого себя.",
            size=12, color=BLACK, line_spacing=1.12)

    rect(s, 4.35, 2.20, 8.10, 2.10, fill=None, line=GREEN, line_w=1.5, adj=0.05)
    textbox(s, 4.60, 2.36, 7.62, 1.62,
            "«Создавая Базарова, Тургенев хотел разбить его в прах и вместо того "
            "отдал ему полную дань справедливого уважения. Он хотел сказать: наше "
            "молодое поколение идёт по ложной дороге, и сказал: в нашем молодом "
            "поколении вся наша надежда».",
            size=15, italic=True, color=BLACK, line_spacing=1.12)
    textbox(s, 8.75, 3.98, 3.47, 0.28, "Д. И. Писарев. Базаров", size=10,
            color=GREY, align=PP_ALIGN.RIGHT)

    textbox(s, 4.35, 4.68, 7.98, 0.32, "ЧТО ЗАЩИЩАЕТ ПИСАРЕВ", size=13,
            bold=True, color=RED)
    bullet_list(s, 4.35, 5.05, 7.98, [
        "Базаров — не карикатура, а тип, в нём сила и «неподкупный ум».",
        "Смерть Базарова — «лучшее место в романе», это подвиг.",
        "Художник оказался сильнее своих симпатий: образ объективнее замысла.",
    ], size=13, gap=0.50, marker_color=GREEN)
    return s


def slide_strakhov(prs, num):
    s = prs.slides.add_slide(prs.slide_layouts[1])
    header(s, "ГЛАВА 2", num, "СТРАХОВ")
    section_title(s, "Н. Н. СТРАХОВ: БАЗАРОВ КАК ТИП", y=1.45, size=28)

    s.shapes.add_picture(os.path.join(ASSETS, "strahov.jpg"),
                         Inches(0.40), Inches(2.30), height=Inches(2.30))
    rect(s, 0.40, 4.72, 1.85, 0.30, fill=BLUE, line=None, adj=0.2)
    textbox(s, 0.40, 4.75, 1.85, 0.26, "«Время»", size=11, bold=True,
            color=WHITE, align=PP_ALIGN.CENTER)
    textbox(s, 0.40, 5.20, 3.6, 1.60,
            "Читал уже после Антоновича и Писарева — и разбирает сразу обоих: "
            "оба зашли в тупик.",
            size=12, color=BLACK, line_spacing=1.12)

    rect(s, 4.35, 2.20, 8.10, 2.05, fill=None, line=BLUE, line_w=1.5, adj=0.05)
    textbox(s, 4.60, 2.36, 7.62, 1.40,
            "«Искусство всегда носит в себе характер примирения, тогда как Базаров "
            "вовсе не желает примириться с жизнью. <…> Базаров же реалист, "
            "не созерцатель, а деятель».",
            size=14, italic=True, color=BLACK, line_spacing=1.10)
    textbox(s, 5.95, 3.90, 6.27, 0.28, "Н. Н. Страхов. И. С. Тургенев. «Отцы и дети»",
            size=10, color=GREY, align=PP_ALIGN.RIGHT)

    textbox(s, 4.35, 4.55, 7.98, 0.32, "ЕГО ЛОГИКА", size=13, bold=True, color=RED)
    bullet_list(s, 4.35, 4.92, 7.98, [
        "Базаров — не портрет, а тип: «явление, возведённое в перл создания».",
        "Он отрицает не принципы, а восторг и примирение — основу искусства.",
        "В этом его сила и его трагедия: с жизнью нельзя не примириться.",
    ], size=13, gap=0.58, marker_color=BLUE)
    return s


def slide_annenkov(prs, num):
    s = prs.slides.add_slide(prs.slide_layouts[1])
    header(s, "ГЛАВА 2", num, "АННЕНКОВ")
    section_title(s, "П. В. АННЕНКОВ: БАЗАРОВ И ОБЛОМОВ", y=1.45, size=28)

    s.shapes.add_picture(os.path.join(ASSETS, "annenkov.jpg"),
                         Inches(0.40), Inches(2.30), height=Inches(2.30))
    rect(s, 0.40, 4.72, 1.85, 0.30, fill=ORANGE, line=None, adj=0.2)
    textbox(s, 0.40, 4.75, 1.85, 0.26, "либеральная критика", size=10, bold=True,
            color=WHITE, align=PP_ALIGN.CENTER)
    textbox(s, 0.40, 5.20, 3.6, 1.60,
            "Он читал рукопись до печати и давал Тургеневу замечания — смотрел "
            "на роман как литератор, а не как публицист.",
            size=12, color=BLACK, line_spacing=1.12)

    # сравнение — схема из двух блоков
    rect(s, 4.55, 2.35, 3.15, 1.15, fill=BLUE, line=None, adj=0.08)
    textbox(s, 4.60, 2.42, 3.05, 0.36, "БАЗАРОВ", size=17, bold=True, color=WHITE,
            align=PP_ALIGN.CENTER)
    textbox(s, 4.60, 2.80, 3.05, 0.60, "деятельность,\nсуета без цели", size=12,
            color=WHITE, align=PP_ALIGN.CENTER, line_spacing=1.05)

    rect(s, 9.35, 2.35, 3.05, 1.15, fill=ORANGE, line=None, adj=0.08)
    textbox(s, 9.40, 2.42, 2.95, 0.36, "ОБЛОМОВ", size=17, bold=True, color=WHITE,
            align=PP_ALIGN.CENTER)
    textbox(s, 9.40, 2.80, 2.95, 0.60, "бездеятельность,\nсон", size=12,
            color=WHITE, align=PP_ALIGN.CENTER, line_spacing=1.05)

    textbox(s, 7.74, 2.86, 1.57, 0.32, "ОДНО «ЗЕРНО»", size=11, bold=True,
            color=RED, align=PP_ALIGN.CENTER)
    hline(s, 7.78, 3.24, 1.49, color=RED, width=1.5)

    rect(s, 4.55, 3.75, 7.85, 0.95, fill=None, line=RED, line_w=1.5, adj=0.1)
    textbox(s, 4.72, 3.90, 7.52, 0.70,
            "Нет внутренней опоры и нравственного центра: один спит, другой "
            "всё время дёргается — но оба не знают, зачем.",
            size=14, bold=True, color=BLACK, align=PP_ALIGN.CENTER,
            line_spacing=1.08)

    textbox(s, 4.55, 4.95, 7.90, 0.32, "ЧЕМ ВАЖЕН ЭТОТ ВЗГЛЯД", size=13,
            bold=True, color=RED)
    bullet_list(s, 4.55, 5.32, 7.85, [
        "Позиция не стала популярной: живой герой сведён к схеме.",
        "Но угадано верно: энергия Базарова не находит настоящего дела.",
        "Отсюда его желчь, скука и та пустота, которую чувствует Одинцова.",
    ], size=13, gap=0.50, marker_color=ORANGE)
    return s


def slide_others(prs, num):
    s = prs.slides.add_slide(prs.slide_layouts[1])
    header(s, "ГЛАВА 3", num, "ЗА ПРЕДЕЛАМИ ДВУХ ЛАГЕРЕЙ")
    section_title(s, "КАТКОВ · ГЕРЦЕН · САМ АВТОР")

    cols = [
        ("М. Н. КАТКОВ", "«Русский вестник», 1862",
         "«Как не стыдно Тургеневу было спустить флаг перед радикалом "
         "и отдать ему честь как перед заслуженным воином».",
         "Правый редактор возмущён: автор слишком возвысил нигилиста. "
         "Нигилизм для него — болезнь.", BLUE),
        ("А. И. ГЕРЦЕН", "«Ещё раз Базаров», 1868",
         "«Верно ли понял Писарев тургеневского Базарова, до этого мне "
         "нет дела. Важно то, что он в Базарове узнал себя и своих».",
         "«Декабристы — наши великие отцы, Базаровы — наши блудные дети».", RED),
        ("И. С. ТУРГЕНЕВ", "«По поводу „Отцов и детей“», 1869",
         "«За исключением воззрений на художества, я разделяю почти все "
         "его убеждения».",
         "Автор не «отец» и не «нигилист». Он художник, который показал "
         "жизнь, а не вынес приговор.", GREEN),
    ]
    for i, (name, src_, quote, idea, col) in enumerate(cols):
        x = 0.40 + i * 4.03
        rect(s, x, 2.24, 3.85, 3.86, fill=None, line=col, line_w=1.5, adj=0.04)
        rect(s, x, 2.24, 3.85, 0.50, fill=col, line=None, adj=0.14)
        textbox(s, x + 0.20, 2.31, 3.55, 0.36, name, size=15, bold=True, color=WHITE)
        textbox(s, x + 0.20, 2.86, 3.45, 0.28, src_, size=10, color=GREY)
        textbox(s, x + 0.20, 3.20, 3.45, 1.45, quote, size=12, italic=True,
                color=BLACK, line_spacing=1.12)
        hline(s, x + 0.20, 4.66, 3.42, color=col, width=1.0)
        textbox(s, x + 0.20, 4.80, 3.45, 1.40, idea, size=12, color=BLACK,
                line_spacing=1.12)
    return s


def slide_compare(prs, num):
    s = prs.slides.add_slide(prs.slide_layouts[1])
    header(s, "ГЛАВА 4", num, "СРАВНЕНИЕ")
    section_title(s, "ПОЧЕМУ КРИТИКИ НЕ ПОНЯЛИ ДРУГ ДРУГА")

    # левая часть — вопросы
    textbox(s, 0.40, 2.20, 6.0, 0.34, "КАЖДЫЙ ЗАДАВАЛ СВОЙ ВОПРОС", size=13,
            bold=True, color=RED)
    pairs = [
        ("Антонович", "Не оскорбляет ли книга моё поколение?", CRIMSON),
        ("Писарев", "Похож ли Базаров на нас — и хорош ли он?", GREEN),
        ("Страхов", "Что этот человек значит для культуры?", BLUE),
        ("Анненков", "Из какого человеческого типа он вырос?", ORANGE),
    ]
    for i, (name, q, col) in enumerate(pairs):
        y = 2.62 + i * 0.92
        rect(s, 0.40, y, 0.14, 0.72, fill=col, shape=MSO_SHAPE.RECTANGLE)
        textbox(s, 0.68, y - 0.02, 2.0, 0.30, name, size=14, bold=True, color=col)
        textbox(s, 0.68, y + 0.28, 4.9, 0.50, q, size=12, color=BLACK,
                line_spacing=1.05)

    vline(s, 6.62, 2.20, 3.95, color=BLUE, width=1.0)

    textbox(s, 6.90, 2.20, 6.0, 0.34, "ЧЕТЫРЕ ПРИЧИНЫ РАСХОЖДЕНИЯ", size=13,
            bold=True, color=RED)
    bullet_list(s, 6.90, 2.66, 5.55, [
        "Разные вопросы: каждый отвечал на свой.",
        "Личные обиды: уход из «Современника», смерть Добролюбова.",
        "В романе нет «правого» — а критике нужен «свой» и «чужой».",
        "Журнал — это партия, а не разговор о книге.",
    ], size=13, gap=0.86, marker_color=BLUE, line_spacing=1.08)

    rect(s, 0.40, 6.26, 12.10, 0.50, fill=RED, line=None, adj=0.25)
    textbox(s, 0.58, 6.34, 11.74, 0.36,
            "Роман шире любой схемы: автор всех видит насквозь и никого не оправдывает.",
            size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    return s


def slide_conclusions(prs, num):
    s = prs.slides.add_slide(prs.slide_layouts[1])
    header(s, "ЗАКЛЮЧЕНИЕ", num)
    section_title(s, "ЧТО ОСТАЛОСЬ ПОСЛЕ СПОРА")

    items = [
        ("01", "Спор начался не из-за романа,\nа из-за времени",
         "Год реформ: книгу читали как политическое высказывание.", BLUE),
        ("02", "Четыре критика — четыре Базарова",
         "Карикатура, герой, тип, «Обломов». Ни один не был прав полностью.", CRIMSON),
        ("03", "Роман не понравился\nи «левым», и «правым»",
         "Катков возмущён возвышением героя, Антонович — унижением.", ORANGE),
        ("04", "Прав оказался автор, а не критики",
         "Тургенев показал жизнь, а не вынес приговор.", GREEN),
    ]
    for i, (n, title, desc, col) in enumerate(items):
        x = 0.40 + (i % 2) * 6.10
        y = 2.26 + (i // 2) * 1.96
        rect(s, x, y, 5.88, 1.80, fill=None, line=col, line_w=1.5, adj=0.06)
        textbox(s, x + 0.22, y + 0.16, 1.0, 0.62, n, size=32, bold=True, color=col)
        textbox(s, x + 1.05, y + 0.20, 4.62, 0.72, title, size=15, bold=True,
                color=BLACK, line_spacing=1.0)
        textbox(s, x + 1.05, y + 1.02, 4.62, 0.70, desc, size=12, color=GREY,
                line_spacing=1.08)
    return s


def slide_thanks(prs, num):
    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.shapes.add_picture(os.path.join(ASSETS, "title_bg.jpg"), 0, 0, W, H)
    frame = rect(s, 0.76, 0.69, 11.80, 1.14, fill=None, line=WHITE, line_w=2.0,
                 adj=0.5)
    s.shapes.add_picture(os.path.join(ASSETS, "logo_unn_white.png"),
                         Inches(1.12), Inches(0.98), height=Inches(0.56))
    s.shapes.add_picture(os.path.join(ASSETS, "logo_prior_white.png"),
                         Inches(3.86), Inches(1.05), height=Inches(0.42))
    textbox(s, 11.62, 1.04, 0.95, 0.35, "2025", size=18, color=WHITE,
            align=PP_ALIGN.RIGHT)

    textbox(s, 0.76, 2.55, 9.6, 1.05, "СПАСИБО ЗА ВНИМАНИЕ", size=48, bold=True,
            color=WHITE)
    rect(s, 0.78, 3.72, 2.30, 0.06, fill=RED, shape=MSO_SHAPE.RECTANGLE)
    textbox(s, 0.76, 3.95, 9.8, 1.10,
            "Один роман — четыре критических прочтения: Антонович, Писарев, "
            "Страхов, Анненков — и слово самого автора.",
            size=17, color=WHITE, line_spacing=1.25)
    textbox(s, 0.76, 6.60, 10.0, 0.36, "Готов(а) ответить на ваши вопросы",
            size=15, italic=True, color=WHITE)
    return s


def slide_quote(prs, num):
    """Слайд с цитатой Тургенева (по образцу слайда «с цитатой»)."""
    s = prs.slides.add_slide(prs.slide_layouts[1])
    header(s, "ФИНАЛ", num, "СЛОВО АВТОРА")
    section_title(s, "ПОЧЕМУ РОМАН ВЫШЕЛ СПОРНЫМ")

    rect(s, 0.45, 2.16, 12.05, 2.20, fill=None, line=BLUE, line_w=1.5, adj=0.04)
    textbox(s, 0.78, 2.40, 11.42, 1.55,
            "«Читатель готов навязать автору небывалые симпатии или небывалые "
            "антипатии, чтобы только выйти из неприятной „неопределённости“».",
            size=22, italic=True, color=BLACK, line_spacing=1.15)
    textbox(s, 6.60, 3.90, 6.05, 0.30, "И. С. Тургенев. По поводу «Отцов и детей»",
            size=11, color=GREY, align=PP_ALIGN.RIGHT)

    textbox(s, 0.45, 4.72, 12.4, 0.34, "ЧТО ЭТО ЗНАЧИТ", size=13, bold=True,
            color=RED)
    bullet_list(s, 0.45, 5.10, 6.0, [
        "Читатель хочет знать, кто хороший, а кто плохой.",
        "Роман такого ответа не даёт — и каждый подставил свой.",
    ], size=13, gap=0.62, marker_color=BLUE)
    textbox(s, 6.75, 5.10, 6.1, 1.20,
            "Отсюда и буря 1862 года: критики спорили не о книге, а о том, "
            "чьё прочтение «правильное». Выиграл тот, кто не спорил.",
            size=13, color=BLACK, line_spacing=1.15)
    return s


# ───────────────────────────── сборка ─────────────────────────────
def main():
    prs = Presentation(TPL)
    # убрать все демонстрационные слайды образца
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst):
        rId = sldId.rId
        prs.part.drop_rel(rId)
        sldIdLst.remove(sldId)

    slide_title(prs)
    slide_intro(prs, 2)
    slide_context(prs, 3)
    slide_map(prs, 4)
    slide_antonovich(prs, 5)
    slide_pisarev(prs, 6)
    slide_strakhov(prs, 7)
    slide_annenkov(prs, 8)
    slide_others(prs, 9)
    slide_compare(prs, 10)
    slide_conclusions(prs, 11)
    slide_quote(prs, 12)
    slide_thanks(prs, 13)

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    prs.save(OUT)
    print("saved:", OUT, "slides:", len(prs.slides))


if __name__ == "__main__":
    main()

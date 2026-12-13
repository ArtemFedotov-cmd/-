# -*- coding: utf-8 -*-
"""Проверка вёрстки: считаем страницы по правилам Word (A4, поля из ТЗ).

Шрифт в документе — Times New Roman. Метрики TNR (unitsPerEm=2048) взяты
из таблиц ширины знаков, поэтому расчёт ширины строки близок к реальному Word.
"""
import os
import sys
import unicodedata

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import content as C  # noqa: E402

# --- метрики Times New Roman (advance width в unitsPerEm 2048) ---
TNR = {
    ' ': 512, '!': 682, '"': 818, '#': 1024, '$': 1024, '%': 1593, '&': 1593,
    "'": 369, '(': 682, ')': 682, '*': 1024, '+': 1593, ',': 512, '-': 682,
    '.': 512, '/': 569, '0': 1024, '1': 1024, '2': 1024, '3': 1024, '4': 1024,
    '5': 1024, '6': 1024, '7': 1024, '8': 1024, '9': 1024, ':': 682, ';': 682,
    '<': 1593, '=': 1593, '>': 1593, '?': 909, '@': 1479,
    'A': 1479, 'B': 1366, 'C': 1366, 'D': 1479, 'E': 1251, 'F': 1139, 'G': 1479,
    'H': 1479, 'I': 682, 'J': 682, 'K': 1366, 'L': 1139, 'M': 1706, 'N': 1479,
    'O': 1479, 'P': 1139, 'Q': 1479, 'R': 1366, 'S': 1139, 'T': 1251, 'U': 1479,
    'V': 1479, 'W': 1933, 'X': 1366, 'Y': 1366, 'Z': 1251,
    '[': 682, '\\': 1024, ']': 682, '^': 1593, '_': 1024, '`': 682,
    'a': 909, 'b': 1024, 'c': 909, 'd': 1024, 'e': 909, 'f': 682, 'g': 909,
    'h': 1024, 'i': 455, 'j': 455, 'k': 909, 'l': 455, 'm': 1479, 'n': 1024,
    'o': 1024, 'p': 1024, 'q': 1024, 'r': 682, 's': 797, 't': 569, 'u': 1024,
    'v': 909, 'w': 1366, 'x': 909, 'y': 909, 'z': 797,
    '{': 983, '|': 512, '}': 983, '~': 1593,
    '«': 909, '»': 909, '—': 1024, '–': 1024, '„': 682, '“': 909, '”': 909,
    '…': 1479, '№': 1479, '·': 512, '•': 1024,
}
# кириллица TNR (приближение по реальным метрикам)
CYR = {
    'а': 910, 'б': 1024, 'в': 1024, 'г': 682, 'д': 1024, 'е': 910, 'ж': 1366,
    'з': 910, 'и': 1024, 'й': 1024, 'к': 909, 'л': 1024, 'м': 1366, 'н': 1024,
    'о': 1024, 'п': 1024, 'р': 1024, 'с': 910, 'т': 682, 'у': 910, 'ф': 1366,
    'х': 909, 'ц': 1024, 'ч': 909, 'ш': 1366, 'щ': 1366, 'ъ': 1024, 'ы': 1366,
    'ь': 910, 'э': 1024, 'ю': 1366, 'я': 910,
    'А': 1479, 'Б': 1366, 'В': 1366, 'Г': 1251, 'Д': 1479, 'Е': 1251, 'Ж': 1933,
    'З': 1251, 'И': 1479, 'Й': 1479, 'К': 1366, 'Л': 1479, 'М': 1821, 'Н': 1479,
    'О': 1479, 'П': 1479, 'Р': 1139, 'С': 1366, 'Т': 1251, 'У': 1366, 'Ф': 1593,
    'Х': 1366, 'Ц': 1479, 'Ч': 1366, 'Ш': 1933, 'Щ': 1933, 'Ъ': 1479, 'Ы': 1821,
    'Ь': 1251, 'Э': 1366, 'Ю': 1821, 'Я': 1366,
}
UPM = 2048


def char_em(ch):
    if ch in TNR:
        return TNR[ch] / UPM
    if ch in CYR:
        return CYR[ch] / UPM
    if ch in '\u0301\u0300':
        return 0
    o = ord(ch)
    if o > 0x400:
        return 1024 / UPM
    return 0.5


def text_width_pt(s, size_pt):
    return sum(char_em(c) for c in s) * size_pt


def wrap_lines(text, size_pt, width_pt, first_line_indent_pt):
    """число строк при выравнивании по ширине с переносами по словам"""
    words = text.split(' ')
    lines = 1
    avail = width_pt - first_line_indent_pt
    cur = 0.0
    space_w = text_width_pt(' ', size_pt)
    for i, w in enumerate(words):
        ww = text_width_pt(w, size_pt)
        add = ww if cur == 0 else space_w + ww
        if cur + add <= avail:
            cur += add
        else:
            lines += 1
            avail = width_pt
            cur = ww
    return lines


A4_H = 842.0
A4_W = 595.0
TOP, BOTTOM, LEFT, RIGHT = 56.7, 56.7, 85.0, 28.3   # 2 / 2 / 3 / 1 см в pt
CONTENT_W = A4_W - LEFT - RIGHT                      # 481.7 pt ≈ 17 см


def line_height(size_pt, mult=1.5):
    # Word: межстрочный множитель * (1.15 * размер шрифта) для TNR
    return size_pt * 1.15 * mult


def measure():
    pages = []
    cur = 0.0
    body_h = A4_H - TOP - BOTTOM

    def add(h, text, page_break_before=False):
        nonlocal cur
        if page_break_before:
            pages.append(cur)
            cur = 0.0
        if cur + h > body_h:
            pages.append(cur)
            cur = 0.0
        cur += h

    for kind, value in C.BODY:
        if kind == "pagebreak":
            continue
        if kind == "h1":
            add(line_height(14) + 12, value, page_break_before=True)   # h1 always on new page
        elif kind == "h2":
            h = 12 + line_height(14) + 6
            add(h, value)
        elif kind == "p":
            n = wrap_lines(value, 14, CONTENT_W, 35.4)
            add(n * line_height(14), value)
        elif kind == "q":
            n = wrap_lines(value, 14, CONTENT_W - 56.7, 35.4)
            add(6 + n * line_height(14), value)
        elif kind == "src":
            add(line_height(12) + 8, value)
        elif kind in ("li", "num"):
            n = wrap_lines('– ' + value, 14, CONTENT_W, 35.4)
            add(n * line_height(14), value)
        elif kind == "table":
            # оценка: 7 строк, каждая ~2 строки текста 11pt
            add(7 * 2 * 11 * 1.15 * 1.0 + 7 * 2, "table")
            add(line_height(12) + 8, "caption")
    pages.append(cur)
    return pages


if __name__ == "__main__":
    pages = measure()
    print("Всего страниц тела реферата:", len(pages))
    for i, h in enumerate(pages, 1):
        print(f"  стр.{i}: {h/ (A4_H - TOP - BOTTOM) * 100:5.1f}% высоты")
    print("Итого с титульным листом:", len(pages) + 1)

    # объём в символах
    n_chars = sum(len(v) for k, v in C.BODY if isinstance(v, str) and k in ('p', 'q', 'li', 'num'))
    print("Символов текста:", n_chars)

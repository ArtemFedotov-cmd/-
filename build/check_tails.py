# -*- coding: utf-8 -*-
"""Хвосты разделов: последняя страница раздела не должна быть почти пустой.

Проверяем при разной ёмкости страницы: Word (~728 pt), Google Docs/WPS
рендерят чуть иначе, поэтому раздел должен «влезать» с запасом.
"""
import sys
import verify_docx as V

P = sys.argv[1] if len(sys.argv) > 1 else '../output/Реферат_Критики_о_Отцах_и_детях.docx'
CAPS = (728, 720, 710, 700, 690, 680)
HEADS = ('ВВЕДЕНИЕ', '1. РОМАН', '2. ЧЕТЫРЕ', '3. ПОЛЕМИКА', '4. ПОЧЕМУ',
         'ЗАКЛЮЧЕНИЕ', 'СПИСОК')


def is_head(items):
    return bool(items) and items[0].upper().startswith(HEADS)


def scan(bh):
    pages, _ = V.layout(P, verbose=False, bh_override=bh)
    bad = []
    for i, pg in enumerate(pages):
        f = pg['h'] / bh * 100
        nxt = pages[i + 1]['items'] if i + 1 < len(pages) else None
        if nxt is not None and is_head(nxt):      # последняя страница раздела
            if f < 55:
                bad.append((i + 1, f, pg['items'][0][:46]))
    return pages, bad


print(f"{'ёмкость':>8} {'стр':>4} {'огрызки перед новой главой'}")
print("-" * 70)
tot = 0
for bh in CAPS:
    pages, bad = scan(bh)
    tot += len(bad)
    print(f"{bh:8} {len(pages):4} " + (", ".join(f"стр{p}={f:.0f}%" for p, f, _ in bad) or "—"))
    for p, f, txt in bad:
        print(f"          стр.{p:2}: {f:4.0f}%  «{txt}…»")
print()
print("ИТОГО проблем:", tot)

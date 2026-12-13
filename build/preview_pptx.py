# -*- coding: utf-8 -*-
"""Приблизительный рендер PPTX в PNG для визуальной проверки вёрстки.

Не претендует на точность PowerPoint, но показывает: перекрытия, выход текста
за пределы блока, слишком мелкий/крупный текст, цвета.
"""
import os
import sys

from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Emu

SS = 2  # supersampling
FONT_REG = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
FONT_BOLD = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
FONT_ITAL = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
FONT_BI = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"

_fcache = {}


def font(size_pt, bold=False, italic=False, px_per_pt=1.0):
    key = (round(size_pt, 1), bold, italic, px_per_pt)
    if key in _fcache:
        return _fcache[key]
    path = FONT_BI if (bold and italic) else FONT_BOLD if bold else FONT_ITAL if italic else FONT_REG
    f = ImageFont.truetype(path, max(6, int(size_pt * px_per_pt)))
    _fcache[key] = f
    return f


def emu2px(v, scale):
    return int(round(v * scale))


def text_width(draw, text, f):
    return draw.textlength(text, font=f)


def wrap(draw, text, f, max_w):
    words = text.split()
    lines, cur = [], ""
    for w in words:
        t = (cur + " " + w).strip()
        if text_width(draw, t, f) <= max_w or not cur:
            cur = t
        else:
            lines.append(cur)
            cur = w
    if cur:
        lines.append(cur)
    return lines


def color_of(fmt, default=(0, 0, 0)):
    try:
        if fmt.type is not None and fmt.type == 1:
            c = fmt.rgb
            return (c[0], c[1], c[2])
    except Exception:
        pass
    return default


def render_slide(slide, out_png, W_px, H_px):
    img = Image.new("RGB", (W_px * SS, H_px * SS), "white")
    d = ImageDraw.Draw(img, "RGBA")
    scale = W_px * SS / slide.part.package.presentation_part.presentation.slide_width
    px_per_pt = (W_px * SS / 13.333) / 72.0

    for sh in slide.shapes:
        try:
            x = emu2px(sh.left or 0, scale)
            y = emu2px(sh.top or 0, scale)
            w = emu2px(sh.width or 0, scale)
            h = emu2px(sh.height or 0, scale)
        except Exception:
            continue

        if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
            try:
                pic_stream = sh.image.blob
                import io
                pim = Image.open(io.BytesIO(pic_stream)).convert("RGBA")
                pim = pim.resize((max(1, w), max(1, h)), Image.LANCZOS)
                img.paste(pim, (x, y), pim)
            except Exception as e:
                d.rectangle([x, y, x + w, y + h], outline="magenta", width=2)
            continue

        # заливка и контур
        fill = None
        try:
            if sh.fill.type == 1:
                fill = color_of(sh.fill.fore_color)
        except Exception:
            fill = None
        line = None
        try:
            if sh.line.fill.type == 1:
                line = color_of(sh.line.fill.fore_color, (0, 0, 0))
        except Exception:
            line = None

        is_line = sh.shape_type == MSO_SHAPE_TYPE.LINE or sh.__class__.__name__ == "_Connector"
        if is_line:
            d.line([x, y, x + w, y + h], fill=line or (0, 0, 0), width=max(1, int(1.5 * px_per_pt)))
            continue

        rounded = False
        try:
            rounded = "ROUND" in str(sh.auto_shape_type)
        except Exception:
            pass
        if fill or line:
            if rounded:
                d.rounded_rectangle([x, y, x + w, y + h], radius=min(w, h) // 6,
                                    fill=fill, outline=line,
                                    width=max(1, int(1.2 * px_per_pt)) if line else 0)
            elif "OVAL" in str(getattr(sh, "auto_shape_type", "")):
                d.ellipse([x, y, x + w, y + h], fill=fill, outline=line)
            else:
                d.rectangle([x, y, x + w, y + h], fill=fill, outline=line,
                            width=max(1, int(1.2 * px_per_pt)) if line else 0)

        # текст
        if not sh.has_text_frame:
            continue
        tf = sh.text_frame
        if not tf.text.strip():
            continue
        # собрать строки
        lines = []
        for p in tf.paragraphs:
            txt = "".join(r.text for r in p.runs)
            r0 = p.runs[0] if p.runs else None
            size = (r0.font.size.pt if (r0 and r0.font.size) else 18)
            bold = bool(r0.font.bold) if r0 else False
            ital = bool(r0.font.italic) if r0 else False
            col = color_of(r0.font.color) if (r0 and r0.font.color) else (0, 0, 0)
            align = str(p.alignment) if p.alignment is not None else "LEFT"
            f = font(size, bold, ital, px_per_pt)
            for seg in (txt.split("\n") if txt else [""]):
                for wl in wrap(d, seg, f, max(10, w - 4)):
                    lines.append((wl, f, col, align, size))

        total_h = sum(int(f.size * 1.22) for _, f, _, _, _ in lines)
        ty = y + 2
        if str(tf.vertical_anchor) == "MIDDLE (3)" or str(tf.vertical_anchor) == "MIDDLE":
            ty = y + max(0, (h - total_h) // 2)
        for wl, f, col, align, size in lines:
            tw = text_width(d, wl, f)
            if "CENTER" in align:
                tx = x + (w - tw) / 2
            elif "RIGHT" in align:
                tx = x + w - tw - 2
            else:
                tx = x + 2
            d.text((tx, ty), wl, font=f, fill=col)
            ty += int(f.size * 1.22)
        if ty > y + h + int(2 * px_per_pt):
            d.rectangle([x, y, x + w, y + h], outline=(255, 0, 255), width=2)

    img = img.resize((W_px, H_px), Image.LANCZOS)
    img.save(out_png)


def main():
    src = sys.argv[1]
    outdir = sys.argv[2]
    os.makedirs(outdir, exist_ok=True)
    prs = Presentation(src)
    W_px = 1600
    H_px = int(W_px * prs.slide_height / prs.slide_width)
    for i, s in enumerate(prs.slides, 1):
        out = os.path.join(outdir, f"slide{i:02d}.png")
        render_slide(s, out, W_px, H_px)
        print("rendered", out)


if __name__ == "__main__":
    main()

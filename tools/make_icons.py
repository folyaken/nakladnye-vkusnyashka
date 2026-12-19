# -*- coding: utf-8 -*-
"""
Рисует иконки и фон интерфейса (иконки — белые формы с прозрачным фоном,
программа сама раскрашивает их под тему).

Запуск: python tools/make_icons.py
Требуется Pillow.
"""
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter

ROOT = Path(__file__).resolve().parents[1]
ICONS = ROOT / "icons"
SIZE = 96          # холст иконки
STROKE = 10        # толщина линий
WHITE = (255, 255, 255, 255)


def canvas():
    img = Image.new("RGBA", (SIZE, SIZE), (0, 0, 0, 0))
    return img, ImageDraw.Draw(img)


def save(img, name):
    img.save(ICONS / f"{name}.png")


# ------------------------------------------------------------------ иконки

def ic_history():
    img, d = canvas()
    d.arc([14, 14, 82, 82], start=60, end=330, fill=WHITE, width=STROKE)
    d.polygon([(12, 22), (44, 30), (18, 52)], fill=WHITE)   # хвостик стрелки
    save(img, "history")


def ic_refresh():
    img, d = canvas()
    d.arc([14, 14, 82, 82], start=30, end=300, fill=WHITE, width=STROKE)
    d.polygon([(84, 22), (52, 30), (78, 52)], fill=WHITE)   # стрелка зеркально
    save(img, "refresh")


def ic_palette():
    img, d = canvas()
    d.ellipse([12, 20, 84, 78], outline=WHITE, width=STROKE)
    for x, y in ((32, 40), (48, 32), (62, 42), (44, 56)):
        d.ellipse([x - 6, y - 6, x + 6, y + 6], fill=WHITE)
    save(img, "palette")


def ic_person():
    img, d = canvas()
    d.ellipse([34, 12, 62, 40], fill=WHITE)
    d.arc([20, 38, 76, 96], start=180, end=360, fill=WHITE, width=STROKE + 4)
    save(img, "person")


def ic_cart():
    img, d = canvas()
    d.line([10, 22, 26, 22], fill=WHITE, width=STROKE)
    d.line([24, 24, 34, 62], fill=WHITE, width=STROKE)
    d.line([32, 34, 84, 34], fill=WHITE, width=STROKE)
    d.line([38, 46, 78, 46], fill=WHITE, width=7)
    d.line([34, 62, 82, 62], fill=WHITE, width=STROKE)
    d.ellipse([36, 70, 52, 86], fill=WHITE)
    d.ellipse([66, 70, 82, 86], fill=WHITE)
    save(img, "cart")


def ic_coins():
    img, d = canvas()
    d.ellipse([38, 12, 84, 58], outline=WHITE, width=STROKE)
    d.arc([46, 20, 76, 50], start=200, end=340, fill=WHITE, width=6)
    d.ellipse([12, 38, 58, 84], outline=WHITE, width=STROKE)
    d.arc([20, 46, 50, 76], start=200, end=340, fill=WHITE, width=6)
    save(img, "coins")


def ic_scale():
    img, d = canvas()
    d.line([48, 16, 48, 78], fill=WHITE, width=STROKE)
    d.line([16, 30, 80, 30], fill=WHITE, width=STROKE)
    d.ellipse([8, 40, 32, 62], outline=WHITE, width=8)
    d.ellipse([64, 40, 88, 62], outline=WHITE, width=8)
    d.line([34, 82, 62, 82], fill=WHITE, width=STROKE)
    save(img, "scale")


def ic_calendar():
    img, d = canvas()
    d.rounded_rectangle([14, 22, 82, 82], radius=12, outline=WHITE, width=STROKE)
    d.line([14, 40, 82, 40], fill=WHITE, width=8)
    d.line([30, 12, 30, 28], fill=WHITE, width=STROKE)
    d.line([66, 12, 66, 28], fill=WHITE, width=STROKE)
    for x in (30, 48, 66):
        for y in (54, 68):
            d.ellipse([x - 5, y - 5, x + 5, y + 5], fill=WHITE)
    save(img, "calendar")


def ic_box():
    img, d = canvas()
    d.rounded_rectangle([16, 26, 80, 82], radius=10, outline=WHITE, width=STROKE)
    d.line([16, 44, 80, 44], fill=WHITE, width=8)
    d.line([48, 26, 48, 82], fill=WHITE, width=8)
    save(img, "box")


def ic_plus():
    img, d = canvas()
    d.line([48, 18, 48, 78], fill=WHITE, width=STROKE + 2)
    d.line([18, 48, 78, 48], fill=WHITE, width=STROKE + 2)
    save(img, "plus")


def ic_minus():
    img, d = canvas()
    d.line([18, 48, 78, 48], fill=WHITE, width=STROKE + 2)
    save(img, "minus")


def ic_check():
    img, d = canvas()
    d.line([(18, 52), (40, 72), (78, 24)], fill=WHITE, width=STROKE + 2, joint="curve")
    save(img, "check")


def ic_cross():
    img, d = canvas()
    d.line([22, 22, 74, 74], fill=WHITE, width=STROKE + 2)
    d.line([74, 22, 22, 74], fill=WHITE, width=STROKE + 2)
    save(img, "cross")


def ic_arrow():
    img, d = canvas()
    d.line([16, 48, 72, 48], fill=WHITE, width=STROKE + 2)
    d.polygon([(58, 22), (86, 48), (58, 74)], fill=WHITE)
    save(img, "arrow")


def ic_docs():
    img, d = canvas()
    d.rounded_rectangle([22, 12, 70, 72], radius=8, outline=WHITE, width=8)
    d.rounded_rectangle([34, 24, 82, 84], radius=8, outline=WHITE, width=8)
    save(img, "docs")


# ------------------------------------------------------------------- фон

import math


def _wave_band(d, w, h, y_center, amp, periods, phase, color):
    """Плавная волна — много точек, синуса, получается мягкая кривая."""
    points = []
    for x in range(0, w + 1, 16):
        y = y_center + amp * math.sin(2 * math.pi * periods * x / w + phase)
        points.append((x, y))
    points += [(w, h), (0, h)]
    d.polygon(points, fill=color)


def _heart(d, x, y, s, color, width):
    d.arc([x - s, y - s, x, y], 20, 290, fill=color, width=width)
    d.arc([x, y - s, x + s, y], 250, 160, fill=color, width=width)
    d.line([x - s + width // 2, y - s // 4, x, y + s * 0.9], fill=color, width=width)
    d.line([x + s - width // 2, y - s // 4, x, y + s * 0.9], fill=color, width=width)


def _sparkle(d, x, y, s, color):
    d.polygon([(x, y - s), (x + s // 3, y - s // 3), (x + s, y),
               (x + s // 3, y + s // 3), (x, y + s), (x - s // 3, y + s // 3),
               (x - s, y), (x - s // 3, y - s // 3)], fill=color)


def _cupcake(d, x, y, s, color, lw):
    """Линейный рисунок капкейка."""
    # подставка-формочка
    d.polygon([(x - 0.55 * s, y), (x + 0.55 * s, y),
               (x + 0.38 * s, y + 0.8 * s), (x - 0.38 * s, y + 0.8 * s)],
              outline=color, width=lw)
    for k in (-0.22, 0.0, 0.22):
        d.line([x + k * s, y + 0.06 * s, x + k * s * 0.72, y + 0.74 * s],
               fill=color, width=lw)
    # крем — три дуги
    d.arc([x - 0.55 * s, y - 0.42 * s, x + 0.55 * s, y + 0.18 * s],
          185, 355, fill=color, width=lw)
    d.arc([x - 0.42 * s, y - 0.62 * s, x + 0.42 * s, y + 0.02 * s],
          185, 355, fill=color, width=lw)
    d.arc([x - 0.28 * s, y - 0.8 * s, x + 0.28 * s, y - 0.14 * s],
          185, 355, fill=color, width=lw)
    # вишенка
    d.ellipse([x - 0.11 * s, y - 1.02 * s, x + 0.11 * s, y - 0.8 * s],
              outline=color, width=lw)
    d.line([x, y - 1.0 * s, x + 0.1 * s, y - 1.18 * s], fill=color, width=lw)


def _croissant(d, x, y, s, color, lw):
    """Линейный рисунок круассана."""
    d.arc([x - 0.9 * s, y - 0.75 * s, x + 0.9 * s, y + 0.85 * s],
          195, 345, fill=color, width=int(lw * 2.6))
    for ang in (215, 250, 285, 320):
        a = math.radians(ang)
        cx, cy = x + 0.9 * s * math.cos(a), y + 0.05 * s + 0.8 * s * math.sin(a)
        d.line([cx - 0.12 * s, cy - 0.12 * s, cx + 0.12 * s, cy + 0.12 * s],
               fill=color, width=lw)
    # завитки на концах
    d.arc([x - 1.12 * s, y + 0.2 * s, x - 0.66 * s, y + 0.66 * s],
          90, 330, fill=color, width=lw)
    d.arc([x + 0.66 * s, y + 0.2 * s, x + 1.12 * s, y + 0.66 * s],
          210, 90, fill=color, width=lw)


def make_bg(name, base, waves, doodle):
    """
    Фон окна: мягкие плавные волны + рисунки капкейков, круассанов,
    сердечек и искорок. Рисуем в 2× и сглаживаем — линии получаются мягкие.
    """
    scale = 2
    w, h = 2560 * scale, 1600 * scale
    img = Image.new("RGB", (w, h), base)
    d = ImageDraw.Draw(img, "RGBA")

    # три плавные волны сверху и снизу
    _wave_band(d, w, h, 0.13 * h, 0.045 * h, 1.6, 0.4, waves[0])
    _wave_band(d, w, h, 0.07 * h, 0.03 * h, 2.2, 2.1, waves[1])
    _wave_band(d, w, h, 0.88 * h, 0.05 * h, 1.4, 3.4, waves[0])
    _wave_band(d, w, h, 0.95 * h, 0.035 * h, 2.0, 1.2, waves[1])
    # мягкие световые пятна
    for cx, cy, r in ((0.3 * w, 0.22 * h, 0.22 * w), (0.78 * w, 0.72 * h, 0.24 * w)):
        d.ellipse([cx - r, cy - r * 0.8, cx + r, cy + r * 0.8], fill=waves[1])

    lw = 5 * scale
    # капкейки и круассаны
    _cupcake(d, 0.56 * w, 0.13 * h, 0.052 * w, doodle, lw)
    _cupcake(d, 0.06 * w, 0.72 * h, 0.042 * w, doodle, lw)
    _cupcake(d, 0.92 * w, 0.32 * h, 0.038 * w, doodle, lw)
    _croissant(d, 0.13 * w, 0.12 * h, 0.05 * w, doodle, lw)
    _croissant(d, 0.86 * w, 0.82 * h, 0.045 * w, doodle, lw)
    _croissant(d, 0.42 * w, 0.9 * h, 0.04 * w, doodle, lw)

    # сердечки и искорки
    for x, y, s in ((0.24, 0.32, 34), (0.68, 0.18, 26), (0.5, 0.55, 22),
                    (0.79, 0.46, 30), (0.2, 0.86, 26), (0.95, 0.6, 22)):
        _heart(d, x * w, y * h, s * scale, doodle, lw)
    for x, y, s in ((0.36, 0.2, 26), (0.6, 0.36, 20), (0.15, 0.5, 24),
                    (0.72, 0.66, 22), (0.44, 0.76, 18), (0.88, 0.16, 22)):
        _sparkle(d, x * w, y * h, s * scale, doodle)

    img = img.filter(ImageFilter.GaussianBlur(0.8 * scale))
    img = img.resize((w // scale, h // scale), Image.LANCZOS)
    img.save(ROOT / name)


def main():
    ICONS.mkdir(exist_ok=True)
    for func in (ic_history, ic_refresh, ic_palette, ic_person, ic_cart,
                 ic_coins, ic_scale, ic_calendar, ic_box, ic_plus,
                 ic_minus, ic_check, ic_cross, ic_arrow, ic_docs):
        func()
    # фон светлой темы — точная палитра «Bakery Atelier»:
    # основа #F5F2F0, волны в тон #F6EAF0, рисунки едва заметные
    make_bg("bg_light.png", (245, 242, 240),
            [(246, 234, 240), (238, 228, 233)], (222, 195, 207))
    # фон тёмной темы: графит + слива из тёмной палитры
    make_bg("bg_dark.png", (33, 27, 34),
            [(42, 34, 44), (58, 44, 54)], (92, 66, 80))
    print(f"иконок: {len(list(ICONS.glob('*.png')))}, фон: bg_light.png, bg_dark.png")


if __name__ == "__main__":
    main()

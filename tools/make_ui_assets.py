# -*- coding: utf-8 -*-
"""
Генерация UI-ассетов «Вкусняшка»: волны шапки, волны панели,
неоновый кексик для пустого состояния.

Запуск: python tools/make_ui_assets.py
Требуется Pillow. Результат — PNG в assets/ui/.
"""
import math
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "assets" / "ui"

PINK = (244, 43, 145)
PINK_HI = (254, 100, 188)
PINK_DEEP = (160, 20, 95)
WHITE = (255, 255, 255)


def wave_points(w, h, y0, amp, freq, phase, n=220):
    pts = []
    for i in range(n + 1):
        x = w * i / n
        y = y0 + amp * math.sin(freq * 2 * math.pi * x / w + phase)
        pts.append((x, y))
    return pts


def stroke_layer(size, strokes, blur):
    layer = Image.new("RGBA", size, (0, 0, 0, 0))
    d = ImageDraw.Draw(layer)
    for pts, width, color, alpha in strokes:
        d.line(pts, fill=color + (alpha,), width=width, joint="curve")
    return layer.filter(ImageFilter.GaussianBlur(blur))


def sparkles(draw, spots):
    for x, y, r in spots:
        draw.line([(x - r, y), (x + r, y)], fill=WHITE + (200,), width=max(2, r // 3))
        draw.line([(x, y - r), (x, y + r)], fill=WHITE + (200,), width=max(2, r // 3))
        draw.ellipse([x - r // 3, y - r // 3, x + r // 3, y + r // 3], fill=WHITE + (230,))


def make_header_waves():
    """Розовые светящиеся волны для шапки окна (прозрачный фон)."""
    w, h = 2200, 190
    img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    bands = [
        (h * 0.35, 46, 1.6, 0.4, 54, PINK_HI, 70),
        (h * 0.55, 60, 1.2, 2.1, 72, PINK, 66),
        (h * 0.42, 34, 2.3, 4.0, 30, PINK_HI, 90),
        (h * 0.70, 72, 0.9, 1.1, 88, PINK_DEEP, 80),
        (h * 0.25, 26, 2.8, 5.2, 22, WHITE, 26),
    ]
    for y0, amp, freq, phase, width, color, alpha in bands:
        pts = wave_points(w, h, y0, amp, freq, phase)
        img = Image.alpha_composite(img, stroke_layer((w, h), [(pts, width, color, alpha)], 18))
    # светящиеся ядро поверх
    core_bands = [
        (h * 0.38, 40, 1.6, 0.4, 8, PINK_HI, 150),
        (h * 0.58, 52, 1.2, 2.1, 6, PINK, 140),
    ]
    for y0, amp, freq, phase, width, color, alpha in core_bands:
        pts = wave_points(w, h, y0, amp, freq, phase)
        img = Image.alpha_composite(img, stroke_layer((w, h), [(pts, width, color, alpha)], 4))
    d = ImageDraw.Draw(img)
    sparkles(d, [(320, 40, 10), (760, 26, 8), (1180, 60, 11), (1620, 34, 9),
                 (1980, 70, 8), (520, 130, 7), (1420, 140, 8)])
    img.save(OUT / "header_waves.png")
    print("  header_waves.png")


def make_panel_waves():
    """Едва заметные волны для панели заказа."""
    w, h = 2200, 1300
    img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    bands = [
        (h * 0.82, 120, 0.8, 0.6, 150, PINK_DEEP, 46),
        (h * 0.90, 150, 1.1, 2.4, 170, PINK, 26),
        (h * 0.72, 90, 1.7, 4.1, 110, PINK_HI, 18),
    ]
    for y0, amp, freq, phase, width, color, alpha in bands:
        pts = wave_points(w, h, y0, amp, freq, phase)
        img = Image.alpha_composite(img, stroke_layer((w, h), [(pts, width, color, alpha)], 60))
    d = ImageDraw.Draw(img)
    sparkles(d, [(180, 220, 9), (2020, 180, 8), (1700, 320, 7)])
    img.save(OUT / "panel_waves.png")
    print("  panel_waves.png")


def make_cupcake_neon():
    """Неоновый кексик для пустого заказа: контур + свечение + искры."""
    s = 700
    img = Image.new("RGBA", (s, s), (0, 0, 0, 0))

    def layer(strokes, blur):
        lay = Image.new("RGBA", (s, s), (0, 0, 0, 0))
        d = ImageDraw.Draw(lay)
        for pts, width, color, alpha in strokes:
            if len(pts) == 1:
                x, y = pts[0]
                r = width / 2
                d.ellipse([x - r, y - r, x + r, y + r], fill=color + (alpha,))
            else:
                d.line(pts, fill=color + (alpha,), width=width, joint="curve")
        return lay.filter(ImageFilter.GaussianBlur(blur))

    cup = [(255, 385), (238, 560), (255, 590), (445, 590), (462, 560), (445, 385)]
    swirl = [
        [(232, 385), (240, 330), (280, 305), (350, 300), (420, 305), (460, 330), (468, 385)],
        [(252, 305), (268, 258), (310, 235), (350, 232), (392, 235), (434, 258), (450, 305)],
        [(282, 238), (302, 200), (330, 186), (352, 185), (378, 190), (402, 208), (414, 238)],
    ]
    cherry = [(352, 138, 40)]      # круг вишни как polyline-круг
    cherry_pts = [(352 + 40 * math.cos(a), 138 + 40 * math.sin(a))
                  for a in [i * math.pi / 18 for i in range(37)]]
    stem = [(362, 100), (382, 62), (404, 52)]

    shapes = [cup] + swirl + [cherry_pts, stem]
    glow, mid, core = [], [], []
    for pts in shapes:
        glow.append((pts, 26, PINK, 80))
        mid.append((pts, 11, PINK_HI, 210))
        core.append((pts, 4, (255, 217, 236), 255))

    img = Image.alpha_composite(img, layer(glow, 16))
    img = Image.alpha_composite(img, layer(mid, 6))
    img = Image.alpha_composite(img, layer(core, 1))

    # световое пятно под кексиком
    halo = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    d = ImageDraw.Draw(halo)
    d.ellipse([175, 575, 525, 660], fill=PINK + (110,))
    halo = halo.filter(ImageFilter.GaussianBlur(28))
    img = Image.alpha_composite(img, halo)

    d = ImageDraw.Draw(img)
    sparkles(d, [(150, 200, 14), (560, 250, 12), (520, 120, 10), (180, 430, 11),
                 (585, 470, 9), (350, 60, 8)])
    img.save(OUT / "cupcake_neon.png")
    print("  cupcake_neon.png")


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    print(f"UI-ассеты → {OUT}")
    make_header_waves()
    make_panel_waves()
    make_cupcake_neon()
    print("готово")


if __name__ == "__main__":
    main()

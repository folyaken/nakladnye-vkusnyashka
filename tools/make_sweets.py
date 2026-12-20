# -*- coding: utf-8 -*-
"""
Иконки сладостей для интерфейса «Bakery Atelier» (папка assets/sweets/).

Стиль: мягкая плоская иллюстрация с двухтоновой растяжкой, палитра
дизайн-системы (розовый #E83F91, кремовый #F6EBDC, шоколад, карамель).
Каждая иконка рисуется с суперсемплингом 4× и уменьшается до 200×200.

Запуск: python tools/make_sweets.py
Требуется Pillow.
"""
import math
from pathlib import Path

from PIL import Image, ImageDraw

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "assets" / "sweets"

SIZE = 200          # итоговый размер
SS = 4              # суперсемплинг
C = SIZE * SS       # холст

# --- палитра (RGBA) -------------------------------------------------------
PINK = (232, 63, 145, 255)
PINK_DEEP = (166, 59, 112, 255)
PINK_SOFT = (244, 143, 177, 255)
CREAM = (246, 235, 220, 255)
CREAM_D = (228, 206, 180, 255)
GOLD = (232, 179, 102, 255)
GOLD_D = (198, 142, 74, 255)
COOKIE = (224, 184, 142, 255)
COOKIE_D = (194, 148, 106, 255)
CHOCO = (122, 74, 50, 255)
CHOCO_D = (92, 53, 34, 255)
BERRY = (194, 39, 61, 255)
WHITE = (255, 255, 255, 255)


def canvas():
    img = Image.new("RGBA", (C, C), (0, 0, 0, 0))
    return img, ImageDraw.Draw(img)


def save(img, name):
    img.resize((SIZE, SIZE), Image.LANCZOS).save(OUT / f"{name}.png")
    print("  ", name)


def s(*box):
    """Масштабирует координаты 200×200 в холст SS×."""
    return [v * SS for v in box]


def circle(d, x, y, r, fill):
    d.ellipse(s(x - r, y - r, x + r, y + r), fill=fill)


def arc_points(cx, cy, r, a0, a1, n=48):
    pts = []
    for i in range(n + 1):
        a = math.radians(a0 + (a1 - a0) * i / n)
        pts.append((cx + r * math.cos(a), cy + r * math.sin(a)))
    return pts


def crescent(d, cx, cy, r_out, r_in, a0, a1, fill):
    pts = arc_points(cx, cy, r_out, a0, a1) + arc_points(cx, cy, r_in, a1, a0)
    d.polygon([(x * SS, y * SS) for x, y in pts], fill=fill)


# ============================== иконки ====================================

def ic_cupcake():
    img, d = canvas()
    # стаканчик
    d.polygon([(x * SS, y * SS) for x, y in
               [(62, 118), (138, 118), (127, 184), (73, 184)]], fill=PINK_DEEP)
    for x in (78, 92, 108, 122):
        d.line(s(x, 124, x - 3, 178), fill=PINK, width=2 * SS)
    d.rounded_rectangle(s(54, 108, 146, 128), radius=10 * SS, fill=PINK)
    # кремовая шапка
    circle(d, 100, 96, 42, PINK_SOFT)
    circle(d, 100, 72, 31, PINK_SOFT)
    circle(d, 100, 52, 21, PINK_SOFT)
    circle(d, 86, 62, 10, PINK)
    circle(d, 114, 88, 12, PINK)
    # вишенка
    circle(d, 100, 30, 13, BERRY)
    circle(d, 95, 25, 4, WHITE)
    d.line(s(104, 22, 116, 8), fill=GOLD_D, width=3 * SS)
    return img


def ic_eclair():
    img, d = canvas()
    d.rounded_rectangle(s(28, 92, 172, 152), radius=30 * SS, fill=CHOCO)
    d.rounded_rectangle(s(34, 128, 166, 150), radius=11 * SS, fill=CHOCO_D)
    # розовая глазурь с потёками
    d.rounded_rectangle(s(24, 76, 176, 118), radius=21 * SS, fill=PINK)
    for x, r in ((46, 8), (82, 7), (118, 8), (152, 7)):
        circle(d, x, 118, r, PINK)
    for x in (52, 100, 148):
        circle(d, x, 90, 6, PINK_SOFT)
    circle(d, 70, 84, 4, WHITE)
    return img


def ic_croissant():
    img, d = canvas()
    # пышная середина и сужающиеся рожки
    crescent(d, 100, 124, 84, 44, 200, 340, GOLD_D)
    crescent(d, 100, 124, 74, 54, 202, 338, GOLD)
    # сегменты-складки поперёк
    for a0 in (232, 270, 308):
        inner = (100 + 50 * math.cos(math.radians(a0)), 124 + 50 * math.sin(math.radians(a0)))
        outer = (100 + 80 * math.cos(math.radians(a0)), 124 + 80 * math.sin(math.radians(a0)))
        d.line([(inner[0] * SS, inner[1] * SS), (outer[0] * SS, outer[1] * SS)],
               fill=GOLD_D, width=5 * SS)
    # тонкие загнутые рожки
    circle(d, 26, 92, 12, GOLD_D)
    circle(d, 28, 90, 7, GOLD)
    circle(d, 174, 92, 12, GOLD_D)
    circle(d, 172, 90, 7, GOLD)
    return img


def ic_cookie():
    img, d = canvas()
    circle(d, 100, 106, 72, COOKIE_D)
    circle(d, 100, 102, 66, COOKIE)
    for x, y, r in ((72, 82, 10), (122, 74, 9), (138, 118, 10), (86, 132, 9), (104, 104, 8)):
        circle(d, x, y, r, CHOCO)
        circle(d, x - 3, y - 3, r // 3, CHOCO_D)
    circle(d, 62, 116, 5, WHITE)
    return img


def ic_cake():
    img, d = canvas()
    # пирожное: два коржа + крем + глазурь
    d.rounded_rectangle(s(42, 118, 168, 182), radius=14 * SS, fill=CREAM_D)
    d.rounded_rectangle(s(42, 136, 168, 152), radius=8 * SS, fill=BERRY)
    d.rounded_rectangle(s(42, 96, 168, 132), radius=16 * SS, fill=CREAM)
    d.rounded_rectangle(s(38, 78, 172, 112), radius=17 * SS, fill=PINK)
    for x, r in ((56, 8), (92, 7), (128, 8), (160, 7)):
        circle(d, x, 112, r, PINK)
    circle(d, 100, 62, 13, BERRY)
    circle(d, 95, 57, 4, WHITE)
    d.line(s(105, 54, 117, 42), fill=GOLD_D, width=3 * SS)
    return img


def ic_puff():
    img, d = canvas()
    # слойка с сахарной глазурью
    d.rounded_rectangle(s(28, 96, 172, 168), radius=26 * SS, fill=GOLD)
    d.line(s(38, 128, 162, 128), fill=GOLD_D, width=3 * SS)
    d.line(s(38, 148, 162, 148), fill=GOLD_D, width=3 * SS)
    d.rounded_rectangle(s(36, 82, 164, 118), radius=18 * SS, fill=CREAM)
    for x, r in ((58, 8), (100, 7), (142, 8)):
        circle(d, x, 118, r, CREAM)
        circle(d, x - 2, 92, 4, WHITE)
    for x, y in ((60, 142), (120, 156), (90, 140)):
        circle(d, x, y, 3, WHITE)
    return img


def ic_roll():
    img, d = canvas()
    # трубочка: корпус, скрученный торец, крем на срезе
    d.rounded_rectangle(s(30, 84, 150, 148), radius=30 * SS, fill=GOLD_D)
    d.rounded_rectangle(s(30, 84, 150, 132), radius=22 * SS, fill=GOLD)
    circle(d, 46, 116, 30, GOLD_D)
    circle(d, 46, 116, 21, GOLD)
    circle(d, 46, 116, 11, GOLD_D)
    circle(d, 46, 116, 5, GOLD)
    d.ellipse(s(140, 88, 182, 150), fill=CREAM)
    d.ellipse(s(150, 98, 178, 140), fill=CREAM_D)
    circle(d, 160, 112, 6, WHITE)
    return img


def ic_bun():
    img, d = canvas()
    circle(d, 100, 108, 72, GOLD_D)
    circle(d, 100, 104, 66, GOLD)
    # завиток улитки
    pts = []
    for i in range(90):
        t = i / 90
        a = t * 3.6 * math.pi
        r = 6 + 52 * t
        pts.append(((100 + r * math.cos(a)) * SS, (104 + r * math.sin(a)) * SS))
    d.line(pts, fill=GOLD_D, width=6 * SS, joint="curve")
    # сахарная глазурь
    pts = arc_points(100, 104, 48, 200, 340)
    d.line([(x * SS, y * SS) for x, y in pts], fill=CREAM, width=9 * SS)
    circle(d, 66, 78, 4, WHITE)
    circle(d, 128, 70, 4, WHITE)
    return img


def ic_brownie():
    img, d = canvas()
    d.rounded_rectangle(s(38, 62, 168, 178), radius=16 * SS, fill=CHOCO)
    d.rounded_rectangle(s(38, 62, 168, 104), radius=16 * SS, fill=CHOCO_D)
    for x, y in ((70, 132), (112, 148), (140, 118), (88, 158)):
        d.rounded_rectangle(s(x - 11, y - 9, x + 11, y + 9), radius=6 * SS, fill=CHOCO_D)
    # кремовая полоска
    pts = []
    for i in range(9):
        pts.append(((48 + i * 13) * SS, (82 + (10 if i % 2 else -2)) * SS))
    d.line(pts, fill=CREAM, width=5 * SS, joint="curve")
    circle(d, 58, 70, 5, WHITE)
    return img


def ic_pudding():
    img, d = canvas()
    d.ellipse(s(28, 158, 172, 196), fill=CREAM)
    d.ellipse(s(34, 164, 166, 190), fill=CREAM_D)
    # креманка-флан
    d.polygon([(x * SS, y * SS) for x, y in
               [(66, 108), (134, 108), (152, 172), (48, 172)]], fill=GOLD)
    d.ellipse(s(56, 88, 144, 132), fill=GOLD)
    # карамельный потёк
    d.ellipse(s(52, 78, 148, 118), fill=CHOCO)
    for x, r in ((62, 9), (100, 8), (138, 9)):
        circle(d, x, 116, r, CHOCO)
    circle(d, 84, 92, 5, WHITE)
    return img


def ic_macaron():
    img, d = canvas()
    d.ellipse(s(32, 58, 168, 126), fill=PINK_SOFT)
    d.ellipse(s(32, 116, 168, 182), fill=PINK)
    d.rounded_rectangle(s(30, 106, 170, 138), radius=14 * SS, fill=CREAM)
    # «рюши»-ножки
    for x in range(46, 160, 16):
        circle(d, x, 112, 6, PINK_SOFT)
        circle(d, x, 132, 6, PINK)
    d.ellipse(s(58, 72, 118, 100), fill=WHITE)
    circle(d, 140, 150, 5, PINK_DEEP)
    return img


def ic_box():
    img, d = canvas()
    # коробка с розовой лентой
    d.rounded_rectangle(s(38, 92, 162, 180), radius=12 * SS, fill=CREAM)
    d.rounded_rectangle(s(30, 66, 170, 102), radius=12 * SS, fill=PINK)
    d.rounded_rectangle(s(92, 66, 108, 180), radius=6 * SS, fill=PINK_DEEP)
    circle(d, 84, 58, 14, PINK_DEEP)
    circle(d, 116, 58, 14, PINK_DEEP)
    circle(d, 100, 62, 8, PINK)
    circle(d, 58, 128, 5, PINK_SOFT)
    circle(d, 142, 148, 5, PINK_SOFT)
    return img


ICONS = {
    "cupcake": ic_cupcake,
    "eclair": ic_eclair,
    "croissant": ic_croissant,
    "cookie": ic_cookie,
    "cake": ic_cake,
    "puff": ic_puff,
    "roll": ic_roll,
    "bun": ic_bun,
    "brownie": ic_brownie,
    "pudding": ic_pudding,
    "macaron": ic_macaron,
    "box": ic_box,
}


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    print(f"Иконки сладостей → {OUT}")
    for name, maker in ICONS.items():
        save(maker(), name)
    print(f"готово: {len(ICONS)} иконок")


if __name__ == "__main__":
    main()

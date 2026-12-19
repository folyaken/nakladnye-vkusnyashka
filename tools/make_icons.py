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

def make_bg(name, base, wave, doodle):
    """Мягкий фон с волнами, сердечками и искорками."""
    w, h = 1920, 1200
    img = Image.new("RGB", (w, h), base)
    d = ImageDraw.Draw(img, "RGBA")

    # мягкие волны
    d.polygon([(0, 250), (600, 120), (1300, 300), (1920, 160),
               (1920, 0), (0, 0)], fill=wave)
    d.polygon([(0, h), (0, 900), (700, 1030), (1400, 860), (1920, 980),
               (1920, h)], fill=wave)
    d.polygon([(260, h), (620, 620), (1050, h)], fill=wave)

    # сердечки
    def heart(x, y, s, color):
        d.ellipse([x - s, y - s, x, y], fill=color)
        d.ellipse([x, y - s, x + s, y], fill=color)
        d.polygon([(x - s, y - s // 3), (x + s, y - s // 3), (x, y + s)], fill=color)

    def sparkle(x, y, s, color):
        d.polygon([(x, y - s), (x + s // 3, y - s // 3), (x + s, y),
                   (x + s // 3, y + s // 3), (x, y + s), (x - s // 3, y + s // 3),
                   (x - s, y), (x - s // 3, y - s // 3)], fill=color)

    for x, y, s in ((150, 180, 26), (1700, 120, 34), (980, 640, 22),
                    (420, 900, 30), (1500, 1000, 26), (1180, 260, 18)):
        heart(x, y, s, doodle)
    for x, y, s in ((300, 420, 20), (1600, 500, 26), (760, 220, 16),
                    (1260, 900, 22), (520, 700, 18), (1820, 820, 18)):
        sparkle(x, y, s, doodle)

    img = img.filter(ImageFilter.GaussianBlur(0.6))
    img.save(ROOT / name)


def main():
    ICONS.mkdir(exist_ok=True)
    for func in (ic_history, ic_refresh, ic_palette, ic_person, ic_cart,
                 ic_coins, ic_scale, ic_calendar, ic_box, ic_plus,
                 ic_minus, ic_check, ic_cross, ic_arrow, ic_docs):
        func()
    make_bg("bg_light.png", (250, 221, 233), (252, 232, 240), (255, 255, 255))
    make_bg("bg_dark.png", (26, 16, 24), (38, 23, 34), (240, 107, 168))
    print(f"иконок: {len(list(ICONS.glob('*.png')))}, фон: bg_light.png, bg_dark.png")


if __name__ == "__main__":
    main()

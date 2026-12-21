# -*- coding: utf-8 -*-
"""
Ресурсы интерфейса «Bakery Atelier».

1. Иконки — из векторной библиотеки Lucide (MIT, tools/lucide/*.svg):
   единый стиль, одинаковая толщина штриха (2 юнита в сетке 24×24),
   рендерятся сглаженно (суперсемплинг) в PNG с прозрачным фоном.
   Программа потом сама раскрашивает их под тему.

2. Фон — мягкие волны и рисунки (капкейки, круассаны, сердечки).

Запуск: python tools/make_icons.py
Требуется Pillow.
"""
import math
import re
import xml.etree.ElementTree as ET
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter

ROOT = Path(__file__).resolve().parents[1]
LUCIDE = Path(__file__).resolve().parent / "lucide"
ICONS = ROOT / "icons"

WHITE = (255, 255, 255, 255)
SS = 6          # суперсемплинг: рисуем в 6× и уменьшаем — штрихи гладкие

# имя файла иконки -> исходник Lucide
ICONS_MAP = {
    "history": "rotate-ccw",      # история/возврат
    "refresh": "refresh-cw",
    "box": "package",
    "palette": "palette",
    "person": "user",
    "cart": "shopping-cart",
    "coins": "coins",
    "scale": "scale",
    "calendar": "calendar-days",
    "plus": "plus",
    "minus": "minus",
    "check": "check",
    "cross": "x",
    "arrow": "arrow-left",       # кнопка «Назад» — стрелка влево
    "collapse": "chevrons-left",  # свернуть/развернуть боковое меню
    "navtoggle": "chevron-left",   # кнопка на краю меню (как в NEXUS)
    "chevron": "chevron-down",     # выпадающие списки
    "search": "search",
    "printer": "printer",
    "docs": "file-text",
    "home": "house",
    "gear": "settings",
}


# ============================ рендер SVG (Lucide) ============================

def _bezier3(p0, p1, p2, p3, n=16):
    pts = []
    for i in range(1, n + 1):
        t = i / n
        u = 1 - t
        pts.append((u**3 * p0[0] + 3 * u * u * t * p1[0] + 3 * u * t * t * p2[0] + t**3 * p3[0],
                    u**3 * p0[1] + 3 * u * u * t * p1[1] + 3 * u * t * t * p2[1] + t**3 * p3[1]))
    return pts


def _quad(p0, p1, p2, n=12):
    pts = []
    for i in range(1, n + 1):
        t = i / n
        u = 1 - t
        pts.append((u * u * p0[0] + 2 * u * t * p1[0] + t * t * p2[0],
                    u * u * p0[1] + 2 * u * t * p1[1] + t * t * p2[1]))
    return pts


def _arc(p0, rx, ry, rot, large, sweep, p1, n=24):
    """SVG-дуга (параметризация из спецификации, F.6.5)."""
    if rx == 0 or ry == 0 or p0 == p1:
        return [p1]
    phi = math.radians(rot)
    cosp, sinp = math.cos(phi), math.sin(phi)
    dx2, dy2 = (p0[0] - p1[0]) / 2, (p0[1] - p1[1]) / 2
    x1p, y1p = cosp * dx2 + sinp * dy2, -sinp * dx2 + cosp * dy2
    rx, ry = abs(rx), abs(ry)
    lam = x1p**2 / rx**2 + y1p**2 / ry**2
    if lam > 1:
        s = math.sqrt(lam)
        rx, ry = rx * s, ry * s
    num = rx**2 * ry**2 - rx**2 * y1p**2 - ry**2 * x1p**2
    den = rx**2 * y1p**2 + ry**2 * x1p**2
    co = math.sqrt(max(num / den, 0)) * (-1 if large == sweep else 1)
    cxp, cyp = co * rx * y1p / ry, -co * ry * x1p / rx
    cx = cosp * cxp - sinp * cyp + (p0[0] + p1[0]) / 2
    cy = sinp * cxp + cosp * cyp + (p0[1] + p1[1]) / 2

    def ang(ux, uy, vx, vy):
        dot = ux * vx + uy * vy
        ln = math.hypot(ux, uy) * math.hypot(vx, vy) or 1
        a = math.acos(max(-1, min(1, dot / ln)))
        return -a if ux * vy - uy * vx < 0 else a

    t1 = ang(1, 0, (x1p - cxp) / rx, (y1p - cyp) / ry)
    dt = ang((x1p - cxp) / rx, (y1p - cyp) / ry, (-x1p - cxp) / rx, (-y1p - cyp) / ry)
    if not sweep and dt > 0:
        dt -= 2 * math.pi
    elif sweep and dt < 0:
        dt += 2 * math.pi
    pts = []
    for i in range(1, n + 1):
        th = t1 + dt * i / n
        pts.append((cosp * rx * math.cos(th) - sinp * ry * math.sin(th) + cx,
                    sinp * rx * math.cos(th) + cosp * ry * math.sin(th) + cy))
    return pts


_NUM = re.compile(r"[-+]?(?:\d*\.\d+|\d+)(?:[eE][-+]?\d+)?")
_CMD = re.compile(r"[MmLlHhVvCcSsQqTtAaZz]")


def _parse_path(d):
    """Разбирает SVG path на список полилиний (кривые сглаживаются)."""
    tokens = []
    for raw in re.findall(r"[MmLlHhVvCcSsQqTtAaZz]|[-+]?(?:\d*\.\d+|\d+)(?:[eE][-+]?\d+)?", d):
        tokens.append(raw)
    polys, cur, pts = [], (0.0, 0.0), []
    start, i = (0.0, 0.0), 0
    last_cmd, c2 = "", None

    def num():
        nonlocal i
        v = float(tokens[i])
        i += 1
        return v

    while i < len(tokens):
        t = tokens[i]
        if _CMD.fullmatch(t):
            i += 1
            cmd = t
        else:
            cmd = last_cmd      # неявное повторение — сохраняем регистр команды
        rel = cmd.islower()
        c = cmd.upper()
        last_cmd = cmd

        if c == "M":
            x, y = num(), num()
            cur = (cur[0] + x, cur[1] + y) if rel else (x, y)
            if pts:
                polys.append(pts)
            pts = [cur]
            start = cur
            last_cmd = "l" if rel else "L"
        elif c == "L":
            x, y = num(), num()
            cur = (cur[0] + x, cur[1] + y) if rel else (x, y)
            pts.append(cur)
        elif c == "H":
            x = num()
            cur = (cur[0] + x, cur[1]) if rel else (x, cur[1])
            pts.append(cur)
        elif c == "V":
            y = num()
            cur = (cur[0], cur[1] + y) if rel else (cur[0], y)
            pts.append(cur)
        elif c in "CS":
            if c == "C":
                x1, y1 = num(), num()
                p1 = (cur[0] + x1, cur[1] + y1) if rel else (x1, y1)
            else:
                p1 = c2 if c2 else cur
            x2, y2 = num(), num()
            p2 = (cur[0] + x2, cur[1] + y2) if rel else (x2, y2)
            x, y = num(), num()
            p3 = (cur[0] + x, cur[1] + y) if rel else (x, y)
            pts.extend(_bezier3(cur, p1, p2, p3))
            c2 = (2 * p3[0] - p2[0], 2 * p3[1] - p2[1])
            cur = p3
        elif c in "QT":
            if c == "Q":
                x1, y1 = num(), num()
                p1 = (cur[0] + x1, cur[1] + y1) if rel else (x1, y1)
            else:
                p1 = c2 if c2 else cur
            x, y = num(), num()
            p2 = (cur[0] + x, cur[1] + y) if rel else (x, y)
            pts.extend(_quad(cur, p1, p2))
            c2 = (2 * p2[0] - p1[0], 2 * p2[1] - p1[1])
            cur = p2
        elif c == "A":
            rx, ry, rot = num(), num(), num()
            large, sweep = int(num()), int(num())
            x, y = num(), num()
            p1 = (cur[0] + x, cur[1] + y) if rel else (x, y)
            pts.extend(_arc(cur, rx, ry, rot, large, sweep, p1))
            cur = p1
        elif c == "Z":
            if pts:
                pts.append(pts[0])
                polys.append(pts)
                pts = []
            cur = start
        c2 = None if c not in "CSQT" else c2
    if pts:
        polys.append(pts)
    return polys


def _circle_points(cx, cy, r, n=36):
    return [(cx + r * math.cos(2 * math.pi * i / n),
             cy + r * math.sin(2 * math.pi * i / n)) for i in range(n + 1)]


def render_icon(svg_path: Path, size: int = 96) -> Image.Image:
    """Рендерит Lucide-иконку: белый штрих на прозрачном фоне."""
    tree = ET.parse(svg_path)
    root = tree.getroot()
    k = size * SS / 24.0
    width = int(round(2.0 * k))          # штрих 2 юнита
    img = Image.new("RGBA", (size * SS, size * SS), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)

    def stroke(points):
        pts = [(x * k, y * k) for x, y in points]
        if not pts:
            return
        if len(pts) == 1:
            r = width / 2
            x, y = pts[0]
            draw.ellipse([x - r, y - r, x + r, y + r], fill=WHITE)
            return
        draw.line(pts, fill=WHITE, width=width, joint="curve")
        r = width / 2            # круглые концы и соединения
        for x, y in (pts[0], pts[-1]):
            draw.ellipse([x - r, y - r, x + r, y + r], fill=WHITE)

    for el in root.iter():
        tag = el.tag.split("}")[-1]
        if tag == "path" and el.get("d"):
            for poly in _parse_path(el.get("d")):
                stroke(poly)
        elif tag == "circle":
            stroke(_circle_points(float(el.get("cx", 0)), float(el.get("cy", 0)),
                                  float(el.get("r", 0))))
        elif tag == "ellipse":
            cx, cy = float(el.get("cx", 0)), float(el.get("cy", 0))
            rx, ry = float(el.get("rx", 0)), float(el.get("ry", 0))
            stroke([(cx + rx * math.cos(2 * math.pi * i / 36),
                     cy + ry * math.sin(2 * math.pi * i / 36)) for i in range(37)])
        elif tag == "line":
            stroke([(float(el.get("x1", 0)), float(el.get("y1", 0))),
                    (float(el.get("x2", 0)), float(el.get("y2", 0)))])
        elif tag in ("polyline", "polygon"):
            pts = [tuple(map(float, p.split(",")))
                   for p in re.findall(r"[-\d.]+,[-\d.]+", el.get("points", ""))]
            if tag == "polygon" and pts:
                pts.append(pts[0])
            stroke(pts)
        elif tag == "rect":
            x, y = float(el.get("x", 0)), float(el.get("y", 0))
            w, h = float(el.get("width", 0)), float(el.get("height", 0))
            r = float(el.get("rx", 0) or 0)
            if r:
                stroke(_rounded_rect_points(x, y, w, h, r))
            else:
                stroke([(x, y), (x + w, y), (x + w, y + h), (x, y + h), (x, y)])

    return img.resize((size, size), Image.LANCZOS)


def _rounded_rect_points(x, y, w, h, r, n=10):
    pts = []
    for cx, cy, a0 in ((x + w - r, y + r, -90), (x + w - r, y + h - r, 0),
                       (x + r, y + h - r, 90), (x + r, y + r, 180)):
        for i in range(n + 1):
            a = math.radians(a0 + 90 * i / n)
            pts.append((cx + r * math.cos(a), cy + r * math.sin(a)))
    pts.append(pts[0])
    return pts


def ic_window():
    """Иконки управления окном: развернуть и восстановить."""
    for name in ("maximize", "restore"):
        img = Image.new("RGBA", (96, 96), (0, 0, 0, 0))
        d = ImageDraw.Draw(img)
        if name == "maximize":
            d.rounded_rectangle([20, 20, 76, 76], radius=8,
                                outline=WHITE, width=7)
        else:
            d.rounded_rectangle([12, 28, 58, 74], radius=6, outline=WHITE, width=7)
            d.rounded_rectangle([38, 14, 84, 60], radius=6, outline=WHITE, width=7)
        img.save(ICONS / f"{name}.png")


# ============================== фон приложения ==============================

def make_bg(name, base, glows):
    """
    Фон: глубокий базовый тон + мягкие цветовые свечения (glass-inspired).
    Свечения рисуются размытыми эллипсами — бережно, без «мыла».
    """
    w, h = 2560, 1600
    img = Image.new("RGBA", (w, h), base + (255,))
    for cx, cy, radius, color, alpha in glows:
        layer = Image.new("RGBA", (w, h), (0, 0, 0, 0))
        d = ImageDraw.Draw(layer)
        x, y, r = cx * w, cy * h, radius
        d.ellipse([x - r, y - r * 0.8, x + r, y + r * 0.8], fill=color + (alpha,))
        layer = layer.filter(ImageFilter.GaussianBlur(r * 0.5))
        img = Image.alpha_composite(img, layer)
    img = img.convert("RGB").resize((1600, 1000), Image.LANCZOS)
    img.save(ROOT / name)


# ================================= запуск =================================

def main():
    ICONS.mkdir(exist_ok=True)
    made = 0
    for target, source in ICONS_MAP.items():
        svg = LUCIDE / f"{source}.svg"
        if not svg.exists():
            print("нет исходника:", svg.name)
            continue
        render_icon(svg).save(ICONS / f"{target}.png")
        made += 1
    # фон тёмной темы: глубокий #151317 + розово-бордовые свечения
    ic_window()
    make_bg("bg_dark.png", (21, 19, 23), [
        (0.16, 0.10, 620, (217, 76, 145), 30),
        (0.86, 0.88, 700, (166, 59, 112), 34),
        (0.55, 0.45, 800, (120, 60, 100), 16),
    ])
    # фон светлой темы: молочный фарфор + нежно-розовые свечения
    make_bg("bg_light.png", (244, 237, 234), [
        (0.14, 0.08, 560, (232, 160, 192), 70),
        (0.88, 0.90, 640, (242, 201, 168), 55),
        (0.50, 0.50, 760, (255, 255, 255), 90),
    ])
    print(f"иконок Lucide: {made}, фон: bg_light.png, bg_dark.png")


if __name__ == "__main__":
    main()

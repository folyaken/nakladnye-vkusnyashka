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
    "arrow": "arrow-right",
    "chevron": "chevron-down",
    "search": "search",
    "printer": "printer",
    "docs": "file-text",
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


# ============================== фон приложения ==============================

def _wave_band(d, w, h, y_center, amp, periods, phase, color):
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
    d.polygon([(x - 0.55 * s, y), (x + 0.55 * s, y),
               (x + 0.38 * s, y + 0.8 * s), (x - 0.38 * s, y + 0.8 * s)],
              outline=color, width=lw)
    for k in (-0.22, 0.0, 0.22):
        d.line([x + k * s, y + 0.06 * s, x + k * s * 0.72, y + 0.74 * s],
               fill=color, width=lw)
    d.arc([x - 0.55 * s, y - 0.42 * s, x + 0.55 * s, y + 0.18 * s],
          185, 355, fill=color, width=lw)
    d.arc([x - 0.42 * s, y - 0.62 * s, x + 0.42 * s, y + 0.02 * s],
          185, 355, fill=color, width=lw)
    d.arc([x - 0.28 * s, y - 0.8 * s, x + 0.28 * s, y - 0.14 * s],
          185, 355, fill=color, width=lw)
    d.ellipse([x - 0.11 * s, y - 1.02 * s, x + 0.11 * s, y - 0.8 * s],
              outline=color, width=lw)


def _croissant(d, x, y, s, color, lw):
    d.arc([x - 0.9 * s, y - 0.75 * s, x + 0.9 * s, y + 0.85 * s],
          195, 345, fill=color, width=int(lw * 2.6))
    for ang in (215, 250, 285, 320):
        a = math.radians(ang)
        cx, cy = x + 0.9 * s * math.cos(a), y + 0.05 * s + 0.8 * s * math.sin(a)
        d.line([cx - 0.12 * s, cy - 0.12 * s, cx + 0.12 * s, cy + 0.12 * s],
               fill=color, width=lw)
    d.arc([x - 1.12 * s, y + 0.2 * s, x - 0.66 * s, y + 0.66 * s],
          90, 330, fill=color, width=lw)
    d.arc([x + 0.66 * s, y + 0.2 * s, x + 1.12 * s, y + 0.66 * s],
          210, 90, fill=color, width=lw)


def make_bg(name, base, waves, doodle):
    scale = 2
    w, h = 2560 * scale, 1600 * scale
    img = Image.new("RGB", (w, h), base)
    d = ImageDraw.Draw(img, "RGBA")
    _wave_band(d, w, h, 0.13 * h, 0.045 * h, 1.6, 0.4, waves[0])
    _wave_band(d, w, h, 0.07 * h, 0.03 * h, 2.2, 2.1, waves[1])
    _wave_band(d, w, h, 0.88 * h, 0.05 * h, 1.4, 3.4, waves[0])
    _wave_band(d, w, h, 0.95 * h, 0.035 * h, 2.0, 1.2, waves[1])
    lw = 5 * scale
    _cupcake(d, 0.56 * w, 0.13 * h, 0.052 * w, doodle, lw)
    _cupcake(d, 0.06 * w, 0.72 * h, 0.042 * w, doodle, lw)
    _cupcake(d, 0.92 * w, 0.32 * h, 0.038 * w, doodle, lw)
    _croissant(d, 0.13 * w, 0.12 * h, 0.05 * w, doodle, lw)
    _croissant(d, 0.86 * w, 0.82 * h, 0.045 * w, doodle, lw)
    _croissant(d, 0.42 * w, 0.9 * h, 0.04 * w, doodle, lw)
    for x, y, s in ((0.24, 0.32, 34), (0.68, 0.18, 26), (0.5, 0.55, 22),
                    (0.79, 0.46, 30), (0.2, 0.86, 26), (0.95, 0.6, 22)):
        _heart(d, x * w, y * h, s * scale, doodle, lw)
    for x, y, s in ((0.36, 0.2, 26), (0.6, 0.36, 20), (0.15, 0.5, 24),
                    (0.72, 0.66, 22), (0.44, 0.76, 18), (0.88, 0.16, 22)):
        _sparkle(d, x * w, y * h, s * scale, doodle)
    img = img.filter(ImageFilter.GaussianBlur(0.8 * scale))
    img = img.resize((w // scale, h // scale), Image.LANCZOS)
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
    make_bg("bg_light.png", (245, 242, 240),
            [(247, 237, 241), (240, 231, 235)], (234, 220, 227))
    make_bg("bg_dark.png", (33, 27, 34),
            [(39, 32, 41), (50, 40, 49)], (62, 48, 57))
    print(f"иконок Lucide: {made}, фон: bg_light.png, bg_dark.png")


if __name__ == "__main__":
    main()

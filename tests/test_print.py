# -*- coding: utf-8 -*-
"""
Печать напрямую из программы: PDF-файл и рендер бланка (QPainter).
Запуск: python tests/test_print.py
"""
import sys
import tempfile
from datetime import datetime
from pathlib import Path

# на Windows консоль по умолчанию cp1252 — кириллица в логах её ломает
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

ROOT = Path(__file__).resolve().parents[1]
TMP = Path(tempfile.mkdtemp(prefix="nakladnye_test_"))
sys.path.insert(0, str(ROOT))

from PySide6.QtGui import QImage, QPainter  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

_app = QApplication.instance() or QApplication([])

import core as app  # noqa: E402
import print_form  # noqa: E402

app.app_folder = lambda: str(TMP)

ok = True


def check(label, got, expected):
    global ok
    good = got == expected
    ok = ok and good
    print(("  OK  " if good else " FAIL "), label, "->", repr(got),
          "" if good else f"(ожидалось {expected!r})")


LINES = [
    {"name": "Хлеб (коробка 20 шт)", "qty": 10, "price": 900.0,
     "sum": 9000.0, "weight": 120.0},
    {"name": "Булочка «Мак»", "qty": 1.5, "price": 1320.0,
     "sum": 1980.0, "weight": 7.2},
    {"name": "Торт", "qty": 2, "price": 850.0, "sum": 1700.0, "weight": None},
]
TOTAL = 12680.0
TOTAL_WEIGHT = 127.2
DATE = datetime(2026, 12, 21)

print("== PDF ==")
pdf = TMP / "Накладная_7.pdf"
check("save_pdf", print_form.save_pdf(str(pdf), 7, DATE, "Магазин «Ромашка»",
                                      LINES, TOTAL, TOTAL_WEIGHT), True)
check("файл создан", pdf.exists(), True)
check("размер PDF", pdf.stat().st_size > 2000, True)
with open(pdf, "rb") as handle:
    check("заголовок PDF", handle.read(4), b"%PDF")

print("== рендер бланка (изображение) ==")
img = QImage(1240, 1754, QImage.Format_RGB32)   # А4 при ~150 dpi
img.fill(0xFFFFFFFF)
painter = QPainter(img)
print_form.draw_invoice(painter, 1240 / 210.0, 7, DATE, "Магазин «Ромашка»",
                        LINES, TOTAL, TOTAL_WEIGHT)
painter.end()

black = 0
for y in range(0, 1754, 4):
    for x in range(0, 1240, 4):
        if img.pixel(x, y) != 0xFFFFFFFF:
            black += 1
check("бланк нарисован (есть пиксели)", black > 300, True)

print("== плотная вёрстка (20 позиций) ==")
many = [{"name": f"Товар {i}", "qty": 1, "price": 10.0,
         "sum": 10.0, "weight": 1.0} for i in range(1, 21)]
img2 = QImage(1240, 1754, QImage.Format_RGB32)
img2.fill(0xFFFFFFFF)
painter = QPainter(img2)
print_form.draw_invoice(painter, 1240 / 210.0, 8, DATE, "ИП Иванов",
                        many, 200.0, 20.0)
painter.end()
check("20 позиций — без исключений", True, True)

print("== без веса ==")
pdf3 = TMP / "Накладная_9.pdf"
check("save_pdf без веса",
      print_form.save_pdf(str(pdf3), 9, DATE, "ИП Иванов",
                          [LINES[2]], 1700.0, None), True)
check("файл создан", pdf3.exists(), True)

print("\nИТОГ:", "ok" if ok else "ЕСТЬ ОШИБКИ")
sys.exit(0 if ok else 1)

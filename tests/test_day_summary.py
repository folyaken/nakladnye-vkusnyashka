# -*- coding: utf-8 -*-
"""
Итог дня: коробки по товарам за день, порядок как в прайсе.
Запуск: python tests/test_day_summary.py
"""
import os
import sys
import tempfile
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook

# на Windows консоль по умолчанию cp1252 — кириллица в логах её ломает
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

ROOT = Path(__file__).resolve().parents[1]
TMP = Path(tempfile.mkdtemp(prefix="nakladnye_test_"))
sys.path.insert(0, str(ROOT))
import core as app  # noqa: E402

app.app_folder = lambda: str(TMP)

ok = True


def check(label, got, expected):
    global ok
    good = got == expected
    ok = ok and good
    print(("  OK  " if good else " FAIL "), label, "->", repr(got),
          "" if good else f"(ожидалось {expected!r})")


# прайс: три товара в заданном порядке
wb = Workbook()
ws = wb.active
ws.append(["Товар", "Цена", "Вес"])
ws.append(["А товар", 100, 1])
ws.append(["Б товар", 200, 1])
ws.append(["В товар", 300, 1])
wb.save(app.external_path("products.xlsx"))
wb.close()


def record(number, created, lines):
    app.save_invoice_record(
        os.path.join(app.history_folder(), f"Накладная_{number}.html"),
        {"number": number, "created": created, "buyer": "Магазин",
         "lines": lines, "total": 0, "total_weight": 0,
         "html": f"Накладная_{number}.html"})


os.makedirs(app.history_folder(), exist_ok=True)
record(1, "2026-12-20T09:00:00", [
    {"name": "Б товар", "qty": 2},
    {"name": "А товар", "qty": 1.5},
    {"name": "З товар", "qty": 1},       # не из прайса
])
record(2, "2026-12-20T18:00:00", [
    {"name": "А товар", "qty": 1},
    {"name": "В товар", "qty": 3},
])
record(3, "2026-12-19T12:00:00", [      # другой день
    {"name": "А товар", "qty": 100},
])

print("== коробки по товарам ==")
rows = app.day_totals("2026-12-20")
check("порядок по прайсу, чужой в конце",
      [name for name, _ in rows], ["А товар", "Б товар", "В товар", "З товар"])
check("суммы коробок", [qty for _, qty in rows], [2.5, 2, 3, 1.0])
check("другой день — только он", app.day_totals("2026-12-19"), [("А товар", 100.0)])
check("пустой день", app.day_totals("2026-12-21"), [])

print("== HTML итога ==")
html = app.build_day_summary_html(datetime(2026, 12, 20), rows)
check("заголовок", "Итог за день" in html, True)
check("порядок строк в html",
      [html.index(n) for n in ("А товар", "Б товар", "В товар", "З товар")],
      sorted(html.index(n) for n in ("А товар", "Б товар", "В товар", "З товар")))
check("итого коробок", app.format_qty(8.5) in html, True)
check("дата", f'«20» {app.MONTHS_RU[11]} 2026' in html, True)
check("пустой день тоже открывается",
      "накладных нет" in app.build_day_summary_html(datetime(2026, 12, 21), []), True)

print("\nИТОГ:", "ok" if ok else "ЕСТЬ ОШИБКИ")
sys.exit(0 if ok else 1)

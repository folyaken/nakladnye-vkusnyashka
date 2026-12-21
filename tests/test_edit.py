# -*- coding: utf-8 -*-
"""
Правки справочников прямо в программе: кг/цена в products.xlsx,
добавление/переименование/удаление покупателей в buyers.xlsx.
Запуск: python tests/test_edit.py
"""
import sys
import tempfile
from pathlib import Path

from openpyxl import Workbook, load_workbook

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


print("== правка кг и цены в products.xlsx ==")
# файл как у пользователя: строка «ПРАЙС-ЛИСТ» над шапкой
path = TMP / "products.xlsx"
wb = Workbook()
ws = wb.active
ws.append(["ПРАЙС-ЛИСТ"])
ws.append(["Наименование", "Вес, кг", "Цена за 1 кг", "Цена коробки"])
ws.append(["Сырники", 2, 315, 630])
ws.append(["Язычок", 2, 284, 568])
wb.save(path)
wb.close()

check("сохранение", app.save_product_price(str(path), "Язычок", 2.5, 700), True)
check("нет такого товара", app.save_product_price(str(path), "Нет тут", 1, 1), False)

products = app.load_products(str(path))
by_name = {p.name: p for p in products}
check("вес обновлён", by_name["Язычок"].weight, 2.5)
check("цена обновлена", by_name["Язычок"].price, 700.0)
check("сосед не тронут", by_name["Сырники"].price, 630.0)

wb = load_workbook(str(path))
ws = wb.active
check("заголовок на месте", ws.cell(row=1, column=1).value, "ПРАЙС-ЛИСТ")
check("цена за 1 кг пересчитана", ws.cell(row=4, column=3).value, 280.0)
wb.close()

check("вес 0 — цена за кг пустая",
      app.save_product_price(str(path), "Язычок", 0, 700), True)
wb = load_workbook(str(path))
ws = wb.active
check("цена за кг очищена", ws.cell(row=4, column=3).value, None)
wb.close()

print("== покупатели: добавить / переименовать / удалить ==")
bpath = TMP / "buyers.xlsx"
app.create_buyers_template(str(bpath))
check("шаблон", app.load_buyers(str(bpath)), app.SAMPLE_BUYERS)

check("добавлен", app.add_buyer_row(str(bpath), "Магазин «Весна»"), True)
check("дубль не добавлен", app.add_buyer_row(str(bpath), "  Магазин «Весна» "), True)
check("стало +1", len(app.load_buyers(str(bpath))), len(app.SAMPLE_BUYERS) + 1)

check("переименован",
      app.rename_buyer_row(str(bpath), "Магазин «Весна»", "Магазин «Лето»"), True)
names = app.load_buyers(str(bpath))
check("новое имя", "Магазин «Лето»" in names, True)
check("старого нет", "Магазин «Весна»" in names, False)

check("удалён", app.delete_buyer_row(str(bpath), "Магазин «Лето»"), True)
check("список прежний", app.load_buyers(str(bpath)), app.SAMPLE_BUYERS)
check("удалить несуществующего", app.delete_buyer_row(str(bpath), "Нет тут"), False)

print("== битые пути не роняют ==")
check("битый products", app.save_product_price(str(TMP / "нет.xlsx"), "X", 1, 1), False)
check("битый buyers", app.add_buyer_row(str(TMP / "нет.xlsx"), "X"), False)

print("\nИТОГ:", "ok" if ok else "ЕСТЬ ОШИБКИ")
sys.exit(0 if ok else 1)

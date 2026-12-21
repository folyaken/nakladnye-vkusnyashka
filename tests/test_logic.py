# -*- coding: utf-8 -*-
"""
Проверка бизнес-логики core.py без графики (миграция на PySide).
Запуск: python tests/test_logic.py
"""
import os
import shutil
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

# изоляция: файлы настроек и истории пишем во временную папку
app.app_folder = lambda: str(TMP)

ok = True


def check(label, got, expected):
    global ok
    good = got == expected
    ok = ok and good
    print(("  OK  " if good else " FAIL "), label, "->", repr(got),
          "" if good else f"(ожидалось {expected!r})")


print("== числа ==")
check("format_money(1234.5)", app.format_money(1234.5), "1 234,50")
check("format_qty(5.0)", app.format_qty(5.0), "5")
check("format_qty(1.5)", app.format_qty(1.5), "1,5")
check("format_weight(0.625, кг)", app.format_weight(0.625, suffix=True), "0,625 кг")
check("format_weight(12.5)", app.format_weight(12.5), "12,5")
check("format_weight(None)", app.format_weight(None), "—")
check("parse_number('1,5')", app.parse_number("1,5"), 1.5)
check("parse_number('abc')", app.parse_number("abc"), None)
check("parse_number('')", app.parse_number(""), None)

print("== прописью ==")
check("1234.50", app.money_in_words(1234.50),
      "Одна тысяча двести тридцать четыре рубля 50 копеек")
check("0", app.money_in_words(0), "Ноль рублей 00 копеек")
check("2000000.99", app.money_in_words(2000000.99),
      "Два миллиона рублей 99 копеек")

print("== имена файлов ==")
check("safe_filename", app.safe_filename('Магазин "Ромашка"/№1'), "Магазин_Ромашка№1")

print("== справочник товаров ==")
path = TMP / "products.xlsx"
app.create_products_template(str(path))
products = app.load_products(str(path))
check("товаров загружено", len(products), len(app.SAMPLE_PRODUCTS))
check("вес первого товара", products[0].weight, app.SAMPLE_PRODUCTS[0][1])
check("цена первого товара (коробки)", products[0].price, app.SAMPLE_PRODUCTS[0][3])

# формат реального прайса: цена коробки, а не цена за кг
wb = Workbook()
ws = wb.active
ws.append(["Наименование", "Вес, кг", "Цена за 1 кг", "Цена коробки"])
ws.append(["Фантазия груша", 2.5, 332, 830])
wb.save(TMP / "real_format.xlsx")
real = app.load_products(str(TMP / "real_format.xlsx"))
check("взята цена коробки, не за кг",
      (real[0].name, real[0].price, real[0].weight), ("Фантазия груша", 830.0, 2.5))

# над таблицей есть строки-заголовки листа («ПРАЙС-ЛИСТ», дата и т. п.)
wb = Workbook()
ws = wb.active
ws.append(["ПРАЙС-ЛИСТ от 01.09.2026"])
ws.append([])
ws.append(["Наименование", "Вес, кг", "Цена за 1 кг", "Цена коробки"])
ws.append(["Улитка", 2, 358, 716])
ws.append(["Итого"])
wb.save(TMP / "titled.xlsx")
titled = app.load_products(str(TMP / "titled.xlsx"))
check("шапка не в первой строке",
      [(p.name, p.price) for p in titled], [("Улитка", 716.0)])

# старый формат без веса
wb = Workbook()
ws = wb.active
ws.append(["Товар", "Цена"])
ws.append(["Булка", 30.5])
wb.save(TMP / "old_format.xlsx")
old = app.load_products(str(TMP / "old_format.xlsx"))
check("без столбца «Вес»", (old[0].name, old[0].price, old[0].weight),
      ("Булка", 30.5, 0.0))

# вес через запятую, кривые строки
wb = Workbook()
ws = wb.active
ws.append(["Товар", "Цена", "Вес, кг"])
ws.append(["Коробка булочек", "1320", "4,8"])
ws.append([None, 10, 1])          # пустое имя -> пропуск
ws.append(["Коробка булочек", 999, 9])  # дубль -> пропуск
ws.append(["Торт", "нет", "х"])   # кривые цена/вес -> 0
wb.save(TMP / "weights.xlsx")
weighed = app.load_products(str(TMP / "weights.xlsx"))
check("вес через запятую", weighed[0].weight, 4.8)
check("дубли и пустые пропускаются", len(weighed), 2)
check("кривой вес -> 0", weighed[1].weight, 0.0)

# без заголовка
wb = Workbook()
ws = wb.active
ws.append(["Пирожок", "30,50"])
wb.save(TMP / "no_header.xlsx")
check("без заголовка",
      [(p.name, p.price) for p in app.load_products(str(TMP / "no_header.xlsx"))],
      [("Пирожок", 30.5)])

print("== отсутствующие и битые файлы ==")
check("нет products.xlsx -> пусто, без падения",
      app.load_products(str(TMP / "нет_такого.xlsx")), [])
check("нет buyers.xlsx -> пусто, без падения",
      app.load_buyers(str(TMP / "нет_такого.xlsx")), [])
broken = TMP / "битый.xlsx"
broken.write_bytes("это не excel".encode())
check("битый products.xlsx -> пусто, без падения",
      app.load_products(str(broken)), [])
check("битый buyers.xlsx -> пусто, без падения",
      app.load_buyers(str(broken)), [])

print("== справочник покупателей ==")
buyers_path = TMP / "buyers.xlsx"
app.create_buyers_template(str(buyers_path))
check("покупателей загружено", app.load_buyers(str(buyers_path)), app.SAMPLE_BUYERS)

wb = Workbook()
ws = wb.active
ws.append(["Магазин", "Примечание"])
ws.append(["ИП Петров", "центр"])
ws.append(["ИП Петров", "дубль"])
ws.append([None, "пусто"])
ws.append(["Магазин «Свет»", "окраина"])
wb.save(TMP / "buyers2.xlsx")
check("свой заголовок + дубли",
      app.load_buyers(str(TMP / "buyers2.xlsx")), ["ИП Петров", "Магазин «Свет»"])

print("== накладная ==")
lines = [
    {"name": "Хлеб (коробка 20 шт)", "qty": 10, "price": 900.0, "sum": 9000.0, "weight": 120.0},
    {"name": 'Булочка «Мак» <тест>', "qty": 1.5, "price": 1320.0, "sum": 1980.0, "weight": 7.2},
    {"name": "Торт", "qty": 2, "price": 850.0, "sum": 1700.0, "weight": None},
]
total = round(sum(l["sum"] for l in lines), 2)
total_weight = round(sum(l["weight"] for l in lines if l["weight"]), 3)
html = app.build_invoice_html(7, datetime(2026, 12, 19), 'Магазин "Ромашка"',
                              lines, total, total_weight)
check("колонка «Кол-во кг» есть", "<th>Кол-во кг</th>" in html, True)
check("колонка «Кол-во коробок» есть", "<th>Кол-во коробок</th>" in html, True)
check("колонка «Цена за 1 кг» есть", "<th>Цена за 1 кг</th>" in html, True)
check("цена за кг посчитана", "75,00" in html.replace("\xa0", " "), True)
check("вес строки", "120 кг" in html.replace("\xa0", " "), True)
check("вес без данных -> прочерк", "—" in html, True)
check("общий вес", "127,2 кг" in html.replace("\xa0", " "), True)
check("итого", "12 680,00".replace(" ", "\xa0") in html, True)
check("без автопечати", "window.print(); }, 400)" in html, False)
check("экранирование", "&lt;тест&gt;" in html, True)

no_weight = app.build_invoice_html(8, datetime(2026, 12, 19), "ИП Иванов",
                                   [lines[2]], 1700.0)
check("без веса колонки нет", "<th>Кол-во кг</th>" in no_weight, False)
check("без веса цена за коробку", "<th>Цена за коробку, руб.</th>" in no_weight, True)
check("итого 4 колонки", 'colspan="4"' in no_weight, True)

auto = app.build_invoice_html(9, datetime(2026, 12, 19), "ИП Иванов",
                              [lines[2]], 1700.0, None, auto_print=True)
check("автопечать", "window.print(); }, 400)" in auto, True)

print("== формат печати: А4 с разрезанием ==")
check("лист А4", "@page { size: A4 portrait" in html, True)
check("линия отреза", "линия отреза" in html, True)
check("верхняя половина листа", 'class="half"' in html, True)
check("строка «Дата» убрана", '<td class="key">Дата:</td>' in html, False)
check("подсказка про разрезание", "разрезать по пунктирной линии" in html, True)
check("подгонка бланка (страховка)", "scrollHeight" in html, True)

many = [{"name": f"Товар {i}", "qty": 1, "price": 10.0, "sum": 10.0, "weight": 1.0}
        for i in range(1, 13)]
many_html = app.build_invoice_html(10, datetime(2026, 12, 19), "ИП Иванов",
                                   many, 120.0, 12.0)
check("12 позиций -> плотная вёрстка", 'class="half dense"' in many_html, True)
check("3 позиции -> обычная вёрстка", 'class="half dense"' in html, False)

print("== история ==")
folder = app.history_folder()
os.makedirs(folder, exist_ok=True)
rec1 = {"number": 1, "created": "2026-12-18T10:00:00", "buyer": "ИП Иванов",
        "lines": [lines[2]], "total": 1700.0, "total_weight": None,
        "html": "Накладная_1.html"}
rec2 = {"number": 2, "created": "2026-12-19T12:30:00", "buyer": "Магазин «Свет»",
        "lines": lines, "total": total, "total_weight": total_weight,
        "html": "Накладная_2.html"}
app.save_invoice_record(os.path.join(folder, rec2["html"]), rec2)
app.save_invoice_record(os.path.join(folder, rec1["html"]), rec1)
with open(os.path.join(folder, "битый.json"), "w", encoding="utf-8") as f:
    f.write("{это не json")
history = app.load_history()
check("история: две записи", len(history), 2)
check("новые сверху", [r["number"] for r in history], [2, 1])
check("битый файл пропущен", all(r.get("number") for r in history), True)

# HTML потерялся — восстанавливается из данных
path1 = app.record_html_path(history[1])
check("восстановление HTML", os.path.exists(path1), True)
restored = open(path1, encoding="utf-8").read()
check("восстановленная без веса", "<th>Кол-во кг</th>" in restored, False)

copy = app.record_print_copy(history[0])
check("копия для печати создана", bool(copy) and os.path.exists(copy), True)
check("в копии автопечать",
      "window.print(); }, 400)" in open(copy, encoding="utf-8").read(), True)

print("== настройки ==")
app.save_settings({"last_number": 3, "added_buyers": ["ИП Новый"]})
check("чтение настроек", app.load_settings()["added_buyers"], ["ИП Новый"])

shutil.rmtree(TMP, ignore_errors=True)

print()
print("ИТОГ:", "всё хорошо" if ok else "ЕСТЬ ОШИБКИ")
sys.exit(0 if ok else 1)

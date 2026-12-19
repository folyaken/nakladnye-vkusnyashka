# -*- coding: utf-8 -*-
"""
Накладные «Вкусняшка» — простая программа для приёма заказов по телефону.

Что делает:
  1. При запуске ОДИН РАЗ читает справочник товаров products.xlsx
     (товар, цена, вес упаковки) и справочник покупателей buyers.xlsx в память.
  2. Оператор вводит магазин (с автодополнением) и добавляет строки заказа
     (товар выбирается из списка, цена подставляется автоматически).
  3. По кнопке «Сформировать накладную» создаётся HTML-файл и сразу
     открывается в браузере — остаётся нажать Ctrl+P и распечатать.
  4. Каждая накладная сохраняется в историю по дням — в любое время
     её можно найти в разделе «История» и распечатать заново.

Сборка в .exe (Windows):
    pyinstaller --onefile --noconsole --name "Накладные" app.py
Файлы products.xlsx и buyers.xlsx должны лежать РЯДОМ с .exe
(внутрь они не упаковываются — цены можно менять без пересборки).
"""

from __future__ import annotations

import json
import os
import re
import sys
import tempfile
import webbrowser
from dataclasses import dataclass
from datetime import datetime
from html import escape
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import customtkinter as ctk
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

# --------------------------------------------------------------------------
# НАСТРОЙКИ, КОТОРЫЕ МОЖНО МЕНЯТЬ
# --------------------------------------------------------------------------

APP_TITLE = "Накладные «Вкусняшка»"
SUPPLIER_NAME = 'ИП Калоян Лена Вараздатовна Ватцап "Вкусняшка"'

PRODUCTS_FILE = "products.xlsx"        # справочник товаров (рядом с .exe)
BUYERS_FILE = "buyers.xlsx"            # справочник покупателей (рядом с .exe)
SETTINGS_FILE = "settings.json"        # номер накладной + добавленные покупатели
INVOICES_DIR = "Накладные"             # куда складывать готовые накладные (история)

# --------------------------------------------------------------------------
# ОФОРМЛЕНИЕ (светлая тема, крупные шрифты)
# --------------------------------------------------------------------------

if sys.platform.startswith("win"):
    FAMILY = "Segoe UI"
elif sys.platform == "darwin":
    FAMILY = "Helvetica Neue"
else:
    FAMILY = "DejaVu Sans"

# Все цвета заданы парами (светлая тема, тёмная тема) — customtkinter
# переключает их сам при смене темы, без перерисовки кода и лишней нагрузки.
# Светлая тема — мягкий неоморфизм: светлый фон, светлые «поднятые» карточки.
# Тёмная тема — тёмное стекло: глубокий фон, чуть светлее панели с кромкой.
COLOR_BG = ("#E9EEF6", "#151B23")           # фон окна
COLOR_CARD = ("#F4F8FD", "#202832")         # карточки
COLOR_HEADER = ("#E3EBF6", "#27303D")       # шапка таблицы
COLOR_TEXT = ("#1D2A38", "#E9EFF7")
COLOR_MUTED = ("#68798D", "#93A2B5")
COLOR_BLUE = ("#4C7DFF", "#6D93FF")         # акцент
COLOR_BLUE_HOVER = ("#3A66E0", "#87A6FF")
COLOR_GREEN = ("#2FA36B", "#37B982")        # главная кнопка
COLOR_GREEN_HOVER = ("#24875A", "#44C692")
COLOR_RED = ("#E05757", "#E57070")
COLOR_RED_HOVER = ("#C74444", "#F08585")
COLOR_GREY = ("#DCE5F1", "#2B3542")         # нейтральные кнопки
COLOR_GREY_HOVER = ("#C7D4E6", "#394352")
COLOR_BORDER = ("#CBD8E8", "#33404F")       # рамки полей ввода
COLOR_HIGHLIGHT = ("#FFFFFF", "#2C3745")    # кромка карточек (эффект стекла)

# ширина колонок таблицы заказа (в пикселях)
W_NUM, W_QTY, W_WEIGHT, W_PRICE, W_SUM, W_DEL = 46, 105, 115, 110, 145, 48

NBSP = " "


def font(size: int, bold: bool = False) -> tuple:
    """Шрифт в виде кортежа — работает без созданного окна и масштабируется."""
    return (FAMILY, size, "bold") if bold else (FAMILY, size)


# --------------------------------------------------------------------------
# ПУТИ (важно для сборки в .exe через PyInstaller)
# --------------------------------------------------------------------------

def resource_path(relative: str) -> str:
    """
    Путь к файлу, УПАКОВАННОМУ ВНУТРЬ .exe (иконки, шаблоны).
    PyInstaller распаковывает такие файлы во временную папку sys._MEIPASS.
    """
    base = getattr(sys, "_MEIPASS", None)
    if not base:
        base = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, relative)


def app_folder() -> str:
    """
    Папка РЯДОМ с .exe (или с app.py при запуске из исходников).
    Здесь лежит products.xlsx и сюда сохраняются готовые накладные.
    """
    if getattr(sys, "frozen", False):  # запущено как собранный .exe
        argv_dir = os.path.dirname(os.path.abspath(sys.argv[0]))
        if argv_dir and os.path.isdir(argv_dir):
            return argv_dir
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def external_path(name: str) -> str:
    """Путь к файлу рядом с программой."""
    return os.path.join(app_folder(), name)


# --------------------------------------------------------------------------
# ФОРМАТИРОВАНИЕ ЧИСЕЛ
# --------------------------------------------------------------------------

def format_money(value: float, nbsp: bool = False) -> str:
    """1234.5 -> '1 234,50'"""
    space = NBSP if nbsp else " "
    return f"{value:,.2f}".replace(",", space).replace(".", ",")


def format_qty(value: float) -> str:
    """5.0 -> '5', 1.5 -> '1,5'"""
    if abs(value - round(value)) < 1e-9:
        return str(int(round(value)))
    return f"{value:.3f}".rstrip("0").rstrip(".").replace(".", ",")


def format_weight(value: Optional[float], suffix: bool = False) -> str:
    """0.625 -> '0,625', 12.5 -> '12,5' (при suffix=True — с ' кг')"""
    if value is None:
        return "—"
    text = f"{value:.3f}".rstrip("0").rstrip(".").replace(".", ",")
    return f"{text} кг" if suffix else text


def parse_number(text) -> Optional[float]:
    """Превращает '1,5' / ' 2 ' / '120 руб.' в число. None — если не вышло."""
    if text is None:
        return None
    if isinstance(text, (int, float)):
        return float(text)
    cleaned = str(text).strip().replace(NBSP, "").replace(" ", "").replace(",", ".")
    cleaned = re.sub(r"[^0-9.\-]", "", cleaned)
    if cleaned in ("", "-", ".", "-."):
        return None
    try:
        return float(cleaned)
    except ValueError:
        return None


# --------------------------------------------------------------------------
# СУММА ПРОПИСЬЮ
# --------------------------------------------------------------------------

_ONES_M = ("", "один", "два", "три", "четыре", "пять", "шесть", "семь", "восемь", "девять")
_ONES_F = ("", "одна", "две", "три", "четыре", "пять", "шесть", "семь", "восемь", "девять")
_TEENS = ("десять", "одиннадцать", "двенадцать", "тринадцать", "четырнадцать",
          "пятнадцать", "шестнадцать", "семнадцать", "восемнадцать", "девятнадцать")
_TENS = ("", "", "двадцать", "тридцать", "сорок", "пятьдесят",
         "шестьдесят", "семьдесят", "восемьдесят", "девяносто")
_HUNDREDS = ("", "сто", "двести", "триста", "четыреста", "пятьсот",
             "шестьсот", "семьсот", "восемьсот", "девятьсот")


def _plural(number: int, forms: Tuple[str, str, str]) -> str:
    """forms = ('рубль', 'рубля', 'рублей')"""
    n = abs(int(number)) % 100
    if 11 <= n <= 19:
        return forms[2]
    n %= 10
    if n == 1:
        return forms[0]
    if 2 <= n <= 4:
        return forms[1]
    return forms[2]


def _triple_to_words(number: int, female: bool) -> List[str]:
    words: List[str] = []
    hundreds, rest = divmod(number, 100)
    tens, ones = divmod(rest, 10)
    if hundreds:
        words.append(_HUNDREDS[hundreds])
    if tens == 1:
        words.append(_TEENS[ones])
    else:
        if tens:
            words.append(_TENS[tens])
        if ones:
            words.append((_ONES_F if female else _ONES_M)[ones])
    return words


def number_to_words_ru(number: int) -> str:
    number = int(number)
    if number == 0:
        return "ноль"
    words: List[str] = []
    billions, rest = divmod(number, 1_000_000_000)
    millions, rest = divmod(rest, 1_000_000)
    thousands, units = divmod(rest, 1_000)
    if billions:
        words += _triple_to_words(billions, False)
        words.append(_plural(billions, ("миллиард", "миллиарда", "миллиардов")))
    if millions:
        words += _triple_to_words(millions, False)
        words.append(_plural(millions, ("миллион", "миллиона", "миллионов")))
    if thousands:
        words += _triple_to_words(thousands, True)
        words.append(_plural(thousands, ("тысяча", "тысячи", "тысяч")))
    if units:
        words += _triple_to_words(units, False)
    return " ".join(words)


def money_in_words(amount: float) -> str:
    """1234.5 -> 'Одна тысяча двести тридцать четыре рубля 50 копеек'"""
    rubles = int(amount)
    kopecks = int(round((amount - rubles) * 100))
    if kopecks >= 100:
        rubles += 1
        kopecks -= 100
    words = number_to_words_ru(rubles)
    text = (f"{words} {_plural(rubles, ('рубль', 'рубля', 'рублей'))} "
            f"{kopecks:02d} {_plural(kopecks, ('копейка', 'копейки', 'копеек'))}")
    return text[:1].upper() + text[1:]


# --------------------------------------------------------------------------
# СПРАВОЧНИК ТОВАРОВ (читается ОДИН РАЗ при запуске)
# --------------------------------------------------------------------------

@dataclass(frozen=True)
class Product:
    name: str
    price: float
    weight: float = 0.0     # вес одной упаковки, кг (0 — не указан)


# примеры для файла-заглушки: (товар, цена за упаковку, вес упаковки в кг)
SAMPLE_PRODUCTS = [
    ("Хлеб белый формовой (коробка 20 шт)", 900.00, 12.0),
    ("Хлеб ржаной «Дарницкий» (коробка 12 шт)", 630.00, 8.4),
    ("Батон нарезной (коробка 24 шт)", 912.00, 9.6),
    ("Булочка с маком (коробка 60 шт)", 1320.00, 4.8),
    ("Булочка с корицей (коробка 60 шт)", 1500.00, 5.4),
    ("Слойка с яблоком (коробка 40 шт)", 1400.00, 4.0),
    ("Пирожок с картошкой (коробка 50 шт)", 1500.00, 4.5),
    ("Пирожок с капустой (коробка 50 шт)", 1500.00, 4.5),
    ("Сочник с творогом (коробка 40 шт)", 1680.00, 4.4),
    ("Кекс творожный (коробка 24 шт)", 1560.00, 3.6),
    ("Печенье овсяное (коробка 10 пачек)", 1450.00, 5.0),
    ("Рулет маковый (коробка 12 шт)", 1920.00, 4.8),
    ("Торт «Медовик» (коробка 6 шт)", 5100.00, 6.0),
    ("Пицца домашняя (коробка 10 шт)", 2300.00, 5.0),
    ("Лаваш тонкий (коробка 30 шт)", 1200.00, 6.0),
]

# примеры для файла покупателей
SAMPLE_BUYERS = [
    "ИП Иванов И. И.",
    "Магазин «Ромашка», ул. Ленина, 14",
    "Магазин «У дома»",
]


def create_products_template(path: str) -> None:
    """Создаёт products.xlsx с примерами товаров, если файла ещё нет."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Товары"
    ws.append(["Товар", "Цена", "Вес, кг"])
    for name, price, weight in SAMPLE_PRODUCTS:
        ws.append([name, price, weight])
    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 12
    for column in ("A1", "B1", "C1"):
        ws[column].font = Font(bold=True)
    wb.save(path)
    wb.close()


def create_buyers_template(path: str) -> None:
    """Создаёт buyers.xlsx с примерами покупателей, если файла ещё нет."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Покупатели"
    ws.append(["Покупатель"])
    for name in SAMPLE_BUYERS:
        ws.append([name])
    ws.column_dimensions["A"].width = 46
    ws["A1"].font = Font(bold=True)
    wb.save(path)
    wb.close()


def _detect_columns(header_row) -> Tuple[int, int, Optional[int], bool]:
    """
    Ищет колонки «Товар», «Цена» и «Вес» по заголовку.
    Возвращает (товар, цена, вес или None, является ли первая строка заголовком).
    """
    name_keys = ("товар", "наименование", "название", "продукция", "product", "name")
    price_keys = ("цена", "стоимость", "price")
    weight_keys = ("вес", "масса", "weight")
    name_col = price_col = weight_col = None
    for index, value in enumerate(header_row or []):
        text = str(value).strip().lower() if value is not None else ""
        if not text:
            continue
        if name_col is None and any(key in text for key in name_keys):
            name_col = index
        elif price_col is None and any(key in text for key in price_keys):
            price_col = index
        elif weight_col is None and any(key in text for key in weight_keys):
            weight_col = index
    if name_col is not None and price_col is not None:
        return name_col, price_col, weight_col, True
    # заголовка нет — считаем, что это первые колонки с данными
    return 0, 1, None, False


def load_products(path: str) -> List[Product]:
    """Читает справочник товаров из Excel. Вызывается один раз при запуске."""
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook.active
        rows = sheet.iter_rows(values_only=True)
        first_row = next(rows, None)
        if first_row is None:
            return []
        name_col, price_col, weight_col, has_header = _detect_columns(first_row)
        data_rows = rows if has_header else [first_row, *rows]

        products: List[Product] = []
        seen = set()
        for row in data_rows:
            if row is None or len(row) <= max(name_col, price_col):
                continue
            raw_name = row[name_col]
            if raw_name is None or not str(raw_name).strip():
                continue
            name = " ".join(str(raw_name).split())
            price = parse_number(row[price_col])
            if price is None or price < 0:
                price = 0.0
            weight = 0.0
            if weight_col is not None and len(row) > weight_col:
                parsed_weight = parse_number(row[weight_col])
                if parsed_weight is not None and parsed_weight > 0:
                    weight = float(parsed_weight)
            key = name.lower()
            if key in seen:
                continue
            seen.add(key)
            products.append(Product(name=name, price=round(float(price), 2),
                                    weight=round(weight, 3)))
        return products
    finally:
        workbook.close()


def load_buyers(path: str) -> List[str]:
    """Читает справочник покупателей из Excel (первый подходящий столбец)."""
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook.active
        rows = sheet.iter_rows(values_only=True)
        first_row = next(rows, None)
        if first_row is None:
            return []

        keys = ("покупатель", "магазин", "контрагент", "покуп", "buyer", "name", "ип")
        name_col = None
        for index, value in enumerate(first_row or []):
            text = str(value).strip().lower() if value is not None else ""
            if text and any(key in text for key in keys):
                name_col = index
                break
        data_rows = rows if name_col is not None else [first_row, *rows]
        if name_col is None:
            name_col = 0

        buyers: List[str] = []
        seen = set()
        for row in data_rows:
            if row is None or len(row) <= name_col:
                continue
            raw_name = row[name_col]
            if raw_name is None or not str(raw_name).strip():
                continue
            name = " ".join(str(raw_name).split())
            key = name.lower()
            if key in seen:
                continue
            seen.add(key)
            buyers.append(name)
        return buyers
    finally:
        workbook.close()


# --------------------------------------------------------------------------
# НАСТРОЙКИ ПРОГРАММЫ (номер накладной, список магазинов)
# --------------------------------------------------------------------------

def load_settings() -> dict:
    try:
        with open(external_path(SETTINGS_FILE), "r", encoding="utf-8") as handle:
            data = json.load(handle)
        if not isinstance(data, dict):
            return {}
        return data
    except Exception:
        return {}


def save_settings(data: dict) -> None:
    try:
        with open(external_path(SETTINGS_FILE), "w", encoding="utf-8") as handle:
            json.dump(data, handle, ensure_ascii=False, indent=2)
    except Exception:
        pass  # нет прав на запись — работаем дальше, это не критично


# --------------------------------------------------------------------------
# ГЕНЕРАЦИЯ HTML-НАКЛАДНОЙ
# --------------------------------------------------------------------------

MONTHS_RU = ("января", "февраля", "марта", "апреля", "мая", "июня",
             "июля", "августа", "сентября", "октября", "ноября", "декабря")
WEEKDAYS_RU = ("понедельник", "вторник", "среда", "четверг",
               "пятница", "суббота", "воскресенье")

INVOICE_CSS = """
  /* Бланк печатается на А4 и занимает его ВЕРХНЮЮ половину —
     после печати лист разрезается по пунктирной линии. */
  @page { size: A4 portrait; margin: 8mm 10mm; }
  * { box-sizing: border-box; }
  body {
    font-family: "Times New Roman", Times, serif;
    font-size: 11pt;
    color: #000;
    background: #e9e9e9;
    margin: 0;
    padding: 18px;
  }
  .half {
    position: relative;
    width: 190mm;
    height: 138mm;
    margin: 0 auto;
    background: #fff;
    box-shadow: 0 2px 14px rgba(0,0,0,.25);
    padding: 3mm 4mm 2mm;
    overflow: hidden;
    page-break-after: always;
  }
  .content { height: 100%; }
  .cutline {
    position: absolute;
    left: -18px; right: -18px;
    bottom: -4mm;
    border-top: 1px dashed #999;
  }
  .cutline span {
    position: absolute;
    right: 0; top: 1mm;
    font-family: Arial, Helvetica, sans-serif;
    font-size: 7.5pt;
    color: #999;
  }
  .screenhint {
    width: 190mm;
    margin: 26px auto 0;
    text-align: center;
    font-family: Arial, Helvetica, sans-serif;
    font-size: 13px;
    color: #888;
  }
  .toolbar {
    width: 190mm;
    margin: 0 auto 14px auto;
    font-family: Arial, Helvetica, sans-serif;
  }
  .toolbar button {
    font-size: 17px;
    padding: 12px 26px;
    border: 0;
    border-radius: 8px;
    background: #1e8e3e;
    color: #fff;
    cursor: pointer;
  }
  .toolbar button:hover { background: #156b2e; }
  .toolbar .hint { font-size: 13px; color: #444; margin-left: 12px; }
  h1 {
    font-size: 15pt;
    text-align: center;
    margin: 0;
    text-transform: uppercase;
    letter-spacing: .4px;
  }
  .subtitle { text-align: center; font-size: 10.5pt; margin: 1mm 0 3mm; }
  .parties { width: 100%; border-collapse: collapse; margin-bottom: 3mm; }
  .parties td { padding: 1.2mm 0; vertical-align: top; font-size: 10.5pt; }
  .parties .key { width: 92px; white-space: nowrap; }
  .parties .value { border-bottom: 1px solid #000; font-weight: bold; padding-left: 5px; }
  table.goods { width: 100%; border-collapse: collapse; }
  table.goods th, table.goods td { border: 1px solid #000; padding: 1.3mm 2mm; font-size: 10pt; }
  table.goods th { background: #ececec; text-align: center; font-weight: bold; }
  table.goods td.num { text-align: center; width: 26px; }
  table.goods td.qty { text-align: center; width: 60px; white-space: nowrap; }
  table.goods td.weight { text-align: right; width: 64px; white-space: nowrap; }
  table.goods td.price, table.goods td.sum { text-align: right; width: 80px; white-space: nowrap; }
  table.goods tr.total td { border: none; padding: 2.5mm 2mm 0; font-size: 11pt; }
  table.goods tr.total td.label { text-align: right; font-weight: bold; }
  table.goods tr.total td.value { text-align: right; font-weight: bold; white-space: nowrap; }
  .summary { margin-top: 2.5mm; font-size: 10pt; line-height: 1.35; }
  .signatures { width: 100%; margin-top: 6mm; border-collapse: collapse; }
  .signatures td { font-size: 10pt; padding-top: 4mm; width: 50%; }
  /* много позиций — уплотняем, чтобы всё влезло в половину листа */
  .dense table.goods th, .dense table.goods td { padding: 0.8mm 1.6mm; font-size: 9pt; }
  .dense .parties td { padding: 0.8mm 0; font-size: 10pt; }
  .dense h1 { font-size: 14pt; }
  .dense .signatures { margin-top: 4mm; }
  .dense .signatures td { padding-top: 3mm; }
  @media print {
    body { background: #fff; padding: 0; }
    .half { box-shadow: none; width: auto; margin: 0; }
    .cutline { left: 0; right: 0; bottom: -3mm; }
    .no-print { display: none !important; }
  }
"""

# Страховка: если позиций очень много, бланк один раз при открытии
# уменьшается по высоте, чтобы точно уместиться в половину листа.
FIT_SCRIPT = """
<script>
window.addEventListener('load', function () {
  var box = document.querySelector('.half'), inner = document.querySelector('.content');
  if (!box || !inner) return;
  var k = box.clientHeight / inner.scrollHeight;
  if (k < 1) {
    inner.style.transformOrigin = 'top left';
    inner.style.transform = 'scale(' + k + ')';
    inner.style.width = (100 / k) + '%';
  }
});
</script>
"""


def build_invoice_html(number: int, date: datetime, buyer: str,
                       lines: List[dict], total: float,
                       total_weight: Optional[float] = None,
                       auto_print: bool = False) -> str:
    """
    Собирает HTML накладной.
    lines = [{'name','qty','price','sum','weight'}, ...] — weight: вес строки, кг.
    total_weight = общий вес заказа (None — колонку «Вес» не показываем).
    auto_print=True — окно печати откроется сразу с файлом.
    """
    date_short = date.strftime("%d.%m.%Y")
    date_long = f"«{date.day:02d}» {MONTHS_RU[date.month - 1]} {date.year} г."
    has_weight = total_weight is not None

    rows_html = []
    for index, line in enumerate(lines, start=1):
        weight_cell = ""
        if has_weight:
            weight_cell = (f'<td class="weight">{format_weight(line.get("weight"), suffix=True)}</td>')
        rows_html.append(
            "<tr>"
            f'<td class="num">{index}</td>'
            f'<td class="name">{escape(line["name"])}</td>'
            f'<td class="qty">{format_qty(line["qty"])}</td>'
            f"{weight_cell}"
            f'<td class="price">{format_money(line["price"], nbsp=True)}</td>'
            f'<td class="sum">{format_money(line["sum"], nbsp=True)}</td>'
            "</tr>"
        )
    rows = "\n        ".join(rows_html)

    weight_header = "<th>Вес, кг</th>" if has_weight else ""
    weight_total = ""
    if has_weight:
        weight_total = (
            "\n        <tr class=\"total\">"
            "\n          <td colspan=\"3\" class=\"label\">Общий вес:</td>"
            f"\n          <td class=\"value\">{format_weight(total_weight, suffix=True)}</td>"
            "\n          <td colspan=\"2\"></td>"
            "\n        </tr>"
        )
    total_cols = 5 if has_weight else 4
    density_class = " dense" if len(lines) > 11 else ""
    print_script = FIT_SCRIPT
    if auto_print:
        print_script += ("\n<script>window.onload = function () {"
                         " setTimeout(function () { window.print(); }, 400); };</script>")

    return f"""<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="utf-8">
<title>Накладная № {number} от {date_short}</title>
<style>{INVOICE_CSS}</style>
</head>
<body>
  <div class="toolbar no-print">
    <button onclick="window.print()">Распечатать накладную</button>
    <span class="hint">Печать: А4, поля «По умолчанию». Готовый лист разрезать по пунктирной линии.</span>
  </div>

  <div class="half{density_class}">
    <div class="content">
    <h1>Накладная № {number}</h1>
    <div class="subtitle">от {date_long}</div>

    <table class="parties">
      <tr>
        <td class="key">Поставщик:</td>
        <td class="value">{escape(SUPPLIER_NAME)}</td>
      </tr>
      <tr>
        <td class="key">Покупатель:</td>
        <td class="value">{escape(buyer)}</td>
      </tr>
    </table>

    <table class="goods">
      <thead>
        <tr>
          <th>№</th>
          <th>Товар</th>
          <th>Кол-во</th>
          {weight_header}
          <th>Цена, руб.</th>
          <th>Сумма, руб.</th>
        </tr>
      </thead>
      <tbody>
        {rows}
      </tbody>
      <tfoot>
        <tr class="total">
          <td colspan="{total_cols}" class="label">ИТОГО:</td>
          <td class="value">{format_money(total, nbsp=True)}</td>
        </tr>{weight_total}
      </tfoot>
    </table>

    <div class="summary">
      Всего наименований {len(lines)}, на сумму {format_money(total, nbsp=True)} руб.<br>
      <b>{escape(money_in_words(total))}</b>
    </div>

    <table class="signatures">
      <tr>
        <td>Отпустил ______________________ /______________/</td>
        <td>Получил ______________________ /______________/</td>
      </tr>
    </table>
    </div>
    <div class="cutline"><span>линия отреза</span></div>
  </div>
  <div class="screenhint no-print">Ниже — вторая половина листа: разрежьте по пунктирной линии.</div>
</body>
</html>{print_script}
"""


def safe_filename(text: str) -> str:
    """Убирает из названия магазина символы, запрещённые в именах файлов."""
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", text).strip(" .")
    cleaned = re.sub(r"\s+", "_", cleaned)
    return cleaned[:60] or "Покупатель"


def open_in_browser(file_path: str) -> bool:
    """Открывает файл в браузере по умолчанию (.html — по ассоциации)."""
    # на Windows самый надёжный способ — отдать файл системе
    if sys.platform.startswith("win"):
        try:
            os.startfile(file_path)  # type: ignore[attr-defined]
            return True
        except Exception:
            pass
    try:
        return bool(webbrowser.open(Path(file_path).resolve().as_uri()))
    except Exception:
        return False


# --------------------------------------------------------------------------
# ИСТОРИЯ НАКЛАДНЫХ (файлы лежат в папке «Накладные»)
# --------------------------------------------------------------------------

def history_folder() -> str:
    return os.path.join(app_folder(), INVOICES_DIR)


def save_invoice_record(html_path: str, record: dict) -> None:
    """Сохраняет данные накладной рядом с HTML-файлом — для истории по дням."""
    try:
        json_path = os.path.splitext(html_path)[0] + ".json"
        with open(json_path, "w", encoding="utf-8") as handle:
            json.dump(record, handle, ensure_ascii=False, indent=2)
    except Exception:
        pass  # история не должна мешать печати


def load_history() -> List[dict]:
    """Все накладные из папки, новые сверху. Битые файлы просто пропускаются."""
    folder = history_folder()
    records: List[dict] = []
    if not os.path.isdir(folder):
        return records
    for name in sorted(os.listdir(folder)):
        if not name.endswith(".json"):
            continue
        try:
            with open(os.path.join(folder, name), "r", encoding="utf-8") as handle:
                record = json.load(handle)
            if isinstance(record, dict) and record.get("number"):
                record["_json"] = name
                records.append(record)
        except Exception:
            continue
    records.sort(key=lambda r: (str(r.get("created", "")), int(r.get("number", 0) or 0)),
                 reverse=True)
    return records


def record_html_path(record: dict) -> str:
    """
    Путь к HTML накладной из истории.
    Если файл потерялся — восстанавливает его из сохранённых данных.
    """
    folder = history_folder()
    name = str(record.get("html") or f"Накладная_{record.get('number', 0)}.html")
    path = os.path.join(folder, name)
    if not os.path.exists(path):
        created = _record_date(record)
        html = build_invoice_html(int(record.get("number", 0) or 0), created,
                                  str(record.get("buyer", "")),
                                  record.get("lines", []) or [],
                                  float(record.get("total", 0) or 0),
                                  record.get("total_weight"))
        with open(path, "w", encoding="utf-8") as handle:
            handle.write(html)
    return path


def record_print_copy(record: dict) -> Optional[str]:
    """Копия накладной во временной папке: браузер сразу вызовет окно печати."""
    try:
        html = build_invoice_html(int(record.get("number", 0) or 0),
                                  _record_date(record),
                                  str(record.get("buyer", "")),
                                  record.get("lines", []) or [],
                                  float(record.get("total", 0) or 0),
                                  record.get("total_weight"),
                                  auto_print=True)
        path = os.path.join(tempfile.gettempdir(),
                            f"печать_накладная_{record.get('number', 0)}.html")
        with open(path, "w", encoding="utf-8") as handle:
            handle.write(html)
        return path
    except Exception:
        return None


def _record_date(record: dict) -> datetime:
    try:
        return datetime.fromisoformat(str(record.get("created", "")))
    except Exception:
        return datetime.now()


# --------------------------------------------------------------------------
# ДИАЛОГОВЫЕ ОКНА (крупные, понятные)
# --------------------------------------------------------------------------

class MessageDialog(ctk.CTkToplevel):
    """Простое модальное окно с крупным текстом: сообщение или вопрос Да/Нет."""

    ICONS = {"info": ("i", COLOR_BLUE), "warning": ("!", "#E8A020"),
             "error": ("!", COLOR_RED), "success": ("✓", COLOR_GREEN)}

    def __init__(self, master, title: str, message: str,
                 kind: str = "info", yes_no: bool = False):
        super().__init__(master, fg_color=COLOR_CARD)
        self.result = False

        self.title(title)
        self.resizable(False, False)
        self.transient(master)
        self.protocol("WM_DELETE_WINDOW", self._on_no)

        symbol, color = self.ICONS.get(kind, self.ICONS["info"])

        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=28, pady=(26, 10))

        ctk.CTkLabel(body, text=symbol, width=52, height=52, corner_radius=26,
                     fg_color=color, text_color="#FFFFFF",
                     font=font(24, True)).pack(side="left", padx=(0, 18), anchor="n")

        texts = ctk.CTkFrame(body, fg_color="transparent")
        texts.pack(side="left", fill="both", expand=True)
        ctk.CTkLabel(texts, text=title, font=font(19, True), text_color=COLOR_TEXT,
                     justify="left", anchor="w").pack(fill="x")
        ctk.CTkLabel(texts, text=message, font=font(16), text_color=COLOR_TEXT,
                     justify="left", anchor="w", wraplength=460).pack(fill="x", pady=(8, 0))

        buttons = ctk.CTkFrame(self, fg_color="transparent")
        buttons.pack(fill="x", padx=28, pady=(6, 22))

        if yes_no:
            ctk.CTkButton(buttons, text="Нет", width=140, height=46, font=font(17, True),
                          corner_radius=10, fg_color=COLOR_GREY, hover_color=COLOR_GREY_HOVER,
                          text_color=COLOR_TEXT, command=self._on_no).pack(side="right")
            ctk.CTkButton(buttons, text="Да", width=140, height=46, font=font(17, True),
                          corner_radius=10, fg_color=COLOR_RED, hover_color=COLOR_RED_HOVER,
                          command=self._on_yes).pack(side="right", padx=(0, 12))
        else:
            ctk.CTkButton(buttons, text="Понятно", width=180, height=46, font=font(17, True),
                          corner_radius=10, fg_color=COLOR_BLUE, hover_color=COLOR_BLUE_HOVER,
                          command=self._on_yes).pack(side="right")

        self.bind("<Return>", lambda _event: self._on_yes())
        self.bind("<Escape>", lambda _event: self._on_no())

        self.update_idletasks()
        self._center_on(master)
        self.after(50, self._make_modal)

    def _make_modal(self) -> None:
        try:
            self.grab_set()
            self.focus_force()
            self.lift()
        except Exception:
            pass

    def _center_on(self, master) -> None:
        try:
            width, height = self.winfo_width(), self.winfo_height()
            x = master.winfo_rootx() + (master.winfo_width() - width) // 2
            y = master.winfo_rooty() + (master.winfo_height() - height) // 3
            self.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        except Exception:
            pass

    def _on_yes(self) -> None:
        self.result = True
        self._close()

    def _on_no(self) -> None:
        self.result = False
        self._close()

    def _close(self) -> None:
        try:
            self.grab_release()
        except Exception:
            pass
        self.destroy()


def show_message(master, title: str, message: str, kind: str = "info") -> None:
    dialog = MessageDialog(master, title, message, kind=kind)
    master.wait_window(dialog)


def ask_yes_no(master, title: str, message: str) -> bool:
    dialog = MessageDialog(master, title, message, kind="warning", yes_no=True)
    master.wait_window(dialog)
    return bool(dialog.result)


class InputDialog(ctk.CTkToplevel):
    """Окно с полем ввода: крупное, с кнопками «Добавить» и «Отмена»."""

    def __init__(self, master, title: str, message: str, placeholder: str = ""):
        super().__init__(master, fg_color=COLOR_CARD)
        self.value: Optional[str] = None

        self.title(title)
        self.resizable(False, False)
        self.transient(master)
        self.protocol("WM_DELETE_WINDOW", self._on_cancel)

        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=28, pady=(26, 10))
        ctk.CTkLabel(body, text=title, font=font(19, True), text_color=COLOR_TEXT,
                     justify="left", anchor="w").pack(fill="x")
        ctk.CTkLabel(body, text=message, font=font(16), text_color=COLOR_TEXT,
                     justify="left", anchor="w", wraplength=460).pack(fill="x", pady=(8, 14))

        self.entry = ctk.CTkEntry(body, font=font(17), height=48, corner_radius=10,
                                  border_color=COLOR_BORDER, border_width=1,
                                  placeholder_text=placeholder)
        self.entry.pack(fill="x")

        buttons = ctk.CTkFrame(self, fg_color="transparent")
        buttons.pack(fill="x", padx=28, pady=(6, 22))
        ctk.CTkButton(buttons, text="Отмена", width=150, height=46, font=font(17, True),
                      corner_radius=10, fg_color=COLOR_GREY, hover_color=COLOR_GREY_HOVER,
                      text_color=COLOR_TEXT, command=self._on_cancel).pack(side="right")
        ctk.CTkButton(buttons, text="Добавить", width=170, height=46, font=font(17, True),
                      corner_radius=10, fg_color=COLOR_GREEN, hover_color=COLOR_GREEN_HOVER,
                      command=self._on_ok).pack(side="right", padx=(0, 12))

        self.bind("<Return>", lambda _event: self._on_ok())
        self.bind("<Escape>", lambda _event: self._on_cancel())

        self.update_idletasks()
        self._center_on(master)
        self.after(50, self._make_modal)

    def _make_modal(self) -> None:
        try:
            self.grab_set()
            self.lift()
            self.entry.focus_force()
        except Exception:
            pass

    def _center_on(self, master) -> None:
        try:
            width, height = self.winfo_width(), self.winfo_height()
            x = master.winfo_rootx() + (master.winfo_width() - width) // 2
            y = master.winfo_rooty() + (master.winfo_height() - height) // 3
            self.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        except Exception:
            pass

    def _on_ok(self) -> None:
        self.value = " ".join(self.entry.get().split()) or None
        self._close()

    def _on_cancel(self) -> None:
        self.value = None
        self._close()

    def _close(self) -> None:
        try:
            self.grab_release()
        except Exception:
            pass
        self.destroy()


def ask_text(master, title: str, message: str, placeholder: str = "") -> Optional[str]:
    """Спрашивает текст (например, название нового покупателя)."""
    dialog = InputDialog(master, title, message, placeholder=placeholder)
    master.wait_window(dialog)
    return dialog.value


# --------------------------------------------------------------------------
# СТРОКА ЗАКАЗА
# --------------------------------------------------------------------------

class OrderRow:
    """Одна строка заказа: товар + количество + цена + сумма + кнопка удаления."""

    def __init__(self, app: "App", parent) -> None:
        self.app = app
        self.price: Optional[float] = None
        self.total: float = 0.0
        self.line_weight: Optional[float] = None  # кол-во × вес упаковки, кг
        self._values_cache: List[str] = list(app.product_names)

        self.number_label = ctk.CTkLabel(parent, text="1", font=font(16, True),
                                         text_color=COLOR_MUTED, width=W_NUM)

        self.product_var = ctk.StringVar(master=app, value="")
        self.product_box = ctk.CTkComboBox(
            parent, values=self._values_cache, variable=self.product_var,
            font=font(16), dropdown_font=font(16), height=44, corner_radius=8,
            border_color=COLOR_BORDER, border_width=1,
            button_color=COLOR_BLUE, button_hover_color=COLOR_BLUE_HOVER,
            dropdown_hover_color="#D6E4FF", dropdown_text_color=COLOR_TEXT,
        )

        self.qty_var = ctk.StringVar(master=app, value="1")
        self.qty_entry = ctk.CTkEntry(
            parent, textvariable=self.qty_var, font=font(16), justify="center",
            height=44, width=W_QTY, corner_radius=8,
            border_color=COLOR_BORDER, border_width=1,
        )

        self.weight_label = ctk.CTkLabel(parent, text="—", font=font(16),
                                         text_color=COLOR_MUTED, width=W_WEIGHT, anchor="e")

        self.price_label = ctk.CTkLabel(parent, text="—", font=font(16),
                                        text_color=COLOR_MUTED, width=W_PRICE, anchor="e")
        self.sum_label = ctk.CTkLabel(parent, text="—", font=font(16, True),
                                      text_color=COLOR_TEXT, width=W_SUM, anchor="e")

        self.delete_button = ctk.CTkButton(
            parent, text="✕", width=W_DEL, height=44, font=font(17, True),
            corner_radius=8, fg_color=COLOR_GREY, hover_color=COLOR_RED,
            text_color=COLOR_MUTED, command=self.remove,
        )

        self.product_var.trace_add("write", self._on_product_changed)
        self.qty_var.trace_add("write", self._on_qty_changed)
        self.qty_entry.bind("<Return>", self._on_enter)
        self.product_box.bind("<Return>", self._on_enter)

    # --- размещение -------------------------------------------------------

    def place_at(self, index: int) -> None:
        """Ставит строку в таблицу (строка 0 занята шапкой)."""
        row = index + 1
        self.number_label.grid(row=row, column=0, padx=(10, 4), pady=5)
        self.product_box.grid(row=row, column=1, padx=4, pady=5, sticky="ew")
        self.qty_entry.grid(row=row, column=2, padx=4, pady=5)
        self.weight_label.grid(row=row, column=3, padx=4, pady=5, sticky="e")
        self.price_label.grid(row=row, column=4, padx=4, pady=5, sticky="e")
        self.sum_label.grid(row=row, column=5, padx=4, pady=5, sticky="e")
        self.delete_button.grid(row=row, column=6, padx=(4, 12), pady=5)
        self.number_label.configure(text=str(index + 1))

    def destroy(self) -> None:
        for widget in (self.number_label, self.product_box, self.qty_entry,
                       self.weight_label, self.price_label, self.sum_label,
                       self.delete_button):
            widget.destroy()

    def remove(self) -> None:
        self.app.remove_row(self)

    def focus_product(self) -> None:
        try:
            self.product_box.focus_set()
        except Exception:
            pass

    # --- реакция на ввод --------------------------------------------------

    def _on_enter(self, _event=None):
        self.app.add_row(focus=True)
        return "break"

    def _on_product_changed(self, *_args) -> None:
        self._filter_dropdown()
        self.recalculate()
        self.app.update_total()

    def _on_qty_changed(self, *_args) -> None:
        self.recalculate()
        self.app.update_total()

    def _filter_dropdown(self) -> None:
        """Пока мама печатает — в списке остаются только подходящие товары."""
        text = self.product_var.get().strip().lower()
        if not text or text in self.app.products_by_name:
            matches = list(self.app.product_names)
        else:
            matches = [name for name in self.app.product_names if text in name.lower()]
            if not matches:
                matches = list(self.app.product_names)
        if matches != self._values_cache:
            self._values_cache = matches
            try:
                self.product_box.configure(values=matches)
            except Exception:
                pass

    # --- данные строки ----------------------------------------------------

    def resolve_product(self) -> Optional[Product]:
        """Находит товар по тексту в поле (точное совпадение или единственное похожее)."""
        text = " ".join(self.product_var.get().split())
        if not text:
            return None
        exact = self.app.products_by_name.get(text.lower())
        if exact is not None:
            return exact
        matches = [p for p in self.app.products if text.lower() in p.name.lower()]
        return matches[0] if len(matches) == 1 else None

    def get_quantity(self) -> Optional[float]:
        value = parse_number(self.qty_var.get())
        if value is None or value <= 0:
            return None
        return round(value, 3)

    def is_empty(self) -> bool:
        return not self.product_var.get().strip()

    def recalculate(self) -> None:
        product = self.resolve_product()
        quantity = self.get_quantity()

        if product is None:
            self.price = None
            self.line_weight = None
            self.price_label.configure(text="—", text_color=COLOR_MUTED)
            self.weight_label.configure(text="—", text_color=COLOR_MUTED)
        else:
            self.price = product.price
            self.price_label.configure(text=format_money(product.price),
                                       text_color=COLOR_TEXT)
            if product.weight > 0:
                self.weight_label.configure(text=format_weight(product.weight, suffix=True),
                                            text_color=COLOR_TEXT)
            else:
                self.weight_label.configure(text="—", text_color=COLOR_MUTED)

        if product is None or quantity is None:
            self.total = 0.0
            self.line_weight = None
            self.sum_label.configure(text="—", text_color=COLOR_MUTED)
        else:
            self.total = round(product.price * quantity, 2)
            self.line_weight = (round(product.weight * quantity, 3)
                                if product.weight > 0 else None)
            self.sum_label.configure(text=format_money(self.total), text_color=COLOR_TEXT)


# --------------------------------------------------------------------------
# ИСТОРИЯ (окно со списком накладных по дням)
# --------------------------------------------------------------------------

class HistoryWindow(ctk.CTkToplevel):
    """Все накладные по дням: найти старую заявку и распечатать её."""

    def __init__(self, master) -> None:
        super().__init__(master, fg_color=COLOR_BG)
        self._items: List[object] = []  # виджеты текущего списка (для очистки)

        self.title("История накладных")
        self.geometry("1000x640")
        self.minsize(760, 480)
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        top = ctk.CTkFrame(self, fg_color="transparent")
        top.grid(row=0, column=0, sticky="ew", padx=18, pady=(16, 8))
        top.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(top, text="История накладных", font=font(24, True),
                     text_color=COLOR_TEXT).grid(row=0, column=0, sticky="w")

        self.search_var = ctk.StringVar(master=self, value="")
        self.search_var.trace_add("write", lambda *_args: self.rebuild())
        ctk.CTkEntry(top, textvariable=self.search_var, font=font(16), height=44,
                     corner_radius=10, border_color=COLOR_BORDER, border_width=1,
                     placeholder_text="Поиск по магазину или номеру"
                     ).grid(row=0, column=1, sticky="ew", padx=18)

        ctk.CTkButton(top, text="Обновить", width=150, height=44, font=font(15, True),
                      corner_radius=10, fg_color=COLOR_GREY,
                      hover_color=COLOR_GREY_HOVER, text_color=COLOR_TEXT,
                      command=self.rebuild).grid(row=0, column=2)

        self.list_frame = ctk.CTkScrollableFrame(self, fg_color="transparent",
                                                 corner_radius=12)
        self.list_frame.grid(row=1, column=0, sticky="nsew", padx=18, pady=(4, 18))
        self.list_frame.grid_columnconfigure(0, weight=1)

        self.rebuild()

    # --- список ------------------------------------------------------------

    def rebuild(self) -> None:
        for widget in self._items:
            widget.destroy()
        self._items.clear()

        query = self.search_var.get().strip().lower()
        records = [r for r in load_history() if self._matches(r, query)]

        if not records:
            self._add(ctk.CTkLabel(
                self.list_frame,
                text=("Пока ни одной накладной." if not query
                      else "Ничего не нашлось. Проверьте написание."),
                font=font(17), text_color=COLOR_MUTED, anchor="w",
                height=60)).grid(row=0, column=0, sticky="w", padx=10, pady=20)

        current_day = None
        day_row = 0
        for record in records:
            day_key = str(record.get("created", ""))[:10]
            if day_key != current_day:
                current_day = day_key
                self._add_day_header(record, day_row)
                day_row += 1
            self._add_record_row(record, day_row)
            day_row += 1

    @staticmethod
    def _matches(record: dict, query: str) -> bool:
        if not query:
            return True
        buyer = str(record.get("buyer", "")).lower()
        return query in buyer or query in str(record.get("number", ""))

    def _add(self, widget):
        self._items.append(widget)
        return widget

    def _add_day_header(self, record: dict, row: int) -> None:
        date = _record_date(record)
        title = (f"{date.day} {MONTHS_RU[date.month - 1]} {date.year}, "
                 f"{WEEKDAYS_RU[date.weekday()]}")
        self._add(ctk.CTkLabel(self.list_frame, text=title, font=font(18, True),
                               text_color=COLOR_BLUE, anchor="w",
                               fg_color=COLOR_HEADER, corner_radius=8,
                               height=44)).grid(row=row, column=0, sticky="ew",
                                                padx=6, pady=(14, 6))

    def _add_record_row(self, record: dict, row: int) -> None:
        date = _record_date(record)
        number = int(record.get("number", 0) or 0)
        buyer = str(record.get("buyer", ""))
        total = float(record.get("total", 0) or 0)
        weight = record.get("total_weight")
        weight_text = f"  ·  вес {format_weight(weight, suffix=True)}" if weight else ""

        frame = ctk.CTkFrame(self.list_frame, fg_color=COLOR_CARD, corner_radius=10)
        self._add(frame).grid(row=row, column=0, sticky="ew", padx=6, pady=3)
        frame.grid_columnconfigure(0, weight=1)

        info = ctk.CTkFrame(frame, fg_color="transparent")
        info.grid(row=0, column=0, sticky="ew", padx=16, pady=10)
        self._add(ctk.CTkLabel(info, text=f"№ {number} — {buyer}", font=font(16, True),
                               text_color=COLOR_TEXT, anchor="w")).pack(anchor="w")
        self._add(ctk.CTkLabel(
            info,
            text=f"{date.strftime('%H:%M')}  ·  {format_money(total)} руб.{weight_text}",
            font=font(14), text_color=COLOR_MUTED, anchor="w")).pack(anchor="w", pady=(2, 0))

        self._add(ctk.CTkButton(
            frame, text="Открыть", width=130, height=44, font=font(15, True),
            corner_radius=10, fg_color=COLOR_GREY, hover_color=COLOR_GREY_HOVER,
            text_color=COLOR_TEXT,
            command=lambda r=record: self._open(r, auto_print=False)
        )).grid(row=0, column=1, padx=(4, 8), pady=10)

        self._add(ctk.CTkButton(
            frame, text="Печать", width=130, height=44, font=font(15, True),
            corner_radius=10, fg_color=COLOR_GREEN, hover_color=COLOR_GREEN_HOVER,
            command=lambda r=record: self._open(r, auto_print=True)
        )).grid(row=0, column=2, padx=(0, 12), pady=10)

    # --- действия ----------------------------------------------------------

    def _open(self, record: dict, auto_print: bool = False) -> None:
        try:
            if auto_print:
                path = record_print_copy(record)
            else:
                path = record_html_path(record)
            if path and open_in_browser(path):
                return
            raise RuntimeError("браузер не открылся")
        except Exception as error:
            show_message(self, "Не удалось открыть накладную",
                         f"Накладная № {record.get('number')}\n\n{error}", kind="error")


# --------------------------------------------------------------------------
# ГЛАВНОЕ ОКНО
# --------------------------------------------------------------------------

class App(ctk.CTk):
    def __init__(self) -> None:
        super().__init__(fg_color=COLOR_BG)

        self.settings = load_settings()
        ctk.set_appearance_mode(self.settings.get("theme", "light"))
        self.products: List[Product] = []
        self.products_by_name: Dict[str, Product] = {}
        self.product_names: List[str] = []
        self.file_buyers: List[str] = []
        self.rows: List[OrderRow] = []
        self.startup_message: Optional[Tuple[str, str, str]] = None

        self._load_catalog(initial=True)
        self._load_buyers(initial=True)

        self.title(APP_TITLE)
        self.geometry(self._centered_geometry(1180, 780))
        self.minsize(980, 640)
        self.report_callback_exception = self._on_unhandled_error
        self._set_window_icon()

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        self._build_header()
        self._build_buyer_card()
        self._build_table_card()
        self._build_footer()

        self.add_row()
        self.update_total()
        self.after(120, self._show_startup_message)

    # --- служебное --------------------------------------------------------

    def _set_window_icon(self) -> None:
        """Иконка окна, если рядом (или внутри .exe) лежит icon.ico."""
        for path in (resource_path("icon.ico"), external_path("icon.ico")):
            if os.path.exists(path):
                try:
                    self.iconbitmap(path)
                    return
                except Exception:
                    pass

    def _centered_geometry(self, width: int, height: int) -> str:
        try:
            screen_w = self.winfo_screenwidth()
            screen_h = self.winfo_screenheight()
            width = min(width, screen_w - 80)
            height = min(height, screen_h - 100)
            x = max((screen_w - width) // 2, 0)
            y = max((screen_h - height) // 3, 0)
            return f"{width}x{height}+{x}+{y}"
        except Exception:
            return f"{width}x{height}"

    def _on_unhandled_error(self, exc_type, exc_value, _traceback) -> None:
        """Любая неожиданная ошибка показывается окном, а не роняет программу."""
        show_message(self, "Ошибка",
                     "Произошла непредвиденная ошибка, но программа продолжает работать.\n\n"
                     f"{exc_type.__name__}: {exc_value}", kind="error")

    def _show_startup_message(self) -> None:
        if self.startup_message:
            title, text, kind = self.startup_message
            self.startup_message = None
            show_message(self, title, text, kind=kind)

    # --- справочник -------------------------------------------------------

    def _load_catalog(self, initial: bool = False) -> None:
        """Читает products.xlsx. Вызывается при запуске и по кнопке «Обновить»."""
        path = external_path(PRODUCTS_FILE)
        try:
            if not os.path.exists(path):
                create_products_template(path)
                self.startup_message = (
                    "Создан файл с товарами",
                    f"Рядом с программой не было файла {PRODUCTS_FILE}, поэтому он создан "
                    "с примерами товаров.\n\nОткройте его в Excel, впишите свои товары и цены, "
                    "сохраните — и нажмите кнопку «Обновить товары».",
                    "info",
                )
            self.products = load_products(path)
        except Exception as error:
            self.products = []
            self.startup_message = (
                "Не удалось прочитать справочник",
                f"Файл {PRODUCTS_FILE} не открылся.\n\n{error}\n\n"
                "Проверьте, что файл не открыт в Excel и лежит рядом с программой.",
                "error",
            )

        if not self.products and self.startup_message is None:
            self.startup_message = (
                "Список товаров пуст",
                f"В файле {PRODUCTS_FILE} не найдено ни одного товара.\n\n"
                "Нужны два столбца: «Товар» и «Цена».",
                "warning",
            )

        self.products_by_name = {p.name.lower(): p for p in self.products}
        self.product_names = [p.name for p in self.products]

        if not initial:
            for row in self.rows:
                row._values_cache = list(self.product_names)
                try:
                    row.product_box.configure(values=self.product_names)
                except Exception:
                    pass
                row.recalculate()
            self.update_total()
            self.status_label.configure(text=self._status_text())
            if self.startup_message:
                self._show_startup_message()
            else:
                show_message(self, "Готово",
                             f"Справочник обновлён: загружено товаров — {len(self.products)}.",
                             kind="success")

    def _status_text(self) -> str:
        return (f"Товаров в справочнике: {len(self.products)}   •   "
                f"Файл: {external_path(PRODUCTS_FILE)}")

    def _load_buyers(self, initial: bool = False) -> None:
        """Читает buyers.xlsx (при запуске или по кнопке «Обновить товары»)."""
        path = external_path(BUYERS_FILE)
        try:
            if not os.path.exists(path):
                create_buyers_template(path)
                if self.startup_message is None:
                    self.startup_message = (
                        "Создан файл с покупателями",
                        f"Рядом с программой не было файла {BUYERS_FILE}, поэтому он создан "
                        "с примерами.\n\nОткройте его в Excel и впишите своих покупателей "
                        "(ИП, магазины). Новых можно также добавлять кнопкой "
                        "«Новый покупатель».", "info",
                    )
            self.file_buyers = load_buyers(path)
        except Exception as error:
            self.file_buyers = []
            if self.startup_message is None:
                self.startup_message = (
                    "Не удалось прочитать покупателей",
                    f"Файл {BUYERS_FILE} не открылся.\n\n{error}\n\n"
                    "Проверьте, что файл не открыт в Excel.", "error",
                )

        if not initial:
            self._refresh_buyer_values()

    def _buyer_values(self) -> List[str]:
        """Все покупатели: файл + добавленные в программе + последние использованные."""
        merged: List[str] = []
        seen = set()
        sources = (
            self.file_buyers,
            [str(b) for b in self.settings.get("added_buyers", [])],
            [str(b) for b in self.settings.get("buyers", [])],
        )
        for source in sources:
            for name in source:
                name = " ".join(str(name).split())
                key = name.lower()
                if name and key not in seen:
                    seen.add(key)
                    merged.append(name)
        return merged

    def _refresh_buyer_values(self) -> None:
        try:
            self.buyer_box.configure(values=self._buyer_values())
        except Exception:
            pass

    def add_buyer(self) -> None:
        """Добавляет нового покупателя в список автодополнения."""
        name = ask_text(self, "Новый покупатель",
                        "Впишите название магазина или ИП — оно появится в списке "
                        "и будет подсказываться при вводе.",
                        placeholder="ИП Иванов И. И.")
        if not name:
            return
        added = [str(b) for b in self.settings.get("added_buyers", []) if str(b).strip()]
        if name.lower() not in {b.lower() for b in added}:
            added.append(name)
        self.settings["added_buyers"] = added
        save_settings(self.settings)
        self._refresh_buyer_values()
        self.buyer_var.set(name)
        show_message(self, "Готово", f"Покупатель «{name}» добавлен в список.",
                     kind="success")

    def refresh_files(self) -> None:
        """Кнопка «Обновить товары»: перечитывает оба файла Excel."""
        self._load_catalog(initial=False)
        self._load_buyers(initial=True)
        self._refresh_buyer_values()

    def open_history(self) -> None:
        HistoryWindow(self)

    def toggle_theme(self) -> None:
        """Светлая ⇄ тёмная тема. Выбор запоминается."""
        dark = str(self.settings.get("theme", "light")).lower() == "dark"
        mode = "light" if dark else "dark"
        self.settings["theme"] = mode
        save_settings(self.settings)
        ctk.set_appearance_mode(mode)
        self._sync_theme_button()

    def _sync_theme_button(self) -> None:
        dark = str(self.settings.get("theme", "light")).lower() == "dark"
        try:
            self.theme_button.configure(text="Светлая тема" if dark else "Тёмная тема")
        except Exception:
            pass

    # --- интерфейс --------------------------------------------------------

    def _build_header(self) -> None:
        header = ctk.CTkFrame(self, fg_color=COLOR_CARD, corner_radius=18,
                              border_width=1, border_color=COLOR_HIGHLIGHT)
        header.grid(row=0, column=0, sticky="ew", padx=18, pady=(16, 10))
        header.grid_columnconfigure(0, weight=1)

        titles = ctk.CTkFrame(header, fg_color="transparent")
        titles.grid(row=0, column=0, sticky="w", padx=22, pady=16)
        ctk.CTkLabel(titles, text=APP_TITLE, font=font(26, True),
                     text_color=COLOR_TEXT, anchor="w").pack(anchor="w")
        today = datetime.now()
        ctk.CTkLabel(titles,
                     text=f"Сегодня {today.day} {MONTHS_RU[today.month - 1]} {today.year} г.",
                     font=font(15), text_color=COLOR_MUTED, anchor="w").pack(anchor="w", pady=(2, 0))

        self.theme_button = ctk.CTkButton(header, text="Тёмная тема", width=165, height=44,
                                          font=font(15, True), corner_radius=12,
                                          fg_color=COLOR_GREY, hover_color=COLOR_GREY_HOVER,
                                          text_color=COLOR_TEXT,
                                          command=self.toggle_theme)
        self.theme_button.grid(row=0, column=3, padx=(0, 22), pady=16)

        ctk.CTkButton(header, text="История", width=140, height=44,
                      font=font(15, True), corner_radius=12,
                      fg_color=COLOR_BLUE, hover_color=COLOR_BLUE_HOVER,
                      command=self.open_history
                      ).grid(row=0, column=1, padx=(10, 6), pady=16)

        ctk.CTkButton(header, text="Обновить товары", width=185, height=44,
                      font=font(15, True), corner_radius=12,
                      fg_color=COLOR_GREY, hover_color=COLOR_GREY_HOVER,
                      text_color=COLOR_TEXT,
                      command=self.refresh_files
                      ).grid(row=0, column=2, padx=(0, 6), pady=16)

        self._sync_theme_button()

    def _build_buyer_card(self) -> None:
        card = ctk.CTkFrame(self, fg_color=COLOR_CARD, corner_radius=18,
                            border_width=1, border_color=COLOR_HIGHLIGHT)
        card.grid(row=1, column=0, sticky="ew", padx=18, pady=(0, 10))
        card.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(card, text="Магазин (покупатель):", font=font(18, True),
                     text_color=COLOR_TEXT).grid(row=0, column=0, padx=(22, 14),
                                                 pady=18, sticky="w")

        self.buyer_var = ctk.StringVar(master=self, value="")
        self.buyer_box = ctk.CTkComboBox(
            card, values=self._buyer_values() or [""], variable=self.buyer_var,
            font=font(17), dropdown_font=font(16), height=48, corner_radius=10,
            border_color=COLOR_BORDER, border_width=1,
            button_color=COLOR_BLUE, button_hover_color=COLOR_BLUE_HOVER,
            dropdown_hover_color="#D6E4FF", dropdown_text_color=COLOR_TEXT,
        )
        self.buyer_box.grid(row=0, column=1, padx=(0, 12), pady=18, sticky="ew")
        self.buyer_var.set("")

        ctk.CTkButton(card, text="+  Новый покупатель", height=48, font=font(15, True),
                      corner_radius=10, fg_color=COLOR_GREY, hover_color=COLOR_GREY_HOVER,
                      text_color=COLOR_TEXT, command=self.add_buyer
                      ).grid(row=0, column=2, padx=(0, 22), pady=18)

    def _build_table_card(self) -> None:
        card = ctk.CTkFrame(self, fg_color=COLOR_CARD, corner_radius=18,
                            border_width=1, border_color=COLOR_HIGHLIGHT)
        card.grid(row=2, column=0, sticky="nsew", padx=18, pady=(0, 10))
        card.grid_columnconfigure(0, weight=1)
        card.grid_rowconfigure(0, weight=1)

        self.rows_frame = ctk.CTkScrollableFrame(card, fg_color="transparent",
                                                 corner_radius=0)
        self.rows_frame.grid(row=0, column=0, columnspan=2, sticky="nsew",
                             padx=10, pady=(10, 0))
        self.rows_frame.grid_columnconfigure(1, weight=1, minsize=280)

        headers = (("№", 0, "center"), ("  Товар", 1, "w"), ("Кол-во", 2, "center"),
                   ("Вес 1 шт", 3, "e"), ("Цена", 4, "e"), ("Сумма", 5, "e"),
                   ("", 6, "center"))
        for text, column, anchor in headers:
            ctk.CTkLabel(self.rows_frame, text=text, font=font(15, True),
                         text_color=COLOR_MUTED, fg_color=COLOR_HEADER,
                         corner_radius=0, height=38, anchor=anchor, padx=6).grid(
                row=0, column=column, sticky="nsew", pady=(0, 6))

        ctk.CTkButton(card, text="+  Добавить товар", height=52, font=font(18, True),
                      corner_radius=10, fg_color=COLOR_BLUE, hover_color=COLOR_BLUE_HOVER,
                      command=lambda: self.add_row(focus=True)
                      ).grid(row=1, column=0, sticky="w", padx=20, pady=16)

        self.status_label = ctk.CTkLabel(card, text=self._status_text(), font=font(12),
                                         text_color=COLOR_MUTED, anchor="e")
        self.status_label.grid(row=1, column=1, sticky="e", padx=(10, 20))

    def _build_footer(self) -> None:
        footer = ctk.CTkFrame(self, fg_color=COLOR_CARD, corner_radius=18,
                              border_width=1, border_color=COLOR_HIGHLIGHT)
        footer.grid(row=3, column=0, sticky="ew", padx=18, pady=(0, 16))
        footer.grid_columnconfigure(2, weight=1)

        self.total_label = ctk.CTkLabel(footer, text="ИТОГО: 0,00 руб.", font=font(28, True),
                                        text_color=COLOR_TEXT)
        self.total_label.grid(row=0, column=0, padx=(22, 18), pady=18, sticky="w")

        self.weight_label = ctk.CTkLabel(footer, text="Вес: —", font=font(20, True),
                                         text_color=COLOR_MUTED)
        self.weight_label.grid(row=0, column=1, pady=18, sticky="w")

        ctk.CTkButton(footer, text="Очистить", width=150, height=58, font=font(16, True),
                      corner_radius=12, fg_color=COLOR_GREY, hover_color=COLOR_GREY_HOVER,
                      text_color=COLOR_TEXT, command=self.clear_order
                      ).grid(row=0, column=3, padx=(0, 12), pady=18)

        ctk.CTkButton(footer, text="СФОРМИРОВАТЬ НАКЛАДНУЮ", width=380, height=58,
                      font=font(19, True), corner_radius=12,
                      fg_color=COLOR_GREEN, hover_color=COLOR_GREEN_HOVER,
                      command=self.create_invoice
                      ).grid(row=0, column=4, padx=(0, 22), pady=18)

    # --- работа со строками ----------------------------------------------

    def add_row(self, focus: bool = False) -> OrderRow:
        # не плодим пустые строки: если последняя ещё не заполнена — переходим в неё
        if focus and self.rows and self.rows[-1].is_empty():
            self.rows[-1].focus_product()
            self.after(80, self._scroll_to_bottom)
            return self.rows[-1]

        row = OrderRow(self, self.rows_frame)
        self.rows.append(row)
        row.place_at(len(self.rows) - 1)
        if focus:
            row.focus_product()
            self.after(80, self._scroll_to_bottom)
        return row

    def _scroll_to_bottom(self) -> None:
        """Прокручивает список заказа вниз, чтобы новая строка была видна."""
        try:
            self.rows_frame.update_idletasks()
            self.rows_frame._parent_canvas.yview_moveto(1.0)
        except Exception:
            pass

    def remove_row(self, row: OrderRow) -> None:
        if row not in self.rows:
            return
        self.rows.remove(row)
        row.destroy()
        for index, item in enumerate(self.rows):
            item.place_at(index)
        if not self.rows:
            self.add_row()
        self.update_total()

    def clear_order(self) -> None:
        has_data = bool(self.buyer_var.get().strip()) or any(not r.is_empty() for r in self.rows)
        if has_data and not ask_yes_no(self, "Очистить заказ?",
                                       "Все введённые строки будут удалены. Продолжить?"):
            return
        for row in list(self.rows):
            row.destroy()
        self.rows.clear()
        self.buyer_var.set("")
        self.add_row()
        self.update_total()

    def update_total(self) -> None:
        total = round(sum(row.total for row in self.rows), 2)
        self.total_label.configure(text=f"ИТОГО: {format_money(total)} руб.")
        weights = [row.line_weight for row in self.rows if row.line_weight is not None]
        if weights:
            self.weight_label.configure(text=f"Вес: {format_weight(round(sum(weights), 3), True)}",
                                        text_color=COLOR_TEXT)
        else:
            self.weight_label.configure(text="Вес: —", text_color=COLOR_MUTED)

    # --- формирование накладной ------------------------------------------

    def _collect_order(self) -> Optional[Tuple[str, List[dict], float, Optional[float]]]:
        """Проверяет данные. Если что-то не так — показывает понятное окно."""
        buyer = " ".join(self.buyer_var.get().split())
        if not buyer:
            show_message(self, "Не указан магазин",
                         "Впишите название магазина, для которого делаем накладную.",
                         kind="warning")
            try:
                self.buyer_box.focus_set()
            except Exception:
                pass
            return None

        if not any(not row.is_empty() for row in self.rows):
            show_message(self, "Заказ пустой",
                         "Добавьте хотя бы один товар: выберите его в списке "
                         "и укажите количество.", kind="warning")
            return None

        lines: List[dict] = []
        for index, row in enumerate(self.rows, start=1):
            if row.is_empty():
                continue
            product = row.resolve_product()
            if product is None:
                show_message(self, f"Строка {index}: товар не найден",
                             "Выберите товар из выпадающего списка — программа знает "
                             "только товары из файла products.xlsx.", kind="warning")
                row.focus_product()
                return None
            quantity = row.get_quantity()
            if quantity is None:
                show_message(self, f"Строка {index}: введите корректное количество",
                             "Количество должно быть числом больше нуля.\n"
                             "Например: 10 или 1,5 (дробная часть — через запятую).",
                             kind="warning")
                try:
                    row.qty_entry.focus_set()
                except Exception:
                    pass
                return None
            lines.append({"name": product.name, "qty": quantity,
                          "price": product.price,
                          "sum": round(product.price * quantity, 2),
                          "weight": (round(product.weight * quantity, 3)
                                     if product.weight > 0 else None)})

        if not lines:
            show_message(self, "Заказ пустой",
                         "Ни одного товара не выбрано.", kind="warning")
            return None

        total = round(sum(line["sum"] for line in lines), 2)
        weights = [line["weight"] for line in lines if line["weight"] is not None]
        total_weight = round(sum(weights), 3) if weights else None
        return buyer, lines, total, total_weight

    def create_invoice(self) -> None:
        order = self._collect_order()
        if order is None:
            return
        buyer, lines, total, total_weight = order

        try:
            number = int(self.settings.get("last_number", 0) or 0) + 1
        except (TypeError, ValueError):
            number = 1
        now = datetime.now()
        html = build_invoice_html(number, now, buyer, lines, total, total_weight)

        folder = history_folder()
        file_name = f"Накладная_{number}_{now.strftime('%Y-%m-%d')}_{safe_filename(buyer)}.html"
        file_path = os.path.join(folder, file_name)
        try:
            os.makedirs(folder, exist_ok=True)
            with open(file_path, "w", encoding="utf-8") as handle:
                handle.write(html)
        except Exception as error:
            show_message(self, "Не удалось сохранить накладную",
                         f"Папка: {folder}\n\n{error}\n\n"
                         "Проверьте, что программа лежит не в защищённой папке "
                         "(например, перенесите её на Рабочий стол).", kind="error")
            return

        # номер израсходован — сохраняем накладную в историю и запоминаем магазин
        self.settings["last_number"] = number
        buyers = [str(b) for b in self.settings.get("buyers", []) if str(b).strip()]
        buyers = [buyer] + [b for b in buyers if b.lower() != buyer.lower()]
        self.settings["buyers"] = buyers[:20]
        save_settings(self.settings)
        save_invoice_record(file_path, {
            "number": number,
            "created": now.isoformat(timespec="seconds"),
            "buyer": buyer,
            "lines": lines,
            "total": total,
            "total_weight": total_weight,
            "html": file_name,
        })
        self._refresh_buyer_values()

        if not open_in_browser(file_path):
            show_message(self, "Накладная сохранена",
                         f"Не получилось открыть браузер автоматически.\n\n"
                         f"Файл лежит здесь:\n{file_path}\n\n"
                         "Накладную можно также найти в разделе «История».",
                         kind="warning")


# --------------------------------------------------------------------------
# ЗАПУСК
# --------------------------------------------------------------------------

def main() -> None:
    ctk.set_appearance_mode("light")
    ctk.set_default_color_theme("blue")
    try:
        app = App()
    except Exception as error:  # окно не создалось — показываем простое сообщение
        try:
            import tkinter.messagebox as messagebox
            messagebox.showerror(APP_TITLE, f"Программа не смогла запуститься:\n\n{error}")
        except Exception:
            print(f"Программа не смогла запуститься: {error}", file=sys.stderr)
        return
    app.mainloop()


if __name__ == "__main__":
    main()

# -*- coding: utf-8 -*-
"""
Накладные «Вкусняшка» — простая программа для приёма заказов по телефону.

Что делает:
  1. При запуске ОДИН РАЗ читает справочник товаров products.xlsx в память.
  2. Оператор вводит название магазина и добавляет строки заказа
     (товар выбирается из списка, цена подставляется автоматически).
  3. По кнопке «Сформировать накладную» создаётся HTML-файл и сразу
     открывается в браузере — остаётся нажать Ctrl+P и распечатать.

Сборка в .exe (Windows):
    pyinstaller --onefile --noconsole --name "Накладные" app.py
Файл products.xlsx должен лежать РЯДОМ с .exe (внутрь он не упаковывается).
"""

from __future__ import annotations

import json
import os
import re
import sys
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
SETTINGS_FILE = "settings.json"        # номер накладной + список магазинов
INVOICES_DIR = "Накладные"             # куда складывать готовые накладные

# --------------------------------------------------------------------------
# ОФОРМЛЕНИЕ (светлая тема, крупные шрифты)
# --------------------------------------------------------------------------

if sys.platform.startswith("win"):
    FAMILY = "Segoe UI"
elif sys.platform == "darwin":
    FAMILY = "Helvetica Neue"
else:
    FAMILY = "DejaVu Sans"

COLOR_BG = "#EEF2F7"          # фон окна
COLOR_CARD = "#FFFFFF"        # карточки
COLOR_HEADER = "#E3EAF3"      # шапка таблицы
COLOR_TEXT = "#15202B"
COLOR_MUTED = "#5B6B7C"
COLOR_BLUE = "#1F6FEB"
COLOR_BLUE_HOVER = "#1559C0"
COLOR_GREEN = "#1E8E3E"
COLOR_GREEN_HOVER = "#156B2E"
COLOR_RED = "#D23B3B"
COLOR_RED_HOVER = "#AE2C2C"
COLOR_GREY = "#DCE3EC"
COLOR_GREY_HOVER = "#C7D1DD"
COLOR_BORDER = "#C9D4E0"

# ширина колонок таблицы заказа (в пикселях)
W_NUM, W_QTY, W_PRICE, W_SUM, W_DEL = 46, 110, 120, 150, 48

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


SAMPLE_PRODUCTS = [
    ("Хлеб белый формовой, 600 г", 45.00),
    ("Хлеб ржаной «Дарницкий», 700 г", 52.50),
    ("Батон нарезной, 400 г", 38.00),
    ("Булочка с маком, 80 г", 22.00),
    ("Булочка с корицей, 90 г", 25.00),
    ("Слойка с яблоком, 100 г", 35.00),
    ("Пирожок с картошкой, 90 г", 30.00),
    ("Пирожок с капустой, 90 г", 30.00),
    ("Сочник с творогом, 110 г", 42.00),
    ("Кекс творожный, 150 г", 65.00),
    ("Печенье овсяное, 1 кг", 290.00),
    ("Рулет маковый, 400 г", 160.00),
    ("Торт «Медовик», 1 кг", 850.00),
    ("Пицца домашняя, 500 г", 230.00),
    ("Лаваш тонкий, 200 г", 40.00),
]


def create_products_template(path: str) -> None:
    """Создаёт products.xlsx с примерами товаров, если файла ещё нет."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Товары"
    ws.append(["Товар", "Цена"])
    for name, price in SAMPLE_PRODUCTS:
        ws.append([name, price])
    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 12
    ws["A1"].font = Font(bold=True)
    ws["B1"].font = Font(bold=True)
    wb.save(path)
    wb.close()


def _detect_columns(header_row) -> Tuple[int, int, bool]:
    """
    Ищет колонки «Товар» и «Цена» по заголовку.
    Возвращает (индекс товара, индекс цены, является ли первая строка заголовком).
    """
    name_keys = ("товар", "наименование", "название", "продукция", "product", "name")
    price_keys = ("цена", "стоимость", "price", "цена, руб")
    name_col = price_col = None
    for index, value in enumerate(header_row or []):
        text = str(value).strip().lower() if value is not None else ""
        if not text:
            continue
        if name_col is None and any(key in text for key in name_keys):
            name_col = index
        elif price_col is None and any(key in text for key in price_keys):
            price_col = index
    if name_col is not None and price_col is not None:
        return name_col, price_col, True
    # заголовка нет — считаем, что это первые две колонки с данными
    return 0, 1, False


def load_products(path: str) -> List[Product]:
    """Читает справочник товаров из Excel. Вызывается один раз при запуске."""
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook.active
        rows = sheet.iter_rows(values_only=True)
        first_row = next(rows, None)
        if first_row is None:
            return []
        name_col, price_col, has_header = _detect_columns(first_row)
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
            key = name.lower()
            if key in seen:
                continue
            seen.add(key)
            products.append(Product(name=name, price=round(float(price), 2)))
        return products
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

INVOICE_CSS = """
  @page { size: A4; margin: 14mm 12mm; }
  * { box-sizing: border-box; }
  body {
    font-family: "Times New Roman", Times, serif;
    font-size: 13pt;
    color: #000;
    background: #e9e9e9;
    margin: 0;
    padding: 18px;
  }
  .sheet {
    background: #fff;
    max-width: 190mm;
    margin: 0 auto;
    padding: 14mm 12mm;
    box-shadow: 0 2px 14px rgba(0,0,0,.25);
  }
  .toolbar {
    max-width: 190mm;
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
  .toolbar .hint { font-size: 14px; color: #444; margin-left: 12px; }
  h1 {
    font-size: 19pt;
    text-align: center;
    margin: 0 0 4px 0;
    text-transform: uppercase;
    letter-spacing: .5px;
  }
  .subtitle { text-align: center; font-size: 12pt; margin-bottom: 16px; }
  .parties { width: 100%; border-collapse: collapse; margin-bottom: 14px; }
  .parties td { padding: 3px 0; vertical-align: top; font-size: 13pt; }
  .parties .key { width: 115px; white-space: nowrap; }
  .parties .value { border-bottom: 1px solid #000; font-weight: bold; padding-left: 6px; }
  table.goods { width: 100%; border-collapse: collapse; margin-top: 6px; }
  table.goods th, table.goods td { border: 1px solid #000; padding: 6px 8px; font-size: 12.5pt; }
  table.goods th { background: #ececec; text-align: center; font-weight: bold; }
  table.goods td.num { text-align: center; width: 36px; }
  table.goods td.qty { text-align: center; width: 90px; white-space: nowrap; }
  table.goods td.price, table.goods td.sum { text-align: right; width: 110px; white-space: nowrap; }
  table.goods tr.total td { border: none; padding-top: 10px; font-size: 14pt; }
  table.goods tr.total td.label { text-align: right; font-weight: bold; }
  table.goods tr.total td.value { text-align: right; font-weight: bold; white-space: nowrap; }
  .summary { margin-top: 14px; font-size: 13pt; line-height: 1.5; }
  .signatures { width: 100%; margin-top: 34px; border-collapse: collapse; }
  .signatures td { font-size: 12.5pt; padding-top: 18px; width: 50%; }
  @media print {
    body { background: #fff; padding: 0; }
    .sheet { box-shadow: none; max-width: none; margin: 0; padding: 0; }
    .no-print { display: none !important; }
  }
"""


def build_invoice_html(number: int, date: datetime, buyer: str,
                       lines: List[dict], total: float) -> str:
    """Собирает HTML накладной. lines = [{'name','qty','price','sum'}, ...]"""
    date_short = date.strftime("%d.%m.%Y")
    date_long = f"«{date.day:02d}» {MONTHS_RU[date.month - 1]} {date.year} г."

    rows_html = []
    for index, line in enumerate(lines, start=1):
        rows_html.append(
            "<tr>"
            f'<td class="num">{index}</td>'
            f'<td class="name">{escape(line["name"])}</td>'
            f'<td class="qty">{format_qty(line["qty"])}</td>'
            f'<td class="price">{format_money(line["price"], nbsp=True)}</td>'
            f'<td class="sum">{format_money(line["sum"], nbsp=True)}</td>'
            "</tr>"
        )
    rows = "\n        ".join(rows_html)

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
    <span class="hint">Проверьте накладную и нажмите кнопку (или Ctrl+P).</span>
  </div>

  <div class="sheet">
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
      <tr>
        <td class="key">Дата:</td>
        <td class="value">{date_short}</td>
      </tr>
    </table>

    <table class="goods">
      <thead>
        <tr>
          <th>№</th>
          <th>Товар</th>
          <th>Кол-во</th>
          <th>Цена, руб.</th>
          <th>Сумма, руб.</th>
        </tr>
      </thead>
      <tbody>
        {rows}
      </tbody>
      <tfoot>
        <tr class="total">
          <td colspan="4" class="label">ИТОГО:</td>
          <td class="value">{format_money(total, nbsp=True)}</td>
        </tr>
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
</body>
</html>
"""


def safe_filename(text: str) -> str:
    """Убирает из названия магазина символы, запрещённые в именах файлов."""
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", text).strip(" .")
    cleaned = re.sub(r"\s+", "_", cleaned)
    return cleaned[:60] or "Покупатель"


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


# --------------------------------------------------------------------------
# СТРОКА ЗАКАЗА
# --------------------------------------------------------------------------

class OrderRow:
    """Одна строка заказа: товар + количество + цена + сумма + кнопка удаления."""

    def __init__(self, app: "App", parent) -> None:
        self.app = app
        self.price: Optional[float] = None
        self.total: float = 0.0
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
        self.price_label.grid(row=row, column=3, padx=4, pady=5, sticky="e")
        self.sum_label.grid(row=row, column=4, padx=4, pady=5, sticky="e")
        self.delete_button.grid(row=row, column=5, padx=(4, 12), pady=5)
        self.number_label.configure(text=str(index + 1))

    def destroy(self) -> None:
        for widget in (self.number_label, self.product_box, self.qty_entry,
                       self.price_label, self.sum_label, self.delete_button):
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
            self.price_label.configure(text="—", text_color=COLOR_MUTED)
        else:
            self.price = product.price
            self.price_label.configure(text=format_money(product.price),
                                       text_color=COLOR_TEXT)

        if product is None or quantity is None:
            self.total = 0.0
            self.sum_label.configure(text="—", text_color=COLOR_MUTED)
        else:
            self.total = round(product.price * quantity, 2)
            self.sum_label.configure(text=format_money(self.total), text_color=COLOR_TEXT)


# --------------------------------------------------------------------------
# ГЛАВНОЕ ОКНО
# --------------------------------------------------------------------------

class App(ctk.CTk):
    def __init__(self) -> None:
        super().__init__(fg_color=COLOR_BG)

        self.settings = load_settings()
        self.products: List[Product] = []
        self.products_by_name: Dict[str, Product] = {}
        self.product_names: List[str] = []
        self.rows: List[OrderRow] = []
        self.startup_message: Optional[Tuple[str, str, str]] = None

        self._load_catalog(initial=True)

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

    # --- интерфейс --------------------------------------------------------

    def _build_header(self) -> None:
        header = ctk.CTkFrame(self, fg_color=COLOR_CARD, corner_radius=14)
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

        ctk.CTkButton(header, text="Обновить товары", width=190, height=44,
                      font=font(15, True), corner_radius=10,
                      fg_color=COLOR_GREY, hover_color=COLOR_GREY_HOVER,
                      text_color=COLOR_TEXT,
                      command=lambda: self._load_catalog(initial=False)
                      ).grid(row=0, column=1, padx=(10, 22), pady=16)

    def _build_buyer_card(self) -> None:
        card = ctk.CTkFrame(self, fg_color=COLOR_CARD, corner_radius=14)
        card.grid(row=1, column=0, sticky="ew", padx=18, pady=(0, 10))
        card.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(card, text="Магазин (покупатель):", font=font(18, True),
                     text_color=COLOR_TEXT).grid(row=0, column=0, padx=(22, 14),
                                                 pady=18, sticky="w")

        self.buyer_var = ctk.StringVar(master=self, value="")
        recent = [str(name) for name in self.settings.get("buyers", []) if str(name).strip()]
        self.buyer_box = ctk.CTkComboBox(
            card, values=recent or [""], variable=self.buyer_var,
            font=font(17), dropdown_font=font(16), height=48, corner_radius=10,
            border_color=COLOR_BORDER, border_width=1,
            button_color=COLOR_BLUE, button_hover_color=COLOR_BLUE_HOVER,
            dropdown_hover_color="#D6E4FF", dropdown_text_color=COLOR_TEXT,
        )
        self.buyer_box.grid(row=0, column=1, padx=(0, 22), pady=18, sticky="ew")
        self.buyer_var.set("")

    def _build_table_card(self) -> None:
        card = ctk.CTkFrame(self, fg_color=COLOR_CARD, corner_radius=14)
        card.grid(row=2, column=0, sticky="nsew", padx=18, pady=(0, 10))
        card.grid_columnconfigure(0, weight=1)
        card.grid_rowconfigure(0, weight=1)

        self.rows_frame = ctk.CTkScrollableFrame(card, fg_color="transparent",
                                                 corner_radius=0)
        self.rows_frame.grid(row=0, column=0, columnspan=2, sticky="nsew",
                             padx=10, pady=(10, 0))
        self.rows_frame.grid_columnconfigure(1, weight=1, minsize=280)

        headers = (("№", 0, "center"), ("  Товар", 1, "w"), ("Кол-во", 2, "center"),
                   ("Цена", 3, "e"), ("Сумма", 4, "e"), ("", 5, "center"))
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
        footer = ctk.CTkFrame(self, fg_color=COLOR_CARD, corner_radius=14)
        footer.grid(row=3, column=0, sticky="ew", padx=18, pady=(0, 16))
        footer.grid_columnconfigure(1, weight=1)

        self.total_label = ctk.CTkLabel(footer, text="ИТОГО: 0,00 руб.", font=font(28, True),
                                        text_color=COLOR_TEXT)
        self.total_label.grid(row=0, column=0, padx=22, pady=18, sticky="w")

        ctk.CTkButton(footer, text="Очистить", width=150, height=58, font=font(16, True),
                      corner_radius=12, fg_color=COLOR_GREY, hover_color=COLOR_GREY_HOVER,
                      text_color=COLOR_TEXT, command=self.clear_order
                      ).grid(row=0, column=2, padx=(0, 12), pady=18)

        ctk.CTkButton(footer, text="СФОРМИРОВАТЬ НАКЛАДНУЮ", width=380, height=58,
                      font=font(19, True), corner_radius=12,
                      fg_color=COLOR_GREEN, hover_color=COLOR_GREEN_HOVER,
                      command=self.create_invoice
                      ).grid(row=0, column=3, padx=(0, 22), pady=18)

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

    # --- формирование накладной ------------------------------------------

    def _collect_order(self) -> Optional[Tuple[str, List[dict], float]]:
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
                          "sum": round(product.price * quantity, 2)})

        if not lines:
            show_message(self, "Заказ пустой",
                         "Ни одного товара не выбрано.", kind="warning")
            return None

        total = round(sum(line["sum"] for line in lines), 2)
        return buyer, lines, total

    def create_invoice(self) -> None:
        order = self._collect_order()
        if order is None:
            return
        buyer, lines, total = order

        try:
            number = int(self.settings.get("last_number", 0) or 0) + 1
        except (TypeError, ValueError):
            number = 1
        now = datetime.now()
        html = build_invoice_html(number, now, buyer, lines, total)

        folder = os.path.join(app_folder(), INVOICES_DIR)
        file_path = os.path.join(
            folder,
            f"Накладная_{number}_{now.strftime('%Y-%m-%d')}_{safe_filename(buyer)}.html",
        )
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

        # номер израсходован — сохраняем его и название магазина
        self.settings["last_number"] = number
        buyers = [str(b) for b in self.settings.get("buyers", []) if str(b).strip()]
        buyers = [buyer] + [b for b in buyers if b.lower() != buyer.lower()]
        self.settings["buyers"] = buyers[:20]
        save_settings(self.settings)
        try:
            self.buyer_box.configure(values=self.settings["buyers"])
        except Exception:
            pass

        if not self._open_in_browser(file_path):
            show_message(self, "Накладная сохранена",
                         f"Не получилось открыть браузер автоматически.\n\n"
                         f"Файл лежит здесь:\n{file_path}", kind="warning")

    @staticmethod
    def _open_in_browser(file_path: str) -> bool:
        """Открывает готовую накладную в браузере по умолчанию."""
        # на Windows самый надёжный способ — отдать файл системе:
        # .html откроется в браузере по умолчанию даже с русским именем файла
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

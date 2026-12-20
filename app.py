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
import time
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

def register_fonts() -> None:
    """
    Подключает шрифты Inter из папки fonts (в Windows — процессная регистрация,
    права администратора не нужны). Если шрифтов нет — Tk подставит системный.
    """
    if not sys.platform.startswith("win"):
        return
    try:
        import ctypes
        gdi32 = ctypes.WinDLL("gdi32")
        for folder in (resource_path("fonts"), external_path("fonts")):
            if not os.path.isdir(folder):
                continue
            for name in sorted(os.listdir(folder)):
                if name.lower().endswith(".ttf"):
                    # FR_PRIVATE = 0x10: шрифт виден только этой программе
                    gdi32.AddFontResourceExW(ctypes.c_wchar_p(os.path.join(folder, name)),
                                             0x10, None)
            break
    except Exception:
        pass


# Inter — современный шрифт с полной кириллицей (в комплекте, fonts/).
# На системах без него Tk бесшовно подставит Segoe UI / системный шрифт.
FAMILY = "Segoe UI"          # шрифт интерфейса по ТЗ (Tk подставит близкий)
HEAD_FAMILY = "Segoe UI"

# ==========================================================================
# ДИЗАЙН-СИСТЕМА «BAKERY ATELIER — PREMIUM SOFT UI»
# ЕДИНСТВЕННЫЙ источник стилей: цвета, шрифты, метрики, скругления.
# ==========================================================================

class DS:
    """Токены дизайн-системы «Premium Dark / Glass-inspired».
    Тёмная тема — основная (по референсу), светлая — полноценная
    альтернатива (молочный фарфор + нежно-розовый)."""

    # --- тёмная тема (основная) — значения строго по ТЗ ---
    D_BG = "#151117"            # глубокий тёмный фон
    D_SURFACE = "#211923"       # поверхности
    D_CARD = "#281C29"          # карточки
    D_INPUT = "#302431"         # поля ввода
    D_ACCENT = "#D94C91"        # основной акцент
    D_ACCENT2 = "#A63B70"       # дополнительный акцент
    D_TEXT = "#F5EDF3"          # основной текст
    D_MUTED = "#A99BA8"         # вторичный текст
    D_BORDER = "#44303F"        # границы
    D_ROW = "#211D24"           # чередование строк
    D_CREAM = "#2E2529"         # тёплая кремовая плашка (тёмный вариант)

    # --- светлая тема (фарфор + нежно-розовый) ---
    L_BG = "#F4EDEA"            # молочный фон
    L_SURFACE = "#FAF5F3"       # светлые поверхности
    L_CARD = "#FFFFFF"          # карточки
    L_INPUT = "#F3EAE8"         # поля ввода
    L_ACCENT = "#C2417F"        # акцент
    L_ACCENT2 = "#A63B70"
    L_TEXT = "#2E2229"          # основной текст
    L_MUTED = "#98838F"         # вторичный текст
    L_BORDER = "#E7D7DD"        # границы
    L_ROW = "#FAF6F5"           # чередование строк
    L_CREAM = "#F6EBDC"         # кремовая плашка

    # --- верхняя панель окна (TitleBar) — по макету ---
    BAR_H = 76                              # высота панели
    BAR_RADIUS = 14                         # скругление кнопок панели
    BAR_ICON = 19                           # размер иконок кнопок
    L_BAR_BG = "#1B111B"                    # фон панели (светлая тема: свой)
    D_BAR_BG = "#1B111B"                    # фон панели (тёмная тема — по макету)
    L_BAR_BG_2 = "#2A1826"                  # второй тон градиента
    D_BAR_BG_2 = "#241322"
    L_BAR_ACCENT = "#E83F91"                # основной акцент панели
    D_BAR_ACCENT = "#E83F91"
    L_BAR_ACCENT_2 = "#A63B70"              # вторичный акцент
    D_BAR_ACCENT_2 = "#A63B70"
    L_BAR_TEXT = "#3A2233"                  # основной текст панели
    D_BAR_TEXT = "#F7EDF4"
    L_BAR_TEXT2 = "#8A6B7D"                 # вторичный текст
    D_BAR_TEXT2 = "#B8A4B5"
    L_BAR_BORDER = "#E4CBD9"                # граница панели
    D_BAR_BORDER = "#51213F"

    # --- типографика (Inter): выразительная иерархия ---
    SIZE_H1 = 24                # заголовок в шапке окна
    SIZE_H2 = 17                # заголовки секций
    SIZE_BODY = 16              # основной текст и таблица
    SIZE_SMALL = 13             # подписи
    SIZE_NUM = 30               # главное число (ИТОГО)
    SIZE_BTN = 16               # текст кнопок

    # --- метрики ---
    R_CARD = 16                 # скругление карточек
    R_BUTTON = 12               # кнопок
    R_FIELD = 10                # полей ввода
    R_BADGE = 10                # бейджей
    PAD = 20                    # внутренний отступ секций
    GAP = 12                    # поля вокруг документа
    BTN_H = 48                  # высота основных кнопок
    BTN_H_S = 42                # высота вторичных кнопок
    FIELD_H = 48                # высота полей ввода
    ROW_H = 56                  # высота строки таблицы
    TITLEBAR_H = 54             # высота собственной шапки окна


# Все цвета заданы парами (светлая тема, тёмная тема) — customtkinter
# переключает их сам при смене темы, без перерисовки кода и лишней нагрузки.
# Премиальный минимализм: молочный фон, белая поверхность-документ,
# графитовый текст, ягодный акцент — только точечно.
COLOR_BG = (DS.L_BG, DS.D_BG)               # фон окна
COLOR_CARD = (DS.L_CARD, DS.D_CARD)         # карточки
COLOR_INSET = (DS.L_INPUT, DS.D_INPUT)      # поля ввода, внутренние поверхности
COLOR_HEADER = (DS.L_ROW, DS.D_ROW)         # заголовочные полосы
COLOR_TEXT = (DS.L_TEXT, DS.D_TEXT)
COLOR_MUTED = (DS.L_MUTED, DS.D_MUTED)
COLOR_BLUE = (DS.L_ACCENT, DS.D_ACCENT)     # акцент
COLOR_BLUE_HOVER = (DS.L_ACCENT2, DS.D_ACCENT2)
COLOR_GREEN = (DS.L_ACCENT, DS.D_ACCENT)    # главная кнопка
COLOR_GREEN_HOVER = (DS.L_ACCENT2, DS.D_ACCENT2)
COLOR_RED = ("#C24040", "#D06A6A")
COLOR_RED_HOVER = ("#A52F2F", "#E08080")
COLOR_GREY = (DS.L_SURFACE, DS.D_SURFACE)   # тихие кнопки
COLOR_GREY_HOVER = ("#EDE2E0", "#2A2730")
COLOR_BORDER = (DS.L_BORDER, DS.D_BORDER)   # границы
COLOR_HIGHLIGHT = ("#FFFFFF", DS.D_BORDER)  # кромка
COLOR_SHADOW = ("#D9C7CE", "#0C0B0E")       # редкие парящие элементы

# мягкие заливки и акценты
COLOR_ACCENT_BG = ("#F7E4EE", "#3A2230")    # бейджи и плашки
COLOR_WARM = ("#B98A4B", "#D8A868")         # кремовый акцент
COLOR_WARM_BG = (DS.L_CREAM, DS.D_CREAM)
COLOR_ROW_ALT = (DS.L_ROW, DS.D_ROW)        # чередование строк
COLOR_DANGER_BG = ("#F6E7E7", "#3A2226")    # кнопка удаления

# --- верхняя панель окна (TitleBar) ---
BAR_BG = (DS.L_BAR_BG, DS.D_BAR_BG)
BAR_BG_2 = (DS.L_BAR_BG_2, DS.D_BAR_BG_2)
BAR_ACCENT = (DS.L_BAR_ACCENT, DS.D_BAR_ACCENT)
BAR_ACCENT_2 = (DS.L_BAR_ACCENT_2, DS.D_BAR_ACCENT_2)
BAR_TEXT = (DS.L_BAR_TEXT, DS.D_BAR_TEXT)
BAR_TEXT2 = (DS.L_BAR_TEXT2, DS.D_BAR_TEXT2)
BAR_BORDER = (DS.L_BAR_BORDER, DS.D_BAR_BORDER)

# ширина колонок таблицы заказа (в пикселях)
W_NUM, W_QTY, W_WEIGHT, W_PRICE, W_SUM, W_DEL = 46, 105, 115, 110, 145, 48

NBSP = " "


def font(size: int, bold: bool = False, head: bool = False) -> tuple:
    """Шрифт в виде кортежа — работает без созданного окна и масштабируется.
    head=True — заголовочное начертание (Trebuchet MS)."""
    family = HEAD_FAMILY if head else FAMILY
    return (family, size, "bold") if bold else (family, size)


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


# примеры для файла-заглушки: (наименование, вес коробки кг, цена за кг, цена коробки)
SAMPLE_PRODUCTS = [
    ("Фантазия груша", 2.5, 332, 830),
    ("Пудинг шоколадный", 2, 342, 684),
    ("Бантики с курагой", 3, 352, 1056),
    ("Кекс Пудинг", 2, 332, 664),
    ("Слойка яблочная", 2, 331, 662),
    ("Рулет 4в1", 4, 331, 1324),
    ("Сырники", 2, 315, 630),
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
    ws.append(["Наименование", "Вес, кг", "Цена за 1 кг", "Цена коробки"])
    for row in SAMPLE_PRODUCTS:
        ws.append(list(row))
    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 13
    ws.column_dimensions["D"].width = 14
    for column in ("A1", "B1", "C1", "D1"):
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
    Ищет колонки «Наименование», «Цена» и «Вес» по заголовку.
    Если есть «Цена коробки» — берётся она; «Цена за 1 кг» ценой не считается.
    Возвращает (товар, цена, вес или None, является ли первая строка заголовком).
    """
    name_keys = ("товар", "наименование", "название", "продукция", "product", "name")
    price_keys = ("цена", "стоимость", "price")
    box_keys = ("короб", "упаков")
    weight_keys = ("вес", "масса", "weight")

    def texts() -> list:
        return [str(v).strip().lower() if v is not None else "" for v in (header_row or [])]

    name_col = price_col = weight_col = None
    for index, text in enumerate(texts()):
        if not text:
            continue
        if name_col is None and any(key in text for key in name_keys):
            name_col = index
        elif weight_col is None and any(key in text for key in weight_keys):
            weight_col = index

    # сначала ищем «цену коробки» (упаковки)
    for index, text in enumerate(texts()):
        if any(key in text for key in box_keys) and any(key in text for key in price_keys):
            price_col = index
            break
    # если её нет — обычную цену, но только не «за кг»
    if price_col is None:
        for index, text in enumerate(texts()):
            if any(key in text for key in price_keys) and "кг" not in text:
                price_col = index
                break

    if name_col is not None and price_col is not None:
        return name_col, price_col, weight_col, True
    # заголовка нет — считаем, что это первые колонки с данными
    return 0, 1, None, False


_HEADER_WORDS = ("наименование", "товар", "цена", "вес", "прайс", "стоимость",
                 "масса", "название", "итого", "product", "price", "weight")


def _looks_like_header(name: str) -> bool:
    """Строка-заголовок или примечание, а не настоящий товар."""
    lowered = " ".join(name.split()).lower()
    return (not lowered
            or lowered in _HEADER_WORDS
            or lowered.startswith("прайс")
            or lowered.startswith("лист "))


def load_products(path: str) -> List[Product]:
    """Читает справочник товаров из Excel. Вызывается один раз при запуске."""
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook.active
        all_rows = [row for row in sheet.iter_rows(values_only=True) if row is not None]
        if not all_rows:
            return []

        # шапка бывает не в первой строке — над таблицей пишут «ПРАЙС-ЛИСТ» и т. п.
        name_col = price_col = weight_col = None
        data_start = 0
        for index in range(min(len(all_rows), 12)):
            found_name, found_price, found_weight, has_header = _detect_columns(all_rows[index])
            if has_header:
                name_col, price_col, weight_col = found_name, found_price, found_weight
                data_start = index + 1
                break
        if name_col is None:
            name_col, price_col, weight_col = 0, 1, None

        products: List[Product] = []
        seen = set()
        for row in all_rows[data_start:]:
            if row is None or len(row) <= max(name_col, price_col):
                continue
            raw_name = row[name_col]
            if raw_name is None or not str(raw_name).strip():
                continue
            name = " ".join(str(raw_name).split())
            if _looks_like_header(name):
                continue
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


_ICON_CACHE: Dict[tuple, object] = {}


def _find_asset(name: str) -> Optional[str]:
    for path in (resource_path(name), external_path(name)):
        if os.path.exists(path):
            return path
    return None


def load_logo_image(size: int = 52):
    """Логотип для шапки (CTkImage). None — если Pillow или файла нет."""
    try:
        from PIL import Image
        from customtkinter import CTkImage
        path = _find_asset("logo.png")
        if path:
            image = Image.open(path).convert("RGBA")
            return CTkImage(light_image=image, dark_image=image, size=(size, size))
    except Exception:
        pass
    return None


def load_icon(name: str, size: int, light_hex: str, dark_hex: str):
    """
    Иконка из папки icons/, раскрашенная под тему.
    CTkImage запоминает оба варианта — при смене темы иконка меняется сама.
    """
    key = (name, size, light_hex, dark_hex)
    if key in _ICON_CACHE:
        return _ICON_CACHE[key]
    try:
        from PIL import Image
        from customtkinter import CTkImage

        def tinted(glyph, hex_color):
            solid = Image.new("RGBA", glyph.size, hex_color)
            solid.putalpha(glyph.getchannel("A"))
            return solid.resize((size, size), Image.LANCZOS)

        path = _find_asset(os.path.join("icons", name + ".png"))
        if path:
            glyph = Image.open(path).convert("RGBA")
            image = CTkImage(light_image=tinted(glyph, light_hex),
                             dark_image=tinted(glyph, dark_hex),
                             size=(size, size))
            _ICON_CACHE[key] = image
            return image
    except Exception:
        pass
    return None


# --------------------------------------------------------------------------
# ИКОНКИ СЛАДОСТЕЙ (assets/sweets/) — образ товара в заказе и подсказках
# --------------------------------------------------------------------------

SWEET_ICON_KEYWORDS: Tuple[Tuple[str, str], ...] = (
    ("брауни", "brownie"),
    ("эклер", "eclair"),
    ("кольцо", "eclair"),
    ("трубоч", "roll"),
    ("рожок", "roll"),
    ("рулет", "roll"),
    ("круассан", "croissant"),
    ("слойк", "puff"),
    ("слоен", "puff"),
    ("слоё", "puff"),
    ("уголки", "puff"),
    ("шалунья", "puff"),
    ("бантики", "cookie"),
    ("печенье", "cookie"),
    ("полоска", "cookie"),
    ("язычок", "cookie"),
    ("косичка", "bun"),
    ("рогалик", "bun"),
    ("улитка", "bun"),
    ("хачапури", "bun"),
    ("кекс", "cupcake"),
    ("пирожное", "cake"),
    ("наполеон", "cake"),
    ("торт", "cake"),
    ("пудинг", "pudding"),
    ("фантазия", "macaron"),
    ("тути", "macaron"),
    ("фрути", "macaron"),
    ("макарон", "macaron"),
)


def sweet_icon_for(product_name: str) -> str:
    """Подбирает иконку сладости по названию товара (не нашлось — коробка)."""
    text = (product_name or "").lower()
    for key, icon in SWEET_ICON_KEYWORDS:
        if key in text:
            return icon
    return "box"


_SWEET_CACHE: Dict[tuple, object] = {}


def load_sweet_icon(icon_name: str, size: int):
    """Цветная иконка сладости из assets/sweets/ (одинакова в обеих темах)."""
    key = (icon_name, size)
    if key in _SWEET_CACHE:
        return _SWEET_CACHE[key]
    try:
        from PIL import Image
        from customtkinter import CTkImage
        asset = _find_asset(os.path.join("assets", "sweets", icon_name + ".png"))
        if asset:
            image = Image.open(asset).convert("RGBA")
            ctk_image = CTkImage(light_image=image, dark_image=image,
                                 size=(size, size))
            _SWEET_CACHE[key] = ctk_image
            return ctk_image
    except Exception:
        pass
    return None


def icon_chip(master, icon_name: str, chip_bg, icon_light: str, icon_dark: str,
              size: int = 44, icon_size: int = 22, radius: int = None):
    """Плашка-скруглённый квадрат с иконкой — как на макете. Возвращает плашку."""
    chip = ctk.CTkFrame(master,
                        corner_radius=int(size * 0.32) if radius is None else radius,
                        fg_color=chip_bg, width=size, height=size)
    chip.grid_propagate(False)
    image = load_icon(icon_name, icon_size, icon_light, icon_dark)
    if image is not None:
        ctk.CTkLabel(chip, text="", image=image, fg_color="transparent",
                     width=size, height=size).place(relx=0.5, rely=0.5, anchor="center")
    return chip


def bare_icon(master, icon_name: str, size: int, light: str, dark: str):
    """Иконка без плашки — для подписей секций (как на макете)."""
    label = ctk.CTkLabel(master, text="", fg_color="transparent",
                         width=size, height=size)
    image = load_icon(icon_name, size, light, dark)
    if image is not None:
        label.configure(image=image)
        label.image = image   # от сборки мусора
    return label


def load_background(window) -> None:
    """Мягкий фон с волнами и сердечками поверх фона окна (одна картинка)."""
    try:
        from PIL import Image
        from customtkinter import CTkImage
        light = _find_asset("bg_light.png")
        dark = _find_asset("bg_dark.png")
        if not light or not dark:
            return
        image = CTkImage(light_image=Image.open(light).convert("RGB"),
                         dark_image=Image.open(dark).convert("RGB"),
                         size=(2200, 1400))
        label = ctk.CTkLabel(window, text="", image=image, fg_color="transparent")
        label.place(x=0, y=0)
        label.lower()
    except Exception:
        pass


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
        super().__init__(master, fg_color=COLOR_BG)
        try:
            self.overrideredirect(True)      # своя внешность вместо системной шапки
        except Exception:
            pass
        self.result = False
        self.card = NeuCard(self, corner_radius=20, shadow=True, shadow_offset=6,
                            fg_color=COLOR_CARD)
        self.card.pack(padx=12, pady=12)

        self.title(title)
        self.resizable(False, False)
        self.transient(master)
        self.protocol("WM_DELETE_WINDOW", self._on_no)

        symbol, color = self.ICONS.get(kind, self.ICONS["info"])

        body = ctk.CTkFrame(self.card, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=28, pady=(24, 10))

        ctk.CTkLabel(body, text=symbol, width=52, height=52, corner_radius=26,
                     fg_color=color, text_color="#FFFFFF",
                     font=font(24, True)).pack(side="left", padx=(0, 18), anchor="n")

        texts = ctk.CTkFrame(body, fg_color="transparent")
        texts.pack(side="left", fill="both", expand=True)
        ctk.CTkLabel(texts, text=title, font=font(19, True), text_color=COLOR_TEXT,
                     justify="left", anchor="w").pack(fill="x")
        ctk.CTkLabel(texts, text=message, font=font(16), text_color=COLOR_TEXT,
                     justify="left", anchor="w", wraplength=460).pack(fill="x", pady=(8, 0))

        buttons = ctk.CTkFrame(self.card, fg_color="transparent")
        buttons.pack(fill="x", padx=28, pady=(6, 22))

        if yes_no:
            secondary_button(buttons, "Нет", self._on_no,
                             width=135, height=DS.BTN_H).pack(side="right")
            # опасное действие — единственная яркая красная кнопка
            NeuButton(buttons, text="Да, удалить", width=175, height=DS.BTN_H,
                      style="danger", command=self._on_yes).pack(side="right", padx=(0, 12))
        else:
            soft_button(buttons, "Понятно", self._on_yes,
                        width=180, height=DS.BTN_H, icon="check").pack(side="right")

        self.bind("<Return>", lambda _event: self._on_yes())
        self.bind("<Escape>", lambda _event: self._on_no())

        self.update_idletasks()
        self._center_on(master)
        fade_in(self)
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
        fade_out(self, done=self.destroy)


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
        super().__init__(master, fg_color=COLOR_BG)
        try:
            self.overrideredirect(True)      # своя внешность вместо системной шапки
        except Exception:
            pass
        self.value: Optional[str] = None
        self.card = NeuCard(self, corner_radius=20, shadow=True, shadow_offset=6,
                            fg_color=COLOR_CARD)
        self.card.pack(padx=12, pady=12)

        self.title(title)
        self.resizable(False, False)
        self.transient(master)
        self.protocol("WM_DELETE_WINDOW", self._on_cancel)

        body = ctk.CTkFrame(self.card, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=28, pady=(24, 10))
        ctk.CTkLabel(body, text=title, font=font(19, True), text_color=COLOR_TEXT,
                     justify="left", anchor="w").pack(fill="x")
        ctk.CTkLabel(body, text=message, font=font(16), text_color=COLOR_TEXT,
                     justify="left", anchor="w", wraplength=460).pack(fill="x", pady=(8, 14))

        self.entry = ctk.CTkEntry(body, font=font(17), height=48, corner_radius=10,
                                  border_color=COLOR_BORDER, border_width=1,
                                  placeholder_text=placeholder,
                                  placeholder_text_color=COLOR_MUTED)
        self.entry.pack(fill="x")

        buttons = ctk.CTkFrame(self.card, fg_color="transparent")
        buttons.pack(fill="x", padx=28, pady=(6, 22))
        secondary_button(buttons, "Отмена", self._on_cancel,
                         width=145, height=DS.BTN_H).pack(side="right")
        soft_button(buttons, "Добавить", self._on_ok,
                    width=175, height=DS.BTN_H, icon="plus").pack(side="right", padx=(0, 12))

        self.bind("<Return>", lambda _event: self._on_ok())
        self.bind("<Escape>", lambda _event: self._on_cancel())

        self.update_idletasks()
        self._center_on(master)
        fade_in(self)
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
        fade_out(self, done=self.destroy)


def ask_text(master, title: str, message: str, placeholder: str = "") -> Optional[str]:
    """Спрашивает текст (например, название нового покупателя)."""
    dialog = InputDialog(master, title, message, placeholder=placeholder)
    master.wait_window(dialog)
    return dialog.value


# --------------------------------------------------------------------------
# НЕОМОРФИЗМ: мягкие тени, «продавливание» кнопок, плавное появление
# --------------------------------------------------------------------------

def shade(color, factor: float = 0.85):
    """Затемнить (factor < 1) или осветлить цвет. Принимает и пары (light, dark)."""
    if isinstance(color, (tuple, list)):
        return tuple(shade(c, factor) for c in color)

    def one(value: str) -> str:
        try:
            raw = value.lstrip("#")
            channels = (int(raw[i:i + 2], 16) for i in (0, 2, 4))
            return "#%02x%02x%02x" % tuple(min(255, max(0, int(c * factor))) for c in channels)
        except Exception:
            return value

    return one(color) if isinstance(color, str) else color


def safe_configure(widget, **kwargs) -> None:
    """Настроить виджет, молча пережив его уничтожение."""
    try:
        widget.configure(**kwargs)
    except Exception:
        pass


def safe_alpha(window, value: float) -> None:
    """Изменить прозрачность окна, молча пережив его закрытие."""
    try:
        window.attributes("-alpha", value)
    except Exception:
        pass


def fade_in(window, steps: int = 7, delay: int = 18) -> None:
    """Мягкое появление окна (не больше 150 мс — ноутбук не заметит)."""
    try:
        window.attributes("-alpha", 0.0)
        for step in range(1, steps + 1):
            window.after(step * delay,
                         lambda a=step / steps: safe_alpha(window, a))
    except Exception:
        safe_alpha(window, 1.0)


def fade_out(window, done=None, steps: int = 4, delay: int = 14) -> None:
    """Мягкое исчезновение окна, затем колбэк (обычно destroy)."""
    def finish():
        if done is not None:
            try:
                done()
            except Exception:
                pass

    try:
        for step in range(1, steps + 1):
            window.after(step * delay,
                         lambda a=1 - step / steps: safe_alpha(window, a))
        window.after(steps * delay + 10, finish)
    except Exception:
        finish()


def mix(color_a, color_b, t: float):
    """Смешать два цвета (или пары «светлый/тёмный») в пропорции t (0..1)."""
    if isinstance(color_a, (tuple, list)) or isinstance(color_b, (tuple, list)):
        pair_a = color_a if isinstance(color_a, (tuple, list)) else (color_a, color_a)
        pair_b = color_b if isinstance(color_b, (tuple, list)) else (color_b, color_b)
        return tuple(mix(x, y, t) for x, y in zip(pair_a, pair_b))

    def one(a: str, b: str) -> str:
        try:
            raw_a = a.lstrip("#")
            raw_b = b.lstrip("#")
            channels = []
            for i in (0, 2, 4):
                ca = int(raw_a[i:i + 2], 16)
                cb = int(raw_b[i:i + 2], 16)
                channels.append(round(ca + (cb - ca) * t))
            return "#%02x%02x%02x" % tuple(channels)
        except Exception:
            return b

    return one(color_a, color_b) if isinstance(color_a, str) else color_b


def animate_color(widget, attr: str, target, steps: int = 4, delay: int = 12) -> None:
    """Плавно меняет цвет виджета (fg_color / border_color / text_color)."""
    try:
        current = widget.cget(attr)
    except Exception:
        current = target
    if current == target:
        return

    gen = getattr(widget, "_anim_gen", 0) + 1
    try:
        widget._anim_gen = gen
    except Exception:
        return

    def step(t: float, wanted: int) -> None:
        if getattr(widget, "_anim_gen", 0) != wanted:
            return
        try:
            widget.configure(**{attr: mix(current, target, t)})
        except Exception:
            pass

    for i in range(1, steps + 1):
        try:
            widget.after(delay * i, lambda t=i / steps: step(t, gen))
        except Exception:
            step(i / steps, gen)


class NeuCard(ctk.CTkFrame):
    """
    Карточка с мягкой размытой тенью — как на макете.
    Тень — картинка (PIL): настоящая полупрозрачная тень с размытием,
    которая перерисовывается при изменении размера карточки.
    """

    SHADOW_PAD = 26        # запас вокруг карточки под размытие
    SHADOW_ALPHA = 70      # лёгкая тень — только для «парящих» элементов
    SHADOW_BLUR = 10

    def __init__(self, master, corner_radius: int = 20, shadow: bool = False,
                 shadow_offset: int = 8, **kwargs):
        # по умолчанию — тонкая граница вместо тени (чище и быстрее)
        kwargs.setdefault("fg_color", COLOR_CARD)
        kwargs.setdefault("border_width", 1)
        kwargs.setdefault("border_color", COLOR_BORDER)
        super().__init__(master, corner_radius=corner_radius, **kwargs)
        self._radius = corner_radius
        self._shadow_offset = shadow_offset
        self._shadow_label = None
        self._shadow_size = (0, 0)
        self._shadow_job = None
        if shadow:
            self.bind("<Configure>", self._on_configure, add=True)
            self.after(30, self._sync_shadow)

    # --- тень-текстура ----------------------------------------------------

    def _on_configure(self, _event=None) -> None:
        if self._shadow_job is not None:
            try:
                self.after_cancel(self._shadow_job)
            except Exception:
                pass
        self._shadow_job = self.after(50, self._sync_shadow)

    def _sync_shadow(self) -> None:
        self._shadow_job = None
        try:
            width, height = self.winfo_width(), self.winfo_height()
            if width <= 1 or height <= 1:
                return
            pad = self.SHADOW_PAD
            x = self.winfo_x() - pad
            y = self.winfo_y() - pad
            if self._shadow_label is None:
                self._shadow_label = ctk.CTkLabel(self.master, text="",
                                                  fg_color="transparent")
                self._shadow_label.place(x=x, y=y)
                self._shadow_label.lower(belowThis=self)
            if (abs(width - self._shadow_size[0]) > 4
                    or abs(height - self._shadow_size[1]) > 4):
                self._shadow_size = (width, height)
                image = self._make_shadow_image(width, height)
                if image is not None:
                    self._shadow_label.configure(image=image)
                    self._shadow_label.image = image   # от сборки мусора
            self._shadow_label.place(x=x, y=y)
        except Exception:
            pass

    def _make_shadow_image(self, width: int, height: int):
        """Полупрозрачная тень с размытием — своя для светлой и тёмной темы."""
        try:
            from PIL import Image, ImageDraw, ImageFilter
            from customtkinter import CTkImage

            pad, small = self.SHADOW_PAD, 2
            out = []
            for color in (DS.L_SHADOW_RGB, DS.D_SHADOW_RGB):
                w = (width + 2 * pad) // small
                h = (height + 2 * pad) // small
                img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
                draw = ImageDraw.Draw(img)
                draw.rounded_rectangle(
                    [(pad + 3) // small, (pad + self._shadow_offset) // small,
                     (pad + 3 + width) // small, (pad + self._shadow_offset + height) // small],
                    radius=max(2, self._radius // small),
                    fill=color + (self.SHADOW_ALPHA,))
                img = img.filter(ImageFilter.GaussianBlur(self.SHADOW_BLUR))
                img = img.resize((width + 2 * pad, height + 2 * pad), Image.LANCZOS)
                out.append(img)
            return CTkImage(light_image=out[0], dark_image=out[1],
                            size=(width + 2 * pad, height + 2 * pad))
        except Exception:
            return None

    def destroy(self) -> None:
        if self._shadow_label is not None:
            try:
                self._shadow_label.destroy()
            except Exception:
                pass
        super().destroy()


class NeuButton(ctk.CTkButton):
    """
    Авторская кнопка: лицо рисуется в PIL (градиент, иконка, текст),
    hover/press — смена готовых картинок. Поддерживает обе темы
    (CTkImage хранит светлый и тёмный варианты).
    """

    def __init__(self, master, text: str = "", command=None,
                 width: int = 180, height: int = DS.BTN_H,
                 icon: str = None, style: str = "soft", **kwargs):
        for legacy in ("image", "compound", "font", "corner_radius", "fg_color",
                       "hover_color", "text_color", "border_width", "border_color",
                       "hover", "anchor", "justify"):
            kwargs.pop(legacy, None)
        self._face_args = (width, height, text, icon, style)
        self._faces = button_faces(width, height, text, icon, style)
        super().__init__(master, text="", image=self._faces["normal"],
                         width=width, height=height, command=command,
                         hover=False, fg_color="transparent", **kwargs)
        self._style = style
        self._pressed = False
        self.bind("<Enter>", self._neu_enter, add=True)
        self.bind("<Leave>", self._neu_leave, add=True)
        self.bind("<ButtonPress-1>", self._neu_press, add=True)
        self.bind("<ButtonRelease-1>", self._neu_release, add=True)

    def _set_face(self, name: str) -> None:
        try:
            self.configure(image=self._faces[name])
        except Exception:
            pass

    def set_text(self, text: str) -> None:
        """Меняет надпись: лицо кнопки перерисовывается (текст вшит в картинку)."""
        w, _h, _t, icon, style = self._face_args
        self._face_args = (w, self._face_args[1], text, icon, style)
        self._faces = button_faces(*self._face_args)
        self._set_face("normal")

    def set_icon(self, icon: str) -> None:
        """Меняет иконку (например, □ → ▱ у разворачивания окна)."""
        w, h, text, _i, style = self._face_args
        self._face_args = (w, h, text, icon, style)
        self._faces = button_faces(*self._face_args)
        self._set_face("normal")

    def _neu_enter(self, _event=None):
        if not self._pressed:
            self._set_face("hover")

    def _neu_leave(self, _event=None):
        self._pressed = False
        self._set_face("normal")

    def _neu_press(self, _event=None):
        self._pressed = True
        self._set_face("press")

    def _neu_release(self, _event=None):
        self._pressed = False
        self._set_face("hover")
class SuggestBox:
    """
    Живые подсказки под полем: пока человек печатает, список под полем
    показывает подходящие варианты («мак» → всё, где есть «мак»).
    Клик по варианту подставляет его в поле.
    """

    MAX_ITEMS = 8

    def __init__(self, entry, var, values_provider, on_pick=None,
                 icon_provider=None):
        self.entry = entry
        self.var = var
        self.provider = values_provider
        self.on_pick = on_pick
        self.icon_provider = icon_provider
        self.top = None
        self._keep_open = False
        self._buttons: List[object] = []

        self.entry.bind("<KeyRelease>", self._on_change, add=True)
        self.entry.bind("<Button-1>", self._on_change, add=True)
        self.entry.bind("<FocusOut>", self._on_focus_out, add=True)
        self.entry.bind("<Escape>", lambda _e: self.close(), add=True)

    def values(self) -> List[str]:
        try:
            return list(self.provider())
        except Exception:
            return []

    def _on_change(self, _event=None):
        try:
            text = self.var.get().strip().lower()
            values = self.values()
            if text:
                matches = [v for v in values if text in v.lower()]
            else:
                matches = values
            if not matches:
                self.close()
                return
            self._show(matches)
        except Exception:
            pass

    def _show(self, matches: List[str]) -> None:
        if self.top is None:
            self.top = ctk.CTkToplevel(self.entry.winfo_toplevel())
            self.top.overrideredirect(True)
            try:
                self.top.attributes("-topmost", True)
            except Exception:
                pass
            self.top.configure(fg_color=COLOR_BG)
            self._panel = NeuCard(self.top, corner_radius=14, shadow=True,
                                  shadow_offset=6)
            self._panel.pack(padx=2, pady=2)

        for button in self._buttons:
            button.destroy()
        self._buttons = []

        for value in matches[: self.MAX_ITEMS]:
            image = None
            if self.icon_provider is not None:
                try:
                    image = load_sweet_icon(self.icon_provider(value), 22)
                except Exception:
                    image = None
            extra = {"image": image, "compound": "left"} if image is not None else {}
            button = ctk.CTkButton(
                self._panel, text=value, anchor="w", height=36, corner_radius=9,
                fg_color=COLOR_CARD, hover_color=COLOR_ACCENT_BG,
                text_color=COLOR_TEXT, font=font(15),
                command=lambda v=value: self._pick(v), **extra)
            if image is not None:
                button.image = image   # от сборки мусора
            button.pack(fill="x", padx=7, pady=3)
            self._buttons.append(button)

        self.entry.update_idletasks()
        x = self.entry.winfo_rootx()
        y = self.entry.winfo_rooty() + self.entry.winfo_height() + 6
        width = max(self.entry.winfo_width(), 320)
        self.top.geometry(f"{width}x{self.top.winfo_reqheight()}+{x}+{y}")
        self.top.deiconify()
        self.top.lift()
        fade_in(self.top, steps=4, delay=12)   # мягкое появление списка

    def _pick(self, value: str) -> None:
        self.var.set(value)
        # закрываем список следующим тиком — кнопка выбора живёт внутри него
        try:
            self.entry.after(10, self.close)
        except Exception:
            self.close()
        if self.on_pick is not None:
            try:
                self.on_pick(value)
            except Exception:
                pass
        try:
            self.entry.focus_set()
        except Exception:
            pass

    def close(self) -> None:
        if self.top is not None:
            try:
                self.top.destroy()
            except Exception:
                pass
            self.top = None
            self._buttons = []

    def open(self) -> None:
        """Показать все варианты — по кнопке-стрелочке у поля."""
        self._keep_open = True
        self._on_change(None)

    def _on_focus_out(self, _event=None):
        # фокус ушёл на кнопку-стрелочку — список не закрываем
        if self._keep_open:
            self._keep_open = False
            return
        # небольшая задержка — чтобы успеть кликнуть по подсказке
        try:
            self.entry.after(180, self.close)
        except Exception:
            self.close()


# ==========================================================================
# КОМПОНЕНТЫ ДИЗАЙН-СИСТЕМЫ (переиспользуемые, единые стили)
# ==========================================================================
# ==========================================================================
# КОМПОНЕНТЫ: кнопки-картинки, поля, подписи, бейджи, уведомления
# ==========================================================================

FACE_CACHE: Dict[tuple, dict] = {}


def _draw_face(size_w: int, size_h: int, text: str, icon_name, style: str,
               state: str, dark: bool) -> "Image.Image":
    """Рисует лицо кнопки: градиент, граница, иконка, текст."""
    from PIL import Image, ImageDraw, ImageFont, ImageFilter

    scale = 2
    w, h = size_w * scale, size_h * scale
    radius = 14 * scale
    img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)

    def hex2rgb(value):
        value = value.lstrip("#")
        return tuple(int(value[i:i + 2], 16) for i in (0, 2, 4))

    styles = {
        # (верх, низ, граница, текст, иконка)
        "primary": ((DS.D_ACCENT, DS.D_ACCENT2) if dark else (DS.L_ACCENT, DS.L_ACCENT2),
                    None, "#FFFFFF", "#FFFFFF"),
        "soft": (((DS.D_INPUT, DS.D_INPUT) if dark else (DS.L_SURFACE, DS.L_SURFACE)),
                 DS.D_BORDER if dark else DS.L_BORDER,
                 DS.D_TEXT if dark else DS.L_TEXT,
                 DS.D_ACCENT if dark else DS.L_ACCENT),
        "ghost": (((DS.D_SURFACE, DS.D_SURFACE) if dark else (DS.L_SURFACE, DS.L_SURFACE)),
                  DS.D_BORDER if dark else DS.L_BORDER,
                  DS.D_MUTED if dark else DS.L_MUTED,
                  DS.D_MUTED if dark else DS.L_MUTED),
        "cream": (((DS.D_CREAM, DS.D_CREAM) if dark else (DS.L_CREAM, DS.L_CREAM)),
                  DS.D_BORDER if dark else DS.L_BORDER,
                  DS.D_TEXT if dark else DS.L_TEXT,
                  "#D8A868" if dark else "#B98A4B"),
        "danger": ((("#C24040", "#C24040") if dark else ("#C24040", "#C24040")),
                   None, "#FFFFFF", "#FFFFFF"),
        "danger-quiet": (((DS.D_INPUT, DS.D_INPUT) if dark else ("#F6E7E7", "#F6E7E7")),
                         DS.D_BORDER if dark else DS.L_BORDER,
                         "#E08080" if dark else "#C24040",
                         "#E08080" if dark else "#C24040"),
        "window": (((DS.D_SURFACE, DS.D_SURFACE) if dark else (DS.L_SURFACE, DS.L_SURFACE)),
                   None,
                   DS.D_MUTED if dark else DS.L_MUTED,
                   DS.D_MUTED if dark else DS.L_MUTED),
        "window-close": (((DS.D_SURFACE, DS.D_SURFACE) if dark else (DS.L_SURFACE, DS.L_SURFACE)),
                         None,
                         DS.D_MUTED if dark else DS.L_MUTED,
                         DS.D_MUTED if dark else DS.L_MUTED),
    }
    (c_top, c_bottom), border, text_color, icon_color = styles.get(style, styles["soft"])

    if style == "window-close" and state in ("hover", "press"):
        c_top = c_bottom = "#D9483F" if state == "hover" else "#B9372F"
        text_color = "#FFFFFF"
    elif state == "hover":
        c_top, c_bottom = _mix_hex(c_top, "#FFFFFF", 0.10), _mix_hex(c_bottom, "#FFFFFF", 0.10)
    elif state == "press":
        c_top, c_bottom = _mix_hex(c_top, "#000000", 0.16), _mix_hex(c_bottom, "#000000", 0.16)

    top, bottom = hex2rgb(c_top), hex2rgb(c_bottom)
    for y in range(h):
        t = y / max(h - 1, 1)
        col = tuple(int(top[i] + (bottom[i] - top[i]) * t) for i in range(3))
        draw.line([(0, y), (w, y)], fill=col + (255,))

    mask = Image.new("L", (w, h), 0)
    ImageDraw.Draw(mask).rounded_rectangle([0, 0, w - 1, h - 1], radius=radius, fill=255)
    face = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    face.paste(img, (0, 0), mask)

    if border:
        ImageDraw.Draw(face).rounded_rectangle([1, 1, w - 2, h - 2], radius=radius - 1,
                                               outline=hex2rgb(border) + (160,), width=scale)

    draw = ImageDraw.Draw(face)
    font_path = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                             "fonts", "Inter-SemiBold.ttf")
    if not os.path.exists(font_path):
        font_path = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                 "fonts", "Inter-Bold.ttf")
    font_px = int((DS.SIZE_BTN - 1 if style in ("soft", "ghost", "cream", "window") else DS.SIZE_BTN) * scale)
    try:
        font = ImageFont.truetype(font_path, font_px)
    except Exception:
        font = ImageFont.load_default()

    icon_img = None
    if icon_name:
        glyph = _load_glyph(icon_name)
        if glyph is not None:
            icon_img = _tint_glyph(glyph, icon_color).resize((18 * scale, 18 * scale), Image.LANCZOS)

    text_w = draw.textlength(text, font=font) if text else 0
    icon_w = 22 * scale if icon_img is not None else 0
    total = text_w + icon_w
    x = (w - total) / 2
    if icon_img is not None:
        face.paste(icon_img, (int(x), int(h / 2) - 9 * scale), icon_img)
        x += icon_w
    if text:
        draw.text((x, h / 2), text, font=font, fill=hex2rgb(text_color) + (255,), anchor="lm")

    return face.resize((size_w, size_h), Image.LANCZOS)


def _mix_hex(a: str, b: str, t: float) -> str:
    ra, ga, ba = (int(a.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4))
    rb, gb, bb = (int(b.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4))
    return "#%02x%02x%02x" % (round(ra + (rb - ra) * t),
                              round(ga + (gb - ga) * t),
                              round(ba + (bb - ba) * t))


_GLYPH_CACHE: Dict[str, object] = {}


def _load_glyph(name: str):
    """Белый глиф иконки из icons/ (или собственная отрисовка)."""
    if name in _GLYPH_CACHE:
        return _GLYPH_CACHE[name]
    glyph = None
    try:
        from PIL import Image, ImageDraw
        path = _find_asset(os.path.join("icons", name + ".png"))
        if path:
            glyph = Image.open(path).convert("RGBA")
        elif name in ("maximize", "restore"):
            glyph = Image.new("RGBA", (96, 96), (0, 0, 0, 0))
            d = ImageDraw.Draw(glyph)
            if name == "maximize":
                d.rounded_rectangle([18, 18, 78, 78], radius=8, outline=(255, 255, 255, 255), width=8)
            else:
                d.rounded_rectangle([14, 28, 60, 74], radius=6, outline=(255, 255, 255, 255), width=8)
                d.rounded_rectangle([34, 14, 82, 62], radius=6, outline=(255, 255, 255, 255), width=8)
    except Exception:
        glyph = None
    _GLYPH_CACHE[name] = glyph
    return glyph


def _tint_glyph(glyph, color: str):
    from PIL import Image
    solid = Image.new("RGBA", glyph.size, color)
    solid.putalpha(glyph.getchannel("A"))
    return solid


def button_faces(width: int, height: int, text: str, icon: str, style: str) -> dict:
    """Готовые лица кнопки для обеих тем и трёх состояний."""
    key = (width, height, text, icon, style)
    if key in FACE_CACHE:
        return FACE_CACHE[key]
    faces = {}
    for state in ("normal", "hover", "press"):
        light = _draw_face(width, height, text, icon, style, state, dark=False)
        dark = _draw_face(width, height, text, icon, style, state, dark=True)
        faces[state] = ctk.CTkImage(light_image=light, dark_image=dark,
                                    size=(width, height))
    FACE_CACHE[key] = faces
    return faces


def primary_button(master, text: str, command, width: int = 300,
                   height: int = DS.BTN_H, icon: str = None):
    """ГЛАВНОЕ действие — акцентная градиентная кнопка (одна на экране)."""
    return NeuButton(master, text=text, command=command, width=width,
                     height=height, icon=icon, style="primary")


def soft_button(master, text: str, command, width: int = 170,
                height: int = DS.BTN_H_S, icon: str = None):
    """Действие средней важности: светлая поверхность."""
    return NeuButton(master, text=text, command=command, width=width,
                     height=height, icon=icon, style="soft")


def secondary_button(master, text: str, command, width: int = 190,
                     height: int = DS.BTN_H_S, icon: str = None):
    """Тихая кнопка: только граница."""
    return NeuButton(master, text=text, command=command, width=width,
                     height=height, icon=icon, style="ghost")


def cream_button(master, text: str, command, width: int = 235,
                 height: int = DS.BTN_H_S, icon: str = None):
    """Кремовая кнопка — тёплый акцент."""
    return NeuButton(master, text=text, command=command, width=width,
                     height=height, icon=icon, style="cream")


def danger_button(master, icon: str, command, size: int = 42, style: str = "danger-quiet"):
    """Опасное действие (удалить / подтвердить удаление)."""
    return NeuButton(master, text="", command=command, width=size, height=size,
                     icon=icon, style=style)
def attach_placeholder(entry, var, text: str) -> None:
    """
    Подсказка внутри пустого поля.

    customtkinter не показывает свой placeholder у поля с textvariable —
    поэтому рисуем подсказку сами: тихая подпись поверх поля, которая
    прячется при вводе и при фокусе.
    """
    if not text:
        return
    try:
        label = ctk.CTkLabel(entry, text=text, font=font(DS.SIZE_BODY),
                             text_color=COLOR_MUTED, fg_color="transparent",
                             anchor="w", cursor="xterm")
    except Exception:
        return
    state = {"focused": False}

    def refresh(*_args) -> None:
        try:
            if state["focused"] or str(var.get()):
                label.place_forget()
            else:
                label.place(x=12, y=0, relheight=1)
        except Exception:
            pass

    def on_focus_in(_event=None):
        state["focused"] = True
        refresh()

    def on_focus_out(_event=None):
        state["focused"] = False
        refresh()

    # клик по подсказке — как клик по полю
    label.bind("<Button-1>", lambda _e: entry.focus_set(), add=True)
    var.trace_add("write", refresh)
    entry.bind("<FocusIn>", on_focus_in, add=True)
    entry.bind("<FocusOut>", on_focus_out, add=True)
    refresh()


def app_entry(master, var, placeholder: str = "", height: int = DS.FIELD_H,
              width: int = 0, justify: str = "left"):
    """Поле ввода дизайн-системы."""
    entry = ctk.CTkEntry(master, textvariable=var, font=font(DS.SIZE_BODY),
                         height=height, width=width, corner_radius=DS.R_FIELD,
                         fg_color=COLOR_INSET, border_color=COLOR_BORDER,
                         border_width=1, justify=justify)
    entry.bind("<FocusIn>",
               lambda _e: animate_color(entry, "border_color", COLOR_BLUE), add=True)
    entry.bind("<FocusOut>",
               lambda _e: animate_color(entry, "border_color", COLOR_BORDER), add=True)
    attach_placeholder(entry, var, placeholder)
    return entry


def section_header(master, icon_name: str, title: str, icon_size: int = 20):
    """Заголовок секции: графитовая иконка + текст (без цветного шума)."""
    frame = ctk.CTkFrame(master, fg_color="transparent")
    bare_icon(frame, icon_name, icon_size, "#5F646C", "#B4BAC2"
              ).grid(row=0, column=0, padx=(0, 10))
    ctk.CTkLabel(frame, text=title, font=font(DS.SIZE_H2, True, head=True),
                 text_color=COLOR_TEXT).grid(row=0, column=1)
    return frame


def badge_label(master, text: str):
    """Бейдж-плашка (счётчик позиций): тихая, с ягодной подписью."""
    return ctk.CTkLabel(master, text=text, font=font(DS.SIZE_SMALL, True),
                        text_color=COLOR_BLUE, fg_color=COLOR_ACCENT_BG,
                        corner_radius=DS.R_BADGE, height=26, width=120)


class Toast(ctk.CTkToplevel):
    """
    Уведомление-тост: появляется в правом верхнем углу,
    мягко проявляется и сам скрывается через пару секунд.
    """

    LIFETIME = 2600   # мс на экране

    def __init__(self, master, text: str, kind: str = "info"):
        super().__init__(master, fg_color="transparent")
        self.overrideredirect(True)
        try:
            self.attributes("-topmost", True)
        except Exception:
            pass

        accent = {"info": COLOR_BLUE, "success": COLOR_GREEN,
                  "warning": COLOR_WARM, "error": COLOR_RED}.get(kind, COLOR_BLUE)
        card = ctk.CTkFrame(self, corner_radius=16, fg_color=COLOR_CARD,
                            border_width=1, border_color=COLOR_BORDER)
        card.pack(padx=2, pady=2)
        dot = ctk.CTkLabel(card, text="", width=12, height=12, corner_radius=6,
                           fg_color=accent)
        dot.grid(row=0, column=0, padx=(18, 12), pady=18)
        ctk.CTkLabel(card, text=text, font=font(DS.SIZE_SMALL + 1),
                     text_color=COLOR_TEXT, wraplength=330,
                     justify="left").grid(row=0, column=1, padx=(0, 20))

        self.update_idletasks()
        try:
            x = master.winfo_rootx() + master.winfo_width() - self.winfo_width() - 26
            y = master.winfo_rooty() + 22
            self.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        except Exception:
            pass

        fade_in(self, steps=6, delay=16)
        self.after(self.LIFETIME, self._hide)

    def _hide(self) -> None:
        fade_out(self, done=self.destroy)


def notify(master, text: str, kind: str = "info") -> None:
    """Показать всплывающее уведомление (не блокирует работу)."""
    try:
        Toast(master, text, kind)
    except Exception:
        show_message(master, "Уведомление", text, kind=kind)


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

        self.frame = ctk.CTkFrame(parent, corner_radius=12, border_width=0)
        self.frame.grid_columnconfigure(1, weight=1)

        self.number_label = ctk.CTkLabel(self.frame, text="1", width=34, height=34,
                                         corner_radius=DS.R_BADGE, fg_color=COLOR_BLUE,
                                         text_color="#FFFFFF",
                                         font=font(DS.SIZE_SMALL + 1, True, head=True))

        # товар: иконка сладости + поле + стрелочка со списком подсказок
        self.product_var = ctk.StringVar(master=app, value="")
        product_cell = ctk.CTkFrame(self.frame, fg_color="transparent")
        product_cell.grid_columnconfigure(1, weight=1)
        self.sweet_label = ctk.CTkLabel(product_cell, text="", width=38, height=38,
                                        fg_color="transparent")
        self.sweet_label.grid(row=0, column=0, padx=(0, 2))
        self.product_box = ctk.CTkEntry(
            product_cell, textvariable=self.product_var, font=font(DS.SIZE_BODY),
            height=46, corner_radius=DS.R_FIELD, fg_color=COLOR_INSET,
            border_color=COLOR_BORDER, border_width=1,
        )
        self.product_box.grid(row=0, column=1, sticky="ew")
        attach_placeholder(self.product_box, self.product_var,
                           "Начните вводить название товара…")
        # живые подсказки: печатаем «мак» — под полем сразу подходящие товары
        self.suggest = SuggestBox(self.product_box, self.product_var,
                                  lambda: self.app.product_names,
                                  icon_provider=sweet_icon_for)
        NeuButton(product_cell, text="", icon="chevron", width=48, height=46,
                  style="soft", command=self.suggest.open).grid(row=0, column=2)

        # количество: [−] 1 [+]
        self.qty_var = ctk.StringVar(master=app, value="1")
        qty_cell = ctk.CTkFrame(self.frame, fg_color="transparent")
        NeuButton(qty_cell, text="", icon="minus", width=42, height=42,
                  style="soft", command=lambda: self.step_qty(-1)).grid(row=0, column=0)
        self.qty_entry = ctk.CTkEntry(
            qty_cell, textvariable=self.qty_var, font=font(DS.SIZE_BODY, True),
            justify="center", height=42, width=68, corner_radius=DS.R_FIELD,
            fg_color=COLOR_INSET, border_color=COLOR_BORDER, border_width=1,
        )
        self.qty_entry.grid(row=0, column=1, padx=6)
        NeuButton(qty_cell, text="", icon="plus", width=42, height=42,
                  style="soft", command=lambda: self.step_qty(1)).grid(row=0, column=2)
        self.qty_cell = qty_cell
        self.product_cell = product_cell

        self.weight_label = ctk.CTkLabel(self.frame, text="—", font=font(DS.SIZE_BODY),
                                         text_color=COLOR_MUTED, width=W_WEIGHT,
                                         anchor="e")

        self.price_label = ctk.CTkLabel(self.frame, text="—", font=font(DS.SIZE_BODY),
                                        text_color=COLOR_MUTED, width=W_PRICE,
                                        anchor="e")
        self.sum_label = ctk.CTkLabel(self.frame, text="—",
                                      font=font(DS.SIZE_BODY, True),
                                      text_color=COLOR_TEXT, width=W_SUM, anchor="e")

        self.delete_button = danger_button(self.frame, "cross", self.remove, size=42)

        self.product_var.trace_add("write", self._on_product_changed)
        self.qty_var.trace_add("write", self._on_qty_changed)
        self.qty_entry.bind("<Return>", self._on_enter)
        self.product_box.bind("<Return>", self._on_enter)

        # анимации: строка мягко подсвечивается при наведении,
        # поле «загорается» рамкой, когда в него пишут
        self._base_bg = COLOR_CARD
        self.frame.bind("<Enter>", self._on_row_enter, add=True)
        self.frame.bind("<Leave>", self._on_row_leave, add=True)
        for entry in (self.product_box, self.qty_entry):
            entry.bind("<FocusIn>",
                       lambda _e, w=entry: animate_color(w, "border_color", COLOR_BLUE),
                       add=True)
            entry.bind("<FocusOut>",
                       lambda _e, w=entry: animate_color(w, "border_color", COLOR_BORDER),
                       add=True)

    def step_qty(self, delta: int) -> None:
        """Кнопки − / + у количества."""
        current = parse_number(self.qty_var.get())
        value = max(0, round((current if current is not None else 0.0) + delta, 3))
        self.qty_var.set(format_qty(value) if value else "")

    def _on_row_enter(self, _event=None):
        animate_color(self.frame, "fg_color", mix(self._base_bg, COLOR_HIGHLIGHT, 0.5))

    def _on_row_leave(self, _event=None):
        animate_color(self.frame, "fg_color", self._base_bg)

    # --- размещение -------------------------------------------------------

    def place_at(self, index: int) -> None:
        """Ставит строку в таблицу (чередование фона — как в настоящих таблицах)."""
        self._base_bg = COLOR_ROW_ALT if index % 2 else COLOR_CARD
        self.frame.configure(fg_color=self._base_bg)
        self.frame.grid(row=index + 1, column=0, sticky="ew", padx=2, pady=(0, 2))
        self.number_label.grid(row=0, column=0, padx=(12, 4), pady=8)
        self.product_cell.grid(row=0, column=1, padx=4, pady=8, sticky="ew")
        self.qty_cell.grid(row=0, column=2, padx=4, pady=8)
        self.weight_label.grid(row=0, column=3, padx=4, pady=8, sticky="e")
        self.price_label.grid(row=0, column=4, padx=4, pady=8, sticky="e")
        self.sum_label.grid(row=0, column=5, padx=4, pady=8, sticky="e")
        self.delete_button.grid(row=0, column=6, padx=(4, 12), pady=8)
        self.number_label.configure(text=str(index + 1))

    def destroy(self) -> None:
        for widget in (self.number_label, self.sweet_label, self.product_cell,
                       self.qty_cell, self.weight_label, self.price_label,
                       self.sum_label, self.delete_button, self.frame):
            widget.destroy()

    def remove(self) -> None:
        # удаляем следующим тиком: кнопка живёт внутри удаляемой строки,
        # и мгновенное удаление ломает обработку текущего клика
        try:
            self.frame.after(10, lambda: self.app.remove_row(self))
        except Exception:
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
        self.recalculate()
        self.app.update_total()

    def _on_qty_changed(self, *_args) -> None:
        self.recalculate()
        self.app.update_total()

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

        # иконка сладости следует за названием товара
        sweet = load_sweet_icon(sweet_icon_for(self.product_var.get()), 30)
        if sweet is not None:
            self.sweet_label.configure(image=sweet)
            self.sweet_label.image = sweet   # от сборки мусора


# --------------------------------------------------------------------------
# ИСТОРИЯ (окно со списком накладных по дням)
# --------------------------------------------------------------------------

class HistoryWindow(ctk.CTkToplevel):
    """Все накладные по дням: найти старую заявку и распечатать её."""

    def __init__(self, master) -> None:
        super().__init__(master, fg_color=COLOR_BG)
        self._items: List[object] = []  # виджеты текущего списка (для очистки)
        self._drag = (0, 0)
        self._drag_last = None
        self._native_drag = False

        self.title("История накладных")
        try:
            self.overrideredirect(True)      # без системной шапки — своя
        except Exception:
            pass
        _install_window_features(self, taskbar=False)
        try:
            self.protocol("WM_DELETE_WINDOW", self._close)
            self.bind("<Escape>", lambda _e: self._close(), add=True)
            self.bind("<Alt-F4>", lambda _e: self._close(), add=True)
        except Exception:
            pass
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        # размер фиксированный, с запасом до края рабочей области
        try:
            x0, y0, avail_w, avail_h = master._work_area()
            avail_w = self._reverse_window_scaling(avail_w)
            avail_h = self._reverse_window_scaling(avail_h)
            x0 = self._reverse_window_scaling(x0)
            y0 = self._reverse_window_scaling(y0)
        except Exception:
            x0 = y0 = 0
            avail_w, avail_h = 1280, 800
        w = min(1020, max(780, int(avail_w) - 40))
        h = min(660, max(520, int(avail_h) - 40))
        try:
            x = master.winfo_rootx() + (master.winfo_width() - w) // 2
            y = master.winfo_rooty() + (master.winfo_height() - h) // 2
            x = int(min(max(x, x0 + 8), x0 + avail_w - w - 8))
            y = int(min(max(y, y0 + 8), y0 + avail_h - h - 8))
            self.geometry(f"{w}x{h}+{x}+{y}")
        except Exception:
            self.geometry(f"{w}x{h}+80+80")

        # верхняя панель — в стиле главного окна
        bar = ctk.CTkFrame(self, height=DS.BAR_H, corner_radius=0, border_width=0)
        bar.grid(row=0, column=0, sticky="ew")
        bg = bar_background()
        if bg is not None:
            try:
                bg_label = ctk.CTkLabel(bar, text="", image=bg,
                                        fg_color="transparent")
                bg_label.place(x=0, y=0, relwidth=1, relheight=1)
                bg_label.image = bg
                bg_label.lower()
            except Exception:
                bar.configure(fg_color=BAR_BG)
        else:
            bar.configure(fg_color=BAR_BG)
        ctk.CTkFrame(bar, height=1, fg_color=BAR_BORDER
                     ).place(relx=0, rely=1, relwidth=1, anchor="s")
        logo = load_logo_image(40)
        if logo is not None:
            ctk.CTkLabel(bar, text="", image=logo, width=40, height=40,
                         fg_color="transparent").grid(row=0, column=0,
                                                      padx=(18, 12), pady=18)
        titles = ctk.CTkFrame(bar, fg_color="transparent")
        titles.grid(row=0, column=1, sticky="w", pady=12)
        ctk.CTkLabel(titles, text="История накладных",
                     font=font(20, True, head=True), text_color=BAR_TEXT,
                     anchor="w").pack(anchor="w")
        ctk.CTkLabel(titles,
                     text="Все накладные по дням · найдите и распечатайте",
                     font=font(13), text_color=BAR_TEXT2,
                     anchor="w").pack(anchor="w")
        bar.grid_columnconfigure(1, weight=1)

        self.refresh_btn = BarButton(bar, text="Обновить список", icon="refresh",
                                     width=195, command=self.rebuild)
        self.refresh_btn.grid(row=0, column=2, padx=8, pady=17)
        self.close_btn = BarButton(bar, icon="cross", width=52, command=self._close)
        self.close_btn.grid(row=0, column=3, padx=(8, 16), pady=17)
        # красный hover только у закрытия
        self.close_btn._hover_fg = ("#C24040", "#C24040")
        self.close_btn._press_fg = ("#A52F2F", "#A52F2F")
        self._bind_drag(bar)

        # поиск
        search_row = ctk.CTkFrame(self, fg_color="transparent")
        search_row.grid(row=1, column=0, sticky="ew", padx=20, pady=(12, 4))
        search_row.grid_columnconfigure(0, weight=1)
        self.search_var = ctk.StringVar(master=self, value="")
        self.search_var.trace_add("write", lambda *_args: self.rebuild())
        app_entry(search_row, self.search_var,
                  placeholder="Поиск по магазину, товару, дате или номеру",
                  height=46).grid(row=0, column=0, sticky="ew")
        self.count_label = ctk.CTkLabel(search_row, text="", width=150,
                                        font=font(DS.SIZE_SMALL),
                                        text_color=COLOR_MUTED, anchor="e")
        self.count_label.grid(row=0, column=1, padx=(12, 0))

        self.list_frame = ctk.CTkScrollableFrame(self, fg_color=COLOR_INSET,
                                                 corner_radius=DS.R_CARD,
                                                 border_width=1,
                                                 border_color=COLOR_BORDER)
        self.list_frame.grid(row=2, column=0, sticky="nsew", padx=20, pady=(4, 18))
        self.list_frame.grid_columnconfigure(0, weight=1)

        self.rebuild()
        fade_in(self)

    # --- окно ---------------------------------------------------------------

    def _bind_drag(self, widget) -> None:
        """Тянем окно за панель; кнопки остаются кнопками."""
        if isinstance(widget, BarButton):
            return
        widget.bind("<Button-1>", self._start_move, add=True)
        widget.bind("<B1-Motion>", self._on_move, add=True)
        for child in widget.winfo_children():
            self._bind_drag(child)

    def _start_move(self, event) -> None:
        now = time.monotonic()
        x, y = event.x_root, event.y_root
        last = self._drag_last
        self._drag_last = (now, x, y)
        if (last is not None and now - last[0] <= 0.4
                and abs(x - last[1]) <= 8 and abs(y - last[2]) <= 8):
            self._drag_last = None   # двойной клик по шапке истории — без действий
            return
        self._native_drag = False
        self._drag = (x - self.winfo_x(), y - self.winfo_y())

    def _on_move(self, event) -> None:
        if self._native_drag:
            return
        if _begin_native_drag(self):
            self._native_drag = True
            return
        x = self._reverse_window_scaling(event.x_root - self._drag[0])
        y = self._reverse_window_scaling(event.y_root - self._drag[1])
        try:
            self.geometry(f"+{int(x)}+{int(y)}")
        except Exception:
            pass

    def _close(self) -> None:
        fade_out(self, done=self.destroy)

    # --- список ------------------------------------------------------------

    def rebuild(self) -> None:
        for widget in self._items:
            widget.destroy()
        self._items.clear()

        query = self.search_var.get().strip().lower()
        records = [r for r in load_history() if self._matches(r, query)]
        try:
            self.count_label.configure(
                text=f"{len(records)} "
                     f"{_plural(len(records), ('запись', 'записи', 'записей'))}")
        except Exception:
            pass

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
        """Поиск по магазину, номеру, товарам, дате и сумме."""
        if not query:
            return True
        if query in str(record.get("buyer", "")).lower():
            return True
        if query in str(record.get("number", "")):
            return True
        for line in record.get("lines") or []:
            if query in str(line.get("name", "")).lower():
                return True
        try:
            total = float(record.get("total", 0) or 0)
        except (TypeError, ValueError):
            total = 0.0
        if query in format_money(total) or query in str(total):
            return True
        date = _record_date(record)
        for text in (date.strftime("%d.%m.%Y"), date.strftime("%Y-%m-%d"),
                     MONTHS_RU[date.month - 1].lower(),
                     WEEKDAYS_RU[date.weekday()].lower()):
            if query in text:
                return True
        return False

    def _add(self, widget):
        self._items.append(widget)
        return widget

    def _add_day_header(self, record: dict, row: int) -> None:
        date = _record_date(record)
        title = (f"{date.day} {MONTHS_RU[date.month - 1]} {date.year}, "
                 f"{WEEKDAYS_RU[date.weekday()]}")
        block = ctk.CTkFrame(self.list_frame, fg_color="transparent")
        self._add(block).grid(row=row, column=0, sticky="ew", padx=10, pady=(16, 0))
        block.grid_columnconfigure(0, weight=1)
        self._add(ctk.CTkLabel(block, text=title,
                               font=font(DS.SIZE_SMALL + 1, True),
                               text_color=COLOR_MUTED, anchor="w",
                               height=34)).grid(row=0, column=0, sticky="ew", pady=(0, 4))
        self._add(ctk.CTkFrame(block, height=1, fg_color=COLOR_BORDER)
                  ).grid(row=1, column=0, sticky="ew")

    def _add_record_row(self, record: dict, row: int) -> None:
        date = _record_date(record)
        number = int(record.get("number", 0) or 0)
        buyer = str(record.get("buyer", ""))
        total = float(record.get("total", 0) or 0)
        weight = record.get("total_weight")
        weight_text = f"  ·  вес {format_weight(weight, suffix=True)}" if weight else ""

        frame = ctk.CTkFrame(self.list_frame, fg_color="transparent")
        self._add(frame).grid(row=row, column=0, sticky="ew", padx=6)
        frame.grid_columnconfigure(1, weight=1)

        self._add(ctk.CTkLabel(frame, text=f"№{number}", width=42, height=26,
                               corner_radius=DS.R_BADGE, fg_color=COLOR_ACCENT_BG,
                               text_color=COLOR_BLUE,
                               font=font(DS.SIZE_SMALL, True))).grid(
            row=0, column=0, padx=(12, 10), pady=11)

        info = ctk.CTkFrame(frame, fg_color="transparent")
        self._add(info).grid(row=0, column=1, sticky="ew", pady=8)
        self._add(ctk.CTkLabel(info, text=buyer, font=font(DS.SIZE_BODY, True),
                               text_color=COLOR_TEXT, anchor="w")).pack(anchor="w")
        self._add(ctk.CTkLabel(
            info,
            text=f"{date.strftime('%H:%M')}  ·  {format_money(total)} руб.{weight_text}",
            font=font(DS.SIZE_SMALL), text_color=COLOR_MUTED, anchor="w")
        ).pack(anchor="w", pady=(2, 0))

        self._add(secondary_button(
            frame, "Открыть", lambda r=record: self._open(r, auto_print=False),
            width=120, height=DS.BTN_H_S, icon="docs",
        )).grid(row=0, column=2, padx=(4, 8), pady=9)

        self._add(soft_button(
            frame, "Печать", lambda r=record: self._open(r, auto_print=True),
            width=120, height=DS.BTN_H_S, icon="printer",
        )).grid(row=0, column=3, padx=(0, 12), pady=9)

        self._add(ctk.CTkFrame(frame, height=1, fg_color=COLOR_BORDER)
                  ).grid(row=1, column=0, columnspan=4, sticky="ew", padx=10)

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

def bar_background():
    """
    Фон панели: мягкий вертикальный градиент + локальное свечение у бренда.
    Одна статичная картинка на всю ширину — без нагрузки при ресайзе.
    """
    try:
        from PIL import Image, ImageDraw, ImageFilter

        def rgb(hex_color):
            value = hex_color.lstrip("#")
            return tuple(int(value[i:i + 2], 16) for i in (0, 2, 4))

        out = []
        for top_hex, bottom_hex, glow_hex in (
                (DS.L_BAR_BG_2, DS.L_BAR_BG, DS.L_BAR_ACCENT),
                (DS.D_BAR_BG_2, DS.D_BAR_BG, DS.D_BAR_ACCENT)):
            w, h = 3000, DS.BAR_H * 2
            img = Image.new("RGBA", (w, h), rgb(bottom_hex) + (255,))
            draw = ImageDraw.Draw(img)
            top, bottom = rgb(top_hex), rgb(bottom_hex)
            for y in range(h):
                t = y / max(h - 1, 1)
                col = tuple(int(top[i] + (bottom[i] - top[i]) * t) for i in range(3))
                draw.line([(0, y), (w, y)], fill=col + (255,))
            glow = Image.new("RGBA", (w, h), (0, 0, 0, 0))
            ImageDraw.Draw(glow).ellipse([60, -h, 420, 2 * h],
                                         fill=rgb(glow_hex) + (46,))
            img = Image.alpha_composite(img, glow.filter(ImageFilter.GaussianBlur(40)))
            out.append(img.resize((w // 2, DS.BAR_H), Image.LANCZOS))
        from customtkinter import CTkImage
        return CTkImage(light_image=out[0], dark_image=out[1],
                        size=(1500, DS.BAR_H))
    except Exception:
        return None


class BarButton(ctk.CTkButton):
    """
    Кнопка верхней панели. Текст — векторный (не запечён в PNG),
    поэтому остаётся чётким при любом масштабе Windows.
    Наведение/нажатие — плавная смена цвета.
    """

    def __init__(self, master, text: str = "", icon: str = None,
                 width: int = 170, height: int = 42, command=None,
                 accent: bool = False, **kwargs):
        for legacy in ("image", "compound", "font", "corner_radius", "fg_color",
                       "hover_color", "text_color", "border_width", "border_color",
                       "hover"):
            kwargs.pop(legacy, None)
        if accent:
            icon_color = ("#FFFFFF", "#FFFFFF")
            fg, fg_hover = BAR_ACCENT, BAR_ACCENT_2
            text_color = ("#FFFFFF", "#FFFFFF")
            border = None
        else:
            icon_color = BAR_TEXT2
            fg, fg_hover = BAR_BG, mix(BAR_ACCENT, BAR_BG, 0.18)
            text_color = BAR_TEXT
            border = BAR_BORDER
        image = load_icon(icon, DS.BAR_ICON, *icon_color) if icon else None
        opts = {"image": image, "compound": "left"} if image else {}
        super().__init__(master, text=text, **opts, width=width, height=height,
                         corner_radius=DS.BAR_RADIUS, fg_color=fg,
                         text_color=text_color, hover=False,
                         border_width=1 if border else 0,
                         border_color=border or fg,
                         font=font(15, True, head=True), command=command)
        self._base_fg = fg
        self._hover_fg = fg_hover
        self._press_fg = shade(fg, 0.85)
        self._pressed = False
        self.bind("<Enter>", lambda _e: self._go("hover"), add=True)
        self.bind("<Leave>", lambda _e: self._go("base"), add=True)
        self.bind("<ButtonPress-1>", self._on_down, add=True)
        self.bind("<ButtonRelease-1>", lambda _e: self._go("hover"), add=True)

    def _go(self, state: str) -> None:
        if self._pressed and state != "base":
            return
        target = {"base": self._base_fg, "hover": self._hover_fg,
                  "press": self._press_fg}[state]
        animate_color(self, "fg_color", target, steps=3, delay=12)

    def _on_down(self, _event=None) -> None:
        self._pressed = True
        animate_color(self, "fg_color", self._press_fg, steps=2, delay=10)
        self.after(120, self._release)

    def _release(self) -> None:
        self._pressed = False

    def set_label(self, text: str) -> None:
        """Смена подписи (текст векторный — остаётся чётким)."""
        if self.cget("text") == text:
            return
        self.configure(text=text)

    def set_width(self, width: int) -> None:
        if self.cget("width") == width:
            return
        self.configure(width=width)


class TitleBar(ctk.CTkFrame):
    """
    Фирменная верхняя панель окна (frameless):
    бренд слева, действия в центре-справа, управление окном справа.
    """

    def __init__(self, app):
        super().__init__(app, height=DS.BAR_H, corner_radius=0, border_width=0)
        self.app = app
        self.grid_columnconfigure(3, weight=1)

        # фон: мягкий градиент + локальное свечение у бренда
        bg = bar_background()
        if bg is not None:
            try:
                self._bg_label = ctk.CTkLabel(self, text="", image=bg,
                                              fg_color="transparent")
                self._bg_label.place(x=0, y=0, relwidth=1, relheight=1)
                self._bg_label.image = bg
                self._bg_label.lower()
            except Exception:
                self.configure(fg_color=BAR_BG)
        else:
            self.configure(fg_color=BAR_BG)
        # тонкая граница снизу
        ctk.CTkFrame(self, height=1, fg_color=BAR_BORDER
                     ).place(relx=0, rely=1, relwidth=1, anchor="s")

        # бренд
        logo = load_logo_image(46)
        if logo is not None:
            ctk.CTkLabel(self, text="", image=logo, width=46, height=46,
                         fg_color="transparent").grid(row=0, column=0,
                                                      padx=(18, 12), pady=15)
        titles = ctk.CTkFrame(self, fg_color="transparent")
        titles.grid(row=0, column=1, pady=12)
        ctk.CTkLabel(titles, text="Накладные «Вкусняшка»",
                     font=font(20, True, head=True), text_color=BAR_TEXT,
                     anchor="w").pack(anchor="w")
        ctk.CTkLabel(titles, text="Пекарня · Система управления накладными",
                     font=font(13), text_color=BAR_TEXT2, anchor="w"
                     ).pack(anchor="w")

        # действия (обработчики — прежние)
        self.history_btn = BarButton(self, text="История", icon="history",
                                     width=150, accent=True,
                                     command=app.open_history)
        self.history_btn.grid(row=0, column=4, padx=(0, 8), pady=17)
        self.refresh_btn = BarButton(self, text="Обновить товары", icon="box",
                                     width=195, command=app.refresh_files)
        self.refresh_btn.grid(row=0, column=5, padx=8, pady=17)
        self.theme_btn = BarButton(self, text="Тёмная тема", icon="palette",
                                   width=175, command=app.toggle_theme)
        self.theme_btn.grid(row=0, column=6, padx=8, pady=17)

        # управление окном
        self.min_btn = BarButton(self, icon="minus", width=52,
                                 command=app.minimize_window)
        self.min_btn.grid(row=0, column=7, padx=(14, 2), pady=17)
        self.max_btn = BarButton(self, icon="maximize", width=52,
                                 command=app.toggle_maximize)
        self.max_btn.grid(row=0, column=8, padx=2, pady=17)
        self.close_btn = BarButton(self, icon="cross", width=52,
                                   command=app.close_app)
        self.close_btn.grid(row=0, column=9, padx=(2, 16), pady=17)
        # красный hover только у закрытия
        self.close_btn._hover_fg = ("#C24040", "#C24040")
        self.close_btn._press_fg = ("#A52F2F", "#A52F2F")

        # перетаскивание — по ЛЮБОМУ месту панели, кроме кнопок:
        # раньше привязки жили на фреймах, а клики попадали на подписи
        # (у Tk родительский фрейм не получает события дочерних виджетов)
        self._bind_drag(self)

        # адаптация: при узком окне (125–150% масштаба) — компактные подписи
        self._fit_job = None
        self._last_width = 0
        self._compact = None
        self.bind("<Configure>", self._on_resize, add=True)
        self.after(200, self._apply_width_mode)

    def _bind_drag(self, widget) -> None:
        """Тянем окно за панель; кнопки остаются кнопками."""
        if isinstance(widget, BarButton):
            return
        widget.bind("<Button-1>", self._start_move, add=True)
        widget.bind("<B1-Motion>", self._on_move, add=True)
        for child in widget.winfo_children():
            self._bind_drag(child)

    def _on_resize(self, _event=None) -> None:
        """Реагируем только на смену ШИРИНЫ — перетаскивание окна не должно
        перестраивать кнопки (это и давало лаги при перетаскивании)."""
        try:
            width = self.winfo_width()
        except Exception:
            return
        if width == self._last_width:
            return
        self._last_width = width
        try:
            if self._fit_job is not None:
                self.after_cancel(self._fit_job)
        except Exception:
            pass
        self._fit_job = self.after(150, self._apply_width_mode)

    def _apply_width_mode(self) -> None:
        """
        Панель обязана помещаться целиком: при малой ширине окна
        подписи кнопок укорачиваются, кнопки сжимаются.
        """
        try:
            logical = self.app._reverse_window_scaling(self.winfo_width())
        except Exception:
            return
        compact = logical < 1120
        if compact == self._compact:
            return          # режим не изменился — ничего не перекрашиваем
        self._compact = compact
        try:
            if compact:
                self.history_btn.set_label("История")
                self.history_btn.set_width(125)
                self.refresh_btn.set_label("Обновить")
                self.refresh_btn.set_width(145)
                self.theme_btn.set_label("Тема")
                self.theme_btn.set_width(120)
            else:
                self.history_btn.set_label("История")
                self.history_btn.set_width(150)
                self.refresh_btn.set_label("Обновить товары")
                self.refresh_btn.set_width(195)
                self.theme_btn.set_width(175)
                self.sync_theme_text()
        except Exception:
            pass

    def _start_move(self, event):
        self.app.start_move(event)

    def _on_move(self, event):
        self.app.do_move(event)

    def sync(self) -> None:
        """Иконка разворачивания и подпись кнопки темы."""
        try:
            img = load_icon("restore" if self.app.maximized else "maximize",
                            DS.BAR_ICON, *BAR_TEXT2)
            self.max_btn.configure(image=img, compound="left" if img else "center")
            self.max_btn.image = img
        except Exception:
            pass
        self.sync_theme_text()

    def sync_theme_text(self) -> None:
        dark = str(self.app.settings.get("theme", "dark")).lower() == "dark"
        try:
            self.theme_btn.configure(text="Светлая тема" if dark else "Тёмная тема")
        except Exception:
            pass



# --------------------------------------------------------------------------
# УПРАВЛЕНИЕ ОКНОМ (frameless: своя шапка, системные функции сохранены)
# --------------------------------------------------------------------------

def _window_hwnd(window):
    """HWND системного окна Windows (0 — не Windows или окно ещё не создано)."""
    if not sys.platform.startswith("win"):
        return 0
    try:
        import ctypes
        hwnd = ctypes.windll.user32.GetParent(window.winfo_id())
        return hwnd or window.winfo_id()
    except Exception:
        return 0


def _begin_native_drag(window) -> bool:
    """
    Нативное перетаскивание Windows: окно двигает сама система —
    плавно, без «лагов» и без перерисовки интерфейса на каждом движении.
    Возвращает False, если системе передать управление не удалось.
    """
    if not sys.platform.startswith("win"):
        return False
    try:
        import ctypes
        hwnd = _window_hwnd(window)
        if not hwnd:
            return False
        user32 = ctypes.windll.user32
        user32.ReleaseCapture()
        # WM_NCLBUTTONDOWN / HTCAPTION — перетаскивание за «шапку» силами Windows
        user32.SendMessageW(hwnd, 0x00A1, 2, 0)
        return True
    except Exception:
        return False


def _win32_minimize(window) -> bool:
    """Сворачивание через Win32 (SW_MINIMIZE). True — система свернула окно."""
    if not sys.platform.startswith("win"):
        return False
    try:
        import ctypes
        hwnd = _window_hwnd(window)
        if not hwnd:
            return False
        ctypes.windll.user32.ShowWindow(hwnd, 6)     # SW_MINIMIZE
        window.after(300, lambda: _ensure_win32_minimized(window))
        return True
    except Exception:
        return False


def _ensure_win32_minimized(window) -> None:
    """Страховка сворачивания: система не свернула окно — сворачиваем сами."""
    try:
        import ctypes
        hwnd = _window_hwnd(window)
        if hwnd and ctypes.windll.user32.IsIconic(hwnd):
            return
    except Exception:
        return
    try:
        if window.winfo_viewable():
            window._frameless_minimize()
    except Exception:
        pass


def _install_window_features(window, taskbar: bool = True) -> None:
    """
    Возвращает frameless-окну системные возможности Windows:
    кнопку в панели задач (для главного окна), Alt+F4, сворачивание.
    Размер окна залочен: WS_THICKFRAME убирается, поэтому мышью окно
    не «расползается» — как на макете, фиксированный размер + «развернуть».
    """
    if not sys.platform.startswith("win"):
        return

    def fix():
        try:
            import ctypes
            hwnd = _window_hwnd(window)
            if not hwnd:
                window.after(200, fix)
                return
            user32 = ctypes.windll.user32
            gwl_style, gwl_exstyle = -16, -20
            ws_thickframe = 0x00040000
            ws_minimizebox = 0x00020000
            ws_maximizebox = 0x00010000
            ws_sysmenu = 0x00080000
            ws_caption = 0x00C00000
            ws_ex_appwindow = 0x00040000
            style = user32.GetWindowLongW(hwnd, gwl_style)
            style &= ~(ws_thickframe | ws_caption)   # залоченный размер, своя шапка
            style |= ws_minimizebox | ws_maximizebox | ws_sysmenu
            user32.SetWindowLongW(hwnd, gwl_style, style)
            if taskbar:
                ex = user32.GetWindowLongW(hwnd, gwl_exstyle)
                user32.SetWindowLongW(hwnd, gwl_exstyle, ex | ws_ex_appwindow)
                window.withdraw()
                window.after(10, window.deiconify)   # обновить панель задач
        except Exception:
            pass

    window.after(50, fix)


class App(ctk.CTk):
    def __init__(self) -> None:
        super().__init__(fg_color=COLOR_BG)
        self.maximized = False
        self._drag = (0, 0)
        self._drag_last = None        # ручная детекция двойного клика по панели
        self._native_drag = False     # перетаскивание уже отдано системе
        self._minimized_toggle = False
        self._restore_geometry = ""
        self._make_frameless()

        self.settings = load_settings()
        ctk.set_appearance_mode(self.settings.get("theme", "dark"))   # по умолчанию — тёмная
        self.products: List[Product] = []
        self.products_by_name: Dict[str, Product] = {}
        self.product_names: List[str] = []
        self.file_buyers: List[str] = []
        self.rows: List[OrderRow] = []
        self.startup_message: Optional[Tuple[str, str, str]] = None

        self._load_catalog(initial=True)
        self._load_buyers(initial=True)

        self.title(APP_TITLE)
        # стартовый размер залочен: ~1450×900 как на макете,
        # мышью окно не меняется — только «развернуть» на весь экран
        self.geometry(self._centered_geometry(*self._default_size()))
        self.minsize(640, 480)    # страховка для крошечных экранов
        self.report_callback_exception = self._on_unhandled_error
        self._set_window_icon()
        load_background(self)

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        self._build_ui()

        self.add_row()
        self.update_total()

        if self.startup_message is None and self._running_from_temp():
            self.startup_message = (
                "Программа запущена из архива",
                "Похоже, программа открыта прямо из архива — все файлы будут "
                "сохраняться во временную папку Windows и пропадут.\n\n"
                "Распакируйте архив в постоянную папку (например, на Рабочий стол) "
                "и запускайте программу оттуда.", "warning",
            )
        self.after(120, self._show_startup_message)

    # --- служебное --------------------------------------------------------

    def _set_window_icon(self) -> None:
        """Иконка окна — logo.ico (внутри .exe или рядом с ним)."""
        for path in (resource_path("logo.ico"), external_path("logo.ico")):
            if os.path.exists(path):
                try:
                    self.iconbitmap(path)
                    return
                except Exception:
                    pass

    def _default_size(self) -> Tuple[int, int]:
        """
        Залоченный размер главного окна: ~1450×900 как на макете,
        но вписывается в рабочую область любого экрана.
        """
        try:
            _x, _y, avail_w, avail_h = self._work_area()
            avail_w = self._reverse_window_scaling(avail_w)
            avail_h = self._reverse_window_scaling(avail_h)
        except Exception:
            avail_w, avail_h = 1280, 800
        width = min(1450, max(940, int(avail_w) - 48))
        height = min(900, max(560, int(avail_h) - 48))
        return width, height

    def _centered_geometry(self, width: int, height: int) -> str:
        """
        Центрирует окно по рабочей области и не даёт ему вылезти за её край.
        ВАЖНО: geometry() у customtkinter сам масштабирует числа (при 125%
        окно растёт), поэтому работаем в «логических» пикселях —
        размеры экрана переводим обратным преобразованием.
        """
        try:
            x0, y0, avail_w, avail_h = self._work_area()
            avail_w = self._reverse_window_scaling(avail_w)
            avail_h = self._reverse_window_scaling(avail_h)
            x0 = self._reverse_window_scaling(x0)
            y0 = self._reverse_window_scaling(y0)
            width = min(width, avail_w - 24)
            height = min(height, avail_h - 32)
            x = int(x0 + max((avail_w - width) // 2, 0))
            y = int(y0 + max((avail_h - height) // 3, 0))
            return f"{int(width)}x{int(height)}+{x}+{y}"
        except Exception:
            return f"{width}x{height}"

    def _valid_restore_geometry(self) -> str:
        """
        Геометрия возврата из «разворота»: прежний размер окна,
        но не вылезает за рабочую область и не меньше минимума.
        """
        try:
            match = re.match(r"^(\d+)x(\d+)([+-]\d+)([+-]\d+)$",
                             self._restore_geometry or "")
            if not match:
                return self._centered_geometry(*self._default_size())
            width = self._reverse_window_scaling(int(match.group(1)))
            height = self._reverse_window_scaling(int(match.group(2)))
            x = self._reverse_window_scaling(int(match.group(3)))
            y = self._reverse_window_scaling(int(match.group(4)))
            x0, y0, avail_w, avail_h = self._work_area()
            avail_w = self._reverse_window_scaling(avail_w)
            avail_h = self._reverse_window_scaling(avail_h)
            x0 = self._reverse_window_scaling(x0)
            y0 = self._reverse_window_scaling(y0)
            width = max(640, min(int(width), int(avail_w) - 16))
            height = max(480, min(int(height), int(avail_h) - 16))
            x = int(min(max(x, x0 + 4), x0 + avail_w - width - 4))
            y = int(min(max(y, y0 + 4), y0 + avail_h - height - 4))
            return f"{width}x{height}+{x}+{y}"
        except Exception:
            return self._centered_geometry(*self._default_size())

    def _on_unhandled_error(self, exc_type, exc_value, _traceback) -> None:
        """Любая неожиданная ошибка не роняет программу."""
        text = f"{exc_type.__name__}: {exc_value}"
        # «bad window path name» — безвредные ошибки жизненного цикла виджетов
        # (обновление интерфейса уже удалило виджет) — тихо пишем в лог
        if "bad window path name" in text:
            self._log_error(text)
            return
        self._log_error(text)
        show_message(self, "Ошибка",
                     "Произошла непредвиденная ошибка, но программа продолжает работать.\n\n"
                     f"{text}\n\nПодробности — в файле errors.log рядом с программой.",
                     kind="error")

    @staticmethod
    def _log_error(text: str) -> None:
        try:
            with open(external_path("errors.log"), "a", encoding="utf-8") as handle:
                handle.write(f"{datetime.now().isoformat(timespec='seconds')}  {text}\n")
        except Exception:
            pass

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
                    "Создан образцовый прайс",
                    f"Рядом с программой не было файла {PRODUCTS_FILE} —\n"
                    f"в папке: {app_folder()}\n\n"
                    "Поэтому создан образцовый прайс с примерами. Если у вас уже есть "
                    f"настоящий {PRODUCTS_FILE} — положите его в эту папку и нажмите "
                    "«Обновить товары».", "info",
                )
            self.products = load_products(path)
        except Exception as error:
            self.products = []
            self.startup_message = (
                "Не удалось прочитать справочник",
                f"Файл: {path}\n\n{error}\n\n"
                "Проверьте, что файл не открыт в Excel и лежит рядом с программой.",
                "error",
            )

        if not self.products and self.startup_message is None:
            self.startup_message = (
                "Список товаров пуст",
                f"В файле {path} не найдено ни одного товара.\n\n"
                "Нужны столбцы «Наименование» и «Цена» (или «Цена коробки»).",
                "warning",
            )

        self.products_by_name = {p.name.lower(): p for p in self.products}
        self.product_names = [p.name for p in self.products]

        if not initial:
            for row in self.rows:
                row.recalculate()
            self.update_total()
            self.status_label.configure(text=self._status_text())
            if self.startup_message:
                self._show_startup_message()
            else:
                notify(self,
                       f"Справочники обновлены: товаров — {len(self.products)}, "
                       f"покупателей — {len(self.file_buyers)}", "success")

    def _status_text(self) -> str:
        return f"Товаров в прайсе: {len(self.products)}  ·  {PRODUCTS_FILE}"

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
        """Подсказки берут список покупателей на лету — обновлять нечего."""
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
        notify(self, f"Покупатель «{name}» добавлен в список", "success")

    def refresh_files(self) -> None:
        """Кнопка «Обновить товары»: перечитывает оба файла Excel."""
        self._load_buyers(initial=True)
        self._load_catalog(initial=False)
        self._refresh_buyer_values()

    def _running_from_temp(self) -> bool:
        """Программа запущена прямо из архива — файлы уйдут во временную папку."""
        try:
            return tempfile.gettempdir().lower() in app_folder().lower()
        except Exception:
            return False

    def open_history(self) -> None:
        HistoryWindow(self)

    # --- управление собственным окном (frameless) ---------------------------

    def _make_frameless(self) -> None:
        """Своя шапка окна вместо системной — в едином стиле интерфейса."""
        try:
            self.overrideredirect(True)
        except Exception:
            pass
        _install_window_features(self)   # Windows: панель задач, Alt+F4, сворачивание
        try:
            self.protocol("WM_DELETE_WINDOW", self.close_app)
            self.bind("<Alt-F4>", lambda _e: self.close_app(), add=True)
            self.bind("<Map>", self._on_map, add=True)
        except Exception:
            pass

    def start_move(self, event) -> None:
        """
        Нажатие на верхнюю панель: готовим перетаскивание.
        Два быстрых клика подряд (вручную — работает и через разные виджеты)
        — разворот окна, как в Windows.
        """
        now = time.monotonic()
        x, y = event.x_root, event.y_root
        last = self._drag_last
        self._drag_last = (now, x, y)
        if (last is not None and now - last[0] <= 0.4
                and abs(x - last[1]) <= 8 and abs(y - last[2]) <= 8):
            self._drag_last = None
            self.toggle_maximize()
            return
        self._native_drag = False
        self._drag = (x - self.winfo_x(), y - self.winfo_y())

    def do_move(self, event) -> None:
        """
        Перетаскивание окна. На Windows оно отдаётся самой системе —
        плавно, без лагов; иначе двигаем геометрией сами.
        """
        if self._native_drag:
            return
        if _begin_native_drag(self):
            self._native_drag = True
            return
        x = self._reverse_window_scaling(event.x_root - self._drag[0])
        y = self._reverse_window_scaling(event.y_root - self._drag[1])
        try:
            self.geometry(f"+{int(x)}+{int(y)}")
        except Exception:
            pass

    def minimize_window(self) -> None:
        """
        Сворачивание в панель задач.
        withdraw() не используется: он прячет кнопку окна из панели задач.
        """
        if sys.platform.startswith("win"):
            if _win32_minimize(self):
                return
            self._frameless_minimize()
            return
        try:
            self.iconify()
        except Exception:
            pass
        try:
            self.after(250, self._ensure_minimized)
        except Exception:
            pass

    def _frameless_minimize(self) -> None:
        """
        Windows молча игнорирует iconify у overrideredirect-окон.
        На время сворачивания отдаём окно системе (кнопка в панели задач
        остаётся), а при возврате снова прячем системную шапку.
        """
        self._minimized_toggle = True
        try:
            self.overrideredirect(False)
            self.iconify()
        except Exception:
            self._minimized_toggle = False

    def _on_map(self, _event=None) -> None:
        """Окно вернулось из панели задач — возвращаем свою шапку."""
        if getattr(self, "_minimized_toggle", False):
            self._minimized_toggle = False
            self.after(30, self._reapply_frameless)

    def _reapply_frameless(self) -> None:
        try:
            self.overrideredirect(True)
        except Exception:
            pass
        _install_window_features(self)

    def _ensure_minimized(self) -> None:
        try:
            if self.winfo_viewable():
                self.withdraw()
        except Exception:
            pass

    def toggle_maximize(self) -> None:
        """
        Разворачивание / восстановление размера.
        Используем геометрию рабочей области — без пересоздания интерфейса
        и без 'скачков': элементы просто растягиваются по правилам сетки.
        """
        try:
            if self.maximized:
                self.geometry(self._valid_restore_geometry())
                self.maximized = False
            else:
                self._restore_geometry = self.geometry()
                x, y, w, h = self._work_area()
                self.geometry(f"{self._reverse_window_scaling(w)}x"
                              f"{self._reverse_window_scaling(h)}+"
                              f"{self._reverse_window_scaling(x)}+"
                              f"{self._reverse_window_scaling(y)}")
                self.maximized = True
        except Exception:
            pass
        try:
            self.title_bar.sync()
        except Exception:
            pass

    def _work_area(self):
        """Рабочая область экрана (без панели задач) в реальных пикселях."""
        try:
            import ctypes

            class RECT(ctypes.Structure):
                _fields_ = [("left", ctypes.c_long), ("top", ctypes.c_long),
                            ("right", ctypes.c_long), ("bottom", ctypes.c_long)]

            rect = RECT()
            ctypes.windll.user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(rect), 0)
            if rect.right > rect.left and rect.bottom > rect.top:
                return rect.left, rect.top, rect.right - rect.left, rect.bottom - rect.top
        except Exception:
            pass
        return 0, 0, self.winfo_screenwidth(), self.winfo_screenheight()

    def close_app(self, _event=None) -> None:
        try:
            self.destroy()
        except Exception:
            pass

    def toggle_theme(self) -> None:
        """
        Светлая ⇄ тёмная тема. Выбор запоминается.
        Виджеты перекрашивает сама библиотека (все цвета — пары
        «светлый/тёмный»), поэтому интерфейс не смещается.
        """
        dark = str(self.settings.get("theme", "dark")).lower() == "dark"
        mode = "light" if dark else "dark"
        self.settings["theme"] = mode
        save_settings(self.settings)
        try:
            ctk.set_appearance_mode("Dark" if mode == "dark" else "Light")
            safe_configure(self, fg_color=COLOR_BG)   # фон окна тоже перекрашиваем
            self.update_idletasks()
        except Exception:
            pass
        self._sync_theme_button()

    def _sync_theme_button(self) -> None:
        try:
            self.title_bar.sync_theme_text()
        except Exception:
            pass

    # --- интерфейс --------------------------------------------------------

    # ==================================================================
    # ГЛАВНЫЙ ЭКРАН — единая поверхность-документ (премиальный минимализм)
    # ==================================================================

    def _build_ui(self) -> None:
        """
        Весь экран — один белый «лист» на молочном фоне.
        Секции разделены тонкими линиями, высота таблицы адаптивная.
        """
        self.title_bar = TitleBar(self)
        self.title_bar.grid(row=0, column=0, sticky="ew")

        self.sheet = ctk.CTkFrame(self, fg_color=COLOR_CARD, corner_radius=DS.R_CARD,
                                  border_width=1, border_color=COLOR_BORDER)
        self.sheet.grid(row=1, column=0, sticky="nsew", padx=DS.GAP, pady=(0, DS.GAP))
        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=1)
        self.sheet.grid_columnconfigure(0, weight=1)
        self.sheet.grid_rowconfigure(5, weight=1)   # строки заказа — гибкие

        self._build_header()        # строка 0
        self._hairline(1)           # разделитель
        self._build_buyer_bar()     # строка 2
        self._hairline(3)           # разделитель
        self._build_order_head()    # строка 4
        self._build_table()         # строка 5 (адаптивная высота)
        self._build_add_bar()       # строка 6
        self._hairline(7)           # разделитель
        self._build_totals_bar()    # строка 8

    def _hairline(self, row: int) -> None:
        """Тонкая линия-разделитель секций."""
        ctk.CTkFrame(self.sheet, height=1, fg_color=COLOR_BORDER
                     ).grid(row=row, column=0, sticky="ew")

    # ------------------------------------------------------------------
    def _build_header(self) -> None:
        """Верхняя полоса документа: дата слева, рабочие действия справа
        (бренд живёт в шапке окна — здесь он не дублируется)."""
        bar = ctk.CTkFrame(self.sheet, fg_color="transparent")
        bar.grid(row=0, column=0, sticky="ew", padx=DS.PAD, pady=12)
        bar.grid_columnconfigure(1, weight=1)
        self.header_bar = bar

        date_box = ctk.CTkFrame(bar, fg_color="transparent")
        date_box.grid(row=0, column=0, sticky="w")
        bare_icon(date_box, "calendar", 18, "#D8A868", "#D8A868"
                  ).grid(row=0, column=0, padx=(2, 8))
        today = datetime.now()
        ctk.CTkLabel(date_box,
                     text=f"{today.day} {MONTHS_RU[today.month - 1]} {today.year}",
                     font=font(DS.SIZE_BODY, True),
                     text_color=COLOR_TEXT).grid(row=0, column=1)

        # действия (История / Обновить / Тема) живут в верхней панели окна
        self._sync_theme_button()

    # ------------------------------------------------------------------
    def _build_buyer_bar(self) -> None:
        """Строка покупателя: подпись, поле с подсказками, добавление."""
        bar = ctk.CTkFrame(self.sheet, fg_color="transparent")
        bar.grid(row=2, column=0, sticky="ew", padx=DS.PAD, pady=12)
        bar.grid_columnconfigure(1, weight=1)
        self.buyer_bar = bar

        ctk.CTkLabel(bar, text="Покупатель", font=font(DS.SIZE_BODY, True),
                     text_color=COLOR_TEXT, width=118, anchor="w").grid(row=0, column=0)

        self.buyer_var = ctk.StringVar(master=self, value="")
        self.buyer_box = app_entry(bar, self.buyer_var,
                                   placeholder="Магазин или ИП — начните печатать",
                                   height=DS.FIELD_H)
        self.buyer_box.grid(row=0, column=1, sticky="ew", padx=(0, 12))
        self.buyer_var.set("")

        # живые подсказки: пишем «ром» — видим «Магазин «Ромашка»»
        self.buyer_suggest = SuggestBox(self.buyer_box, self.buyer_var,
                                        self._buyer_values)

        cream_button(bar, "Новый покупатель", self.add_buyer,
                     width=215, height=DS.FIELD_H, icon="plus").grid(row=0, column=2)

    # ------------------------------------------------------------------
    def _build_order_head(self) -> None:
        """Шапка секции заказа: название, счётчик, статус справа."""
        head = ctk.CTkFrame(self.sheet, fg_color="transparent")
        head.grid(row=4, column=0, sticky="ew", padx=DS.PAD, pady=(12, 8))
        head.grid_columnconfigure(1, weight=1)
        self.order_head = head

        section_header(head, "cart", "Заказ").grid(row=0, column=0, sticky="w")
        self.count_label = badge_label(head, "0 позиций")
        self.count_label.grid(row=0, column=1, sticky="w", padx=14)
        self.status_label = ctk.CTkLabel(head, text=self._status_text(),
                                         font=font(DS.SIZE_SMALL),
                                         text_color=COLOR_MUTED, anchor="e")
        self.status_label.grid(row=0, column=2, sticky="e")

    # ------------------------------------------------------------------
    def _build_table(self) -> None:
        """Таблица заказа: шапка колонок закреплена, строки прокручиваются."""
        wrap = ctk.CTkFrame(self.sheet, fg_color="transparent")
        wrap.grid(row=5, column=0, sticky="nsew", padx=DS.PAD, pady=(0, 2))
        wrap.grid_columnconfigure(0, weight=1)
        wrap.grid_rowconfigure(1, weight=1)
        self.table_wrap = wrap

        header_line = ctk.CTkFrame(wrap, fg_color=COLOR_HEADER,
                                   corner_radius=DS.R_FIELD)
        header_line.grid(row=0, column=0, sticky="ew", pady=(0, 4))
        header_line.grid_columnconfigure(1, weight=1)
        # ширины и отступы повторяют строки заказа — колонки не «разъезжаются»
        columns = (
            ("№", 0, "center", 34, (14, 6), None),
            ("Товар", 1, "w", None, 6, "ew"),
            ("Кол-во", 2, "center", 150, 6, None),
            ("Вес 1 шт", 3, "e", W_WEIGHT, 6, "e"),
            ("Цена", 4, "e", W_PRICE, 6, "e"),
            ("Сумма", 5, "e", W_SUM, 6, "e"),
            ("", 6, "center", W_DEL, (6, 14), None),
        )
        for text, column, anchor, width, padx, sticky in columns:
            ctk.CTkLabel(header_line, text=text, font=font(DS.SIZE_SMALL, True),
                         text_color=COLOR_MUTED, anchor=anchor,
                         width=width or 0).grid(row=0, column=column, padx=padx,
                                                pady=11, sticky=sticky)
        self.cols_band = header_line

        self.rows_frame = ctk.CTkScrollableFrame(wrap, fg_color="transparent",
                                                 scrollbar_button_color=COLOR_BORDER,
                                                 scrollbar_button_hover_color=COLOR_MUTED)
        self.rows_frame.grid(row=1, column=0, sticky="nsew")
        self.rows_frame.grid_columnconfigure(0, weight=1)

    # ------------------------------------------------------------------
    def _build_add_bar(self) -> None:
        """Полоса добавления: действие слева, подсказка справа."""
        bar = ctk.CTkFrame(self.sheet, fg_color="transparent")
        bar.grid(row=6, column=0, sticky="ew", padx=DS.PAD, pady=(6, 12))
        bar.grid_columnconfigure(1, weight=1)
        self.add_bar = bar

        soft_button(bar, "Добавить товар", lambda: self.add_row(focus=True),
                    width=225, height=DS.BTN_H_S, icon="plus").grid(row=0, column=0)
        ctk.CTkLabel(bar, text="Enter в строке — добавить следующую",
                     font=font(DS.SIZE_SMALL), text_color=COLOR_MUTED,
                     anchor="e").grid(row=0, column=1, sticky="e")

    # ------------------------------------------------------------------
    def _build_totals_bar(self) -> None:
        """Итоги — часть интерфейса: сумма — главное число, вес — вторичен.
        Ширины подобраны так, чтобы блок помещался и при масштабе 150%."""
        bar = ctk.CTkFrame(self.sheet, fg_color="transparent")
        bar.grid(row=8, column=0, sticky="ew", padx=DS.PAD, pady=12)
        bar.grid_columnconfigure(2, weight=1)
        self.totals_bar = bar

        total_box = ctk.CTkFrame(bar, fg_color="transparent")
        total_box.grid(row=0, column=0, sticky="w")
        ctk.CTkLabel(total_box, text="ИТОГО", font=font(12, True),
                     text_color=COLOR_MUTED).grid(row=0, column=0, sticky="w")
        self.total_label = ctk.CTkLabel(total_box, text="0,00 руб.",
                                        font=font(28, True, head=True),
                                        text_color=COLOR_TEXT)
        self.total_label.grid(row=0, column=1, padx=10)

        ctk.CTkFrame(bar, width=1, height=42, fg_color=COLOR_BORDER
                     ).grid(row=0, column=1, padx=12, sticky="ns")

        weight_box = ctk.CTkFrame(bar, fg_color="transparent")
        weight_box.grid(row=0, column=2, sticky="w")
        ctk.CTkLabel(weight_box, text="ВЕС ЗАКАЗА", font=font(12, True),
                     text_color=COLOR_MUTED).grid(row=0, column=0, sticky="w")
        self.weight_label = ctk.CTkLabel(weight_box, text="—",
                                         font=font(18, True, head=True),
                                         text_color=COLOR_TEXT)
        self.weight_label.grid(row=0, column=1, padx=10)

        secondary_button(bar, "Очистить", self.clear_order,
                         width=140, height=DS.BTN_H, icon="refresh").grid(
            row=0, column=3, padx=(0, 10))
        primary_button(bar, "Сформировать накладную", self.create_invoice,
                       width=320, height=DS.BTN_H, icon="check").grid(row=0, column=4)

    # Размер окна залочен (как на макете): высота НЕ подгоняется под строки —
    # лишние позиции просто прокручиваются внутри списка.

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
        try:
            # мягкая «вспышка» — строка проявляется, а не появляется рывком
            row.frame.configure(fg_color=COLOR_ACCENT_BG)
            animate_color(row.frame, "fg_color", row._base_bg, steps=5, delay=40)
        except Exception:
            pass
        self.after(30, self._scroll_to_bottom)   # новая строка должна быть видна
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
        total_text = f"{format_money(total)} руб."
        try:
            total_changed = self.total_label.cget("text") != total_text
        except Exception:
            total_changed = False
        self.total_label.configure(text=total_text)
        if total_changed:
            self._flash(self.total_label)

        count = sum(1 for row in self.rows if not row.is_empty())
        count_text = f"{count} {_plural(count, ('позиция', 'позиции', 'позиций'))}"
        try:
            count_changed = self.count_label.cget("text") != count_text
        except Exception:
            count_changed = False
        try:
            self.count_label.configure(text=count_text)
            if count_changed:
                self._pulse(self.count_label)
        except Exception:
            pass

        weights = [row.line_weight for row in self.rows if row.line_weight is not None]
        if weights:
            self.weight_label.configure(text=format_weight(round(sum(weights), 3), True),
                                        text_color=COLOR_TEXT)
        else:
            self.weight_label.configure(text="—", text_color=COLOR_MUTED)

    @staticmethod
    def _flash(label) -> None:
        """Коротко «вспыхивает» синим — видно, что сумма изменилась."""
        try:
            label.configure(text_color=COLOR_BLUE)
            label.after(280, lambda: safe_configure(label, text_color=COLOR_TEXT))
        except Exception:
            pass

    @staticmethod
    def _pulse(badge) -> None:
        """Счётчик позиций мягко перекрашивается — заметно живое место."""
        try:
            badge.configure(fg_color=COLOR_BLUE, text_color="#FFFFFF")
            badge.after(240, lambda: safe_configure(badge, fg_color=COLOR_WARM_BG,
                                                    text_color=COLOR_WARM))
        except Exception:
            pass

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

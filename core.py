# -*- coding: utf-8 -*-
"""
core.py — бизнес-логика «Накладные Вкусняшка».

Файл перенесён из app.py БЕЗ изменений логики (миграция на PySide):
справочники xlsx, расчёт заказа, накладная HTML, история по дням,
форматирование чисел и путей. UI живёт отдельно (widgets/pages/main_window).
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

from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

# НАСТРОЙКИ, КОТОРЫЕ МОЖНО МЕНЯТЬ
# --------------------------------------------------------------------------

APP_TITLE = "Накладные «Вкусняшка»"
SUPPLIER_NAME = 'ИП Калоян Лена Вараздатовна Ватцап "Вкусняшка"'

PRODUCTS_FILE = "products.xlsx"        # справочник товаров (рядом с .exe)
BUYERS_FILE = "buyers.xlsx"            # справочник покупателей (рядом с .exe)
STARTER_DIR = "Начальные данные"       # фабричные справочники в архиве программы
SETTINGS_FILE = "settings.json"        # номер накладной + добавленные покупатели
INVOICES_DIR = "Накладные"             # куда складывать готовые накладные (история)

# --------------------------------------------------------------------------
# ОФОРМЛЕНИЕ (светлая тема, крупные шрифты)
# --------------------------------------------------------------------------


NBSP = " "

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


def in_temp_folder() -> bool:
    """True — программа запущена прямо из архива (из временной папки).

    Тогда все данные сохраняются во временную папку Windows и пропадают."""
    import tempfile
    folder = os.path.realpath(app_folder())
    bases = {tempfile.gettempdir(),
             os.environ.get("TEMP", ""), os.environ.get("TMP", "")}
    return any(base and folder.startswith(os.path.realpath(base))
               for base in bases)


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


def _open_workbook(path: str):
    """Открывает Excel-файл. Если файла нет или он битый — None, без исключений.

    Программа может быть запущена прямо из архива (WinRAR) — файлов рядом
    может не быть; падать в такой ситуации нельзя."""
    try:
        return load_workbook(path, read_only=True, data_only=True)
    except (OSError, ValueError, KeyError, BadZipFile):
        return None


def load_products(path: str) -> List[Product]:
    """Читает справочник товаров из Excel. Вызывается один раз при запуске."""
    workbook = _open_workbook(path)
    if workbook is None:
        return []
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
    workbook = _open_workbook(path)
    if workbook is None:
        return []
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

def _catalog_columns(sheet) -> Tuple[int, int, int, Optional[int], Optional[int]]:
    """Шапка справочника товаров.

    Возвращает (первая строка данных, колонка названия, цена коробки,
    вес, цена за 1 кг) — индексы с нуля."""
    all_rows = [row for row in sheet.iter_rows(values_only=True) if row is not None]
    name_col = price_col = weight_col = None
    data_start = 0
    for index in range(min(len(all_rows), 12)):
        found_name, found_price, found_weight, has_header = _detect_columns(all_rows[index])
        if has_header:
            name_col, price_col, weight_col = found_name, found_price, found_weight
            data_start = index + 1
            break
    per_kg_col = None
    if data_start:
        header = all_rows[data_start - 1]
        for index, value in enumerate(header):
            text = str(value).strip().lower() if value is not None else ""
            if "цена" in text and "кг" in text:
                per_kg_col = index
                break
    return data_start, name_col or 0, price_col if price_col is not None else 1, weight_col, per_kg_col


def save_product_price(path: str, name: str, weight: float, price: float) -> bool:
    """Обновляет вес и цену товара прямо в products.xlsx.

    Структура файла сохраняется: меняются только ячейки найденного товара
    (вес, цена коробки и цена за 1 кг — пересчитывается)."""
    try:
        workbook = load_workbook(path)
    except (OSError, ValueError, KeyError, BadZipFile):
        return False
    try:
        sheet = workbook.active
        data_start, name_col, price_col, weight_col, per_kg_col = _catalog_columns(sheet)
        target = " ".join(str(name).split()).lower()
        for row_index in range(data_start + 1, sheet.max_row + 1):
            raw = sheet.cell(row=row_index, column=name_col + 1).value
            if raw is None or " ".join(str(raw).split()).lower() != target:
                continue
            if weight_col is not None:
                sheet.cell(row=row_index, column=weight_col + 1).value = (
                    weight if weight > 0 else None)
            sheet.cell(row=row_index, column=price_col + 1).value = price
            if per_kg_col is not None:
                sheet.cell(row=row_index, column=per_kg_col + 1).value = (
                    round(price / weight, 2) if weight > 0 else None)
            workbook.save(path)
            return True
        return False
    finally:
        workbook.close()


def _buyers_name_col(sheet) -> int:
    """Колонка с названием магазина в buyers.xlsx (как в load_buyers)."""
    first_row = next(sheet.iter_rows(values_only=True), None)
    keys = ("покупатель", "магазин", "контрагент", "покуп", "buyer", "name", "ип")
    for index, value in enumerate(first_row or []):
        text = str(value).strip().lower() if value is not None else ""
        if text and any(key in text for key in keys):
            return index
    return 0


def load_buyers_full(path: str) -> List[Tuple[str, str, str]]:
    """Справочник покупателей целиком: (имя, телефон, дни).

    Имя уходит в накладную, телефоны и дни — только для списка в программе."""
    workbook = _open_workbook(path)
    if workbook is None:
        return []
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

        result: List[Tuple[str, str, str]] = []
        seen = set()
        for row in data_rows:
            values = list(row or [])
            name = (str(values[name_col]).strip()
                    if name_col < len(values) and values[name_col] is not None else "")
            if not name or name in seen:
                continue
            seen.add(name)
            def cell(offset: int) -> str:
                col = name_col + offset
                return (str(values[col]).strip()
                        if col < len(values) and values[col] is not None else "")
            result.append((name, cell(1), cell(2)))
        return result
    except Exception:
        return []


def add_buyer_row(path: str, name: str) -> bool:
    """Добавляет покупателя в buyers.xlsx (если такого ещё нет)."""
    clean = " ".join(str(name).split())
    if not clean:
        return False
    try:
        workbook = load_workbook(path)
    except (OSError, ValueError, KeyError, BadZipFile):
        return False
    try:
        sheet = workbook.active
        name_col = _buyers_name_col(sheet)
        for row_index in range(1, sheet.max_row + 1):
            raw = sheet.cell(row=row_index, column=name_col + 1).value
            if raw is not None and " ".join(str(raw).split()).lower() == clean.lower():
                return True  # уже есть
        sheet.cell(row=sheet.max_row + 1, column=name_col + 1).value = clean
        workbook.save(path)
        return True
    finally:
        workbook.close()


def rename_buyer_row(path: str, old_name: str, new_name: str) -> bool:
    """Переименовывает покупателя в buyers.xlsx."""
    clean = " ".join(str(new_name).split())
    if not clean:
        return False
    try:
        workbook = load_workbook(path)
    except (OSError, ValueError, KeyError, BadZipFile):
        return False
    try:
        sheet = workbook.active
        name_col = _buyers_name_col(sheet)
        target = " ".join(str(old_name).split()).lower()
        for row_index in range(1, sheet.max_row + 1):
            raw = sheet.cell(row=row_index, column=name_col + 1).value
            if raw is not None and " ".join(str(raw).split()).lower() == target:
                sheet.cell(row=row_index, column=name_col + 1).value = clean
                workbook.save(path)
                return True
        return False
    finally:
        workbook.close()


def delete_buyer_row(path: str, name: str) -> bool:
    """Удаляет покупателя из buyers.xlsx."""
    try:
        workbook = load_workbook(path)
    except (OSError, ValueError, KeyError, BadZipFile):
        return False
    try:
        sheet = workbook.active
        name_col = _buyers_name_col(sheet)
        target = " ".join(str(name).split()).lower()
        for row_index in range(1, sheet.max_row + 1):
            raw = sheet.cell(row=row_index, column=name_col + 1).value
            if raw is not None and " ".join(str(raw).split()).lower() == target:
                sheet.delete_rows(row_index)
                workbook.save(path)
                return True
        return False
    finally:
        workbook.close()


BACKUPS_DIR = "Backups"


def backup_folder() -> str:
    return os.path.join(app_folder(), BACKUPS_DIR)


def make_backup() -> Optional[str]:
    """Zip-копия всех данных: товары, покупатели, настройки, история.

    Файл кладётся в папку Backups рядом с программой. None — не получилось."""
    stamp = datetime.now().strftime("%Y-%m-%d_%H%M%S")
    path = os.path.join(backup_folder(), f"Резервная_копия_{stamp}.zip")
    try:
        os.makedirs(backup_folder(), exist_ok=True)
        with ZipFile(path, "w", ZIP_DEFLATED) as archive:
            for name in (PRODUCTS_FILE, BUYERS_FILE, SETTINGS_FILE):
                full = external_path(name)
                if os.path.exists(full):
                    archive.write(full, name)
            history = history_folder()
            if os.path.isdir(history):
                for name in sorted(os.listdir(history)):
                    full = os.path.join(history, name)
                    if os.path.isfile(full):
                        archive.write(full, os.path.join("Накладные", name))
        return path
    except Exception:
        return None


def restore_data_file(name: str) -> bool:
    """Восстанавливает один файл данных: сначала из свежей резервной копии,
    а если её нет — из начальных данных (папка «Начальные данные»).

    True — восстановлено. Нужно, когда файл пропал из папки программы."""
    backup = latest_backup()
    if backup is not None:
        try:
            with ZipFile(backup) as archive:
                if name in archive.namelist():
                    with open(external_path(name), "wb") as dst:
                        dst.write(archive.read(name))
                    return True
        except Exception:
            pass  # копия повреждена — пробуем начальные данные
    starter = os.path.join(app_folder(), STARTER_DIR, name)
    if os.path.exists(starter):
        try:
            with open(starter, "rb") as src, open(external_path(name), "wb") as dst:
                dst.write(src.read())
            return True
        except Exception:
            return False
    return False


def latest_backup() -> Optional[str]:
    """Путь к самой свежей резервной копии (или None)."""
    folder = backup_folder()
    if not os.path.isdir(folder):
        return None
    zips = [os.path.join(folder, name) for name in os.listdir(folder)
            if name.endswith(".zip")]
    return max(zips, key=os.path.getmtime) if zips else None


def restore_backup(path: Optional[str] = None) -> Optional[str]:
    """Распаковывает копию обратно. Возвращает путь к копии или None.

    Восстанавливает товары, покупателей, настройки и историю."""
    source = path or latest_backup()
    if not source or not os.path.exists(source):
        return None
    try:
        with ZipFile(source) as archive:
            for name in archive.namelist():
                parts = name.replace("\\", "/").split("/")
                if parts[-1] == "":
                    continue
                # допускаем только известные файлы и папку истории
                if len(parts) == 1:
                    if parts[0] not in (PRODUCTS_FILE, BUYERS_FILE, SETTINGS_FILE):
                        continue
                elif len(parts) == 2 and parts[0] == "Накладные":
                    pass
                else:
                    continue
                target = os.path.join(app_folder(), *parts)
                os.makedirs(os.path.dirname(target), exist_ok=True)
                with archive.open(name) as src_file, open(target, "wb") as dst_file:
                    dst_file.write(src_file.read())
        return source
    except Exception:
        return None


def auto_backup() -> None:
    """Раз в сутки сам делает копию при запуске (молча, в фоне)."""
    try:
        stamp = datetime.now().strftime("%Y-%m-%d")
        folder = backup_folder()
        if os.path.isdir(folder) and any(
                name.startswith(f"Резервная_копия_{stamp}")
                for name in os.listdir(folder)):
            return
        make_backup()
    except Exception:
        pass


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
        if has_weight:
            kg = line.get("weight") or 0
            price_kg = (format_money(round(line["sum"] / kg, 2), nbsp=True)
                        if kg > 0 else "—")
            rows_html.append(
                "<tr>"
                f'<td class="num">{index}</td>'
                f'<td class="name">{escape(line["name"])}</td>'
                f'<td class="weight">{format_weight(line.get("weight"), suffix=True)}</td>'
                f'<td class="qty">{format_qty(line["qty"])}</td>'
                f'<td class="price">{price_kg}</td>'
                f'<td class="sum">{format_money(line["sum"], nbsp=True)}</td>'
                "</tr>"
            )
        else:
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

    if has_weight:
        head_cells = ("          <th>№</th>\n"
                      "          <th>Товар</th>\n"
                      "          <th>Кол-во кг</th>\n"
                      "          <th>Кол-во коробок</th>\n"
                      "          <th>Цена за 1 кг</th>\n"
                      "          <th>Сумма, руб.</th>")
    else:
        head_cells = ("          <th>№</th>\n"
                      "          <th>Товар</th>\n"
                      "          <th>Кол-во коробок</th>\n"
                      "          <th>Цена за коробку, руб.</th>\n"
                      "          <th>Сумма, руб.</th>")
    weight_total = ""
    if has_weight:
        weight_total = (
            "\n        <tr class=\"total\">"
            "\n          <td colspan=\"2\" class=\"label\">Общий вес:</td>"
            f"\n          <td class=\"value\">{format_weight(total_weight, suffix=True)}</td>"
            "\n          <td colspan=\"3\"></td>"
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
{head_cells}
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


def build_day_summary_html(date: datetime, rows: List[Tuple[str, float]]) -> str:
    """HTML «Итог за день»: сколько коробок каждого товара уехало за день.

    rows = [('Название', коробки), ...] — строго по порядку прайса.
    """
    date_short = date.strftime("%d.%m.%Y")
    date_long = f"«{date.day:02d}» {MONTHS_RU[date.month - 1]} {date.year} г."
    rows_html = []
    total_boxes = 0.0
    for index, (name, qty) in enumerate(rows, start=1):
        total_boxes += qty
        rows_html.append(
            "<tr>"
            f'<td class="num">{index}</td>'
            f'<td class="name">{escape(name)}</td>'
            f'<td class="qty">{format_qty(qty)}</td>'
            "</tr>")
    body = "\n        ".join(rows_html)
    if not body:
        body = '<tr><td class="name" colspan="3">За этот день накладных нет.</td></tr>'
    total_cell = format_qty(total_boxes) if rows else "—"
    return f"""<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="utf-8">
<title>Итог за день {date_short}</title>
<style>{INVOICE_CSS}</style>
</head>
<body>
  <div class="toolbar no-print">
    <button onclick="window.print()">Распечатать итог</button>
    <span class="hint">Печать: А4, поля «По умолчанию».</span>
  </div>

  <div class="half">
    <div class="content">
    <h1>Итог за день</h1>
    <div class="subtitle\">{date_long}</div>

    <table class="goods">
      <thead>
        <tr>
          <th>№</th>
          <th>Товар</th>
          <th>Кол-во коробок</th>
        </tr>
      </thead>
      <tbody>
        {body}
      </tbody>
      <tfoot>
        <tr class="total">
          <td colspan="2" class="label">Итого коробок:</td>
          <td class="value">{total_cell}</td>
        </tr>
      </tfoot>
    </table>
    </div>
  </div>
</body>
</html>{FIT_SCRIPT}"""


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


def day_totals(day_key: str) -> List[Tuple[str, float]]:
    """Коробки по каждому товару за день (day_key = 'ГГГГ-ММ-ДД').

    Строго по порядку прайса; товары не из прайса — в конце по алфавиту."""
    catalog = load_products(external_path(PRODUCTS_FILE))
    rank = {p.name.strip().lower(): i for i, p in enumerate(catalog)}
    totals: dict = {}
    for record in load_history():
        if str(record.get("created", ""))[:10] != day_key:
            continue
        for line in record.get("lines") or []:
            name = str(line.get("name", "")).strip()
            if not name:
                continue
            try:
                qty = float(line.get("qty") or 0)
            except (TypeError, ValueError):
                continue
            if qty <= 0:
                continue
            key = name.lower()
            known = totals.get(key)
            totals[key] = (name, (known[1] if known else 0.0) + qty)
    rows = list(totals.values())
    rows.sort(key=lambda item: (rank.get(item[0].strip().lower(), 10 ** 9),
                                item[0].lower()))
    return rows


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



# ==========================================================================
# ДОБАВЛЕНО ПРИ МИГРАЦИИ НА PYSIDE (поведение прежнее, логика не менялась)
# ==========================================================================

def resolve_product(products: List[Product], text: str) -> Optional[Product]:
    """Находит товар по тексту (точное совпадение или единственное похожее)."""
    text = " ".join((text or "").split())
    if not text:
        return None
    by_name = {p.name.lower(): p for p in products}
    exact = by_name.get(text.lower())
    if exact is not None:
        return exact
    matches = [p for p in products if text.lower() in p.name.lower()]
    return matches[0] if len(matches) == 1 else None


def history_matches(record: dict, query: str) -> bool:
    """Поиск по истории: магазин, номер, товары, дата и сумма (как в v2.3.0)."""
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


def today_stats(records: List[dict], stock: int,
                now: Optional[datetime] = None) -> dict:
    """Статистика для карточек: заказы/выручка сегодня и дельта ко вчера."""
    now = now or datetime.now()
    today = now.date()
    yesterday = today.fromordinal(today.toordinal() - 1)

    def _sum(day):
        day_records = [r for r in records if _record_date(r).date() == day]
        revenue = 0.0
        for record in day_records:
            try:
                revenue += float(record.get("total", 0) or 0)
            except (TypeError, ValueError):
                pass
        return len(day_records), round(revenue, 2)

    orders_today, revenue_today = _sum(today)
    orders_yday, revenue_yday = _sum(yesterday)
    orders_delta = orders_today - orders_yday
    if revenue_yday > 0:
        revenue_delta_pct = round((revenue_today - revenue_yday) / revenue_yday * 100)
    elif revenue_today > 0:
        revenue_delta_pct = 100
    else:
        revenue_delta_pct = None
    return {
        "orders": orders_today,
        "orders_delta": orders_delta,
        "revenue": revenue_today,
        "revenue_delta_pct": revenue_delta_pct,
        "stock": stock,
    }

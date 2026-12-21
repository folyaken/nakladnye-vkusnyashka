# -*- coding: utf-8 -*-
"""
Печать накладной напрямую из программы — без браузера.

Рисует тот же бланк, что и core.build_invoice_html (А4, верхняя половина
листа с линией отреза), средствами QPainter.

Все координаты внутри бланка — миллиметры; вызывающий код передаёт
масштаб «пикселей на миллиметр» (m): для принтера m = dpi/25.4,
для изображения m = ширина_в_пикселях / 210. Шрифты задаются в пунктах
и переводятся в пиксели явно (pt * 0.35278 * m) — так размер на бумаге
не зависит от dpi устройства.

Публичное:
    save_pdf(path, number, date, buyer, lines, total, total_weight) -> bool
    print_invoice(parent, number, date, buyer, lines, total, total_weight) -> bool
    draw_invoice(painter, m, number, date, buyer, lines, total, total_weight)
"""
from __future__ import annotations

from datetime import datetime
from typing import List, Optional

from PySide6.QtCore import QMarginsF, Qt
from PySide6.QtGui import (QColor, QFont, QFontMetricsF, QPageLayout,
                           QPageSize, QPainter, QPen)
from PySide6.QtPrintSupport import QPrintDialog, QPrinter

import core

# --- геометрия бланка (мм), повторяет INVOICE_CSS -------------------------

FORM_W = 190.0                          # .half
FORM_H = 138.0
PAD_X, PAD_T, PAD_B = 4.0, 3.0, 2.0    # padding .half
CUTLINE_Y = FORM_H + 4.0                # .cutline bottom: -4mm
BLACK = QColor(0, 0, 0)
GREY = QColor(0x99, 0x99, 0x99)
HEAD_BG = QColor(0xEC, 0xEC, 0xEC)

SERIF = "Times New Roman"
SANS = "Arial"

PT = 0.35278   # 1 пункт в мм


class _Canvas:
    """Миллиметровые координаты поверх painter в пикселях."""

    def __init__(self, painter, m: float):
        self.p = painter
        self.m = m

    def u(self, mm: float) -> float:
        return mm * self.m

    def font(self, pt: float, bold: bool = False,
             family: str = SERIF) -> QFont:
        font = QFont(family)
        font.setPixelSize(max(1, round(pt * PT * self.m)))
        font.setBold(bold)
        return font

    def text(self, x, y, w, h, s, font, align=Qt.AlignLeft,
             color: Optional[QColor] = None):
        self.p.setFont(font)
        self.p.setPen(QPen(color if color is not None else BLACK))
        self.p.drawText(int(self.u(x)), int(self.u(y)),
                        int(self.u(w)), int(self.u(h)),
                        int(align | Qt.AlignVCenter), s)

    def width(self, font, s: str) -> float:
        return QFontMetricsF(font, self.p.device()).horizontalAdvance(s) / self.m

    def rect(self, x, y, w, h, fill=None, pen=True):
        self.p.setBrush(fill if fill is not None else Qt.NoBrush)
        if pen:
            qpen = QPen(BLACK)
            qpen.setWidthF(self.u(0.22))   # рамки таблицы — видимые, не волосок
            self.p.setPen(qpen)
        else:
            self.p.setPen(Qt.NoPen)
        self.p.drawRect(int(self.u(x)), int(self.u(y)),
                        int(self.u(w)), int(self.u(h)))

    def line(self, x1, y1, x2, y2, pen: QPen):
        self.p.setBrush(Qt.NoBrush)
        self.p.setPen(pen)
        self.p.drawLine(int(self.u(x1)), int(self.u(y1)),
                        int(self.u(x2)), int(self.u(y2)))


def _goods_columns(has_weight: bool):
    """Ширины колонок таблицы и заголовки (мм)."""
    if has_weight:
        headers = ("№", "Товар", "Кол-во коробок", "Кол-во кг",
                   "Цена за 1 кг", "Сумма, руб.")
        widths = (8.0, 74.0, 30.0, 22.0, 24.0, 24.0)
    else:
        headers = ("№", "Товар", "Кол-во коробок",
                   "Цена за коробку, руб.", "Сумма, руб.")
        widths = (8.0, 90.0, 26.0, 30.0, 28.0)
    return headers, widths


def _line_cells(index, line, has_weight):
    """Ячейки строки товара (как в build_invoice_html)."""
    cells = [str(index), core.escape(line["name"])]
    if has_weight:
        kg = line.get("weight") or 0
        price_kg = (core.format_money(round(line["sum"] / kg, 2), nbsp=True)
                    if kg > 0 else "—")
        cells.append(core.format_qty(line["qty"]))
        cells.append(core.format_weight(line.get("weight"), suffix=True))
        cells.append(price_kg)
    else:
        cells.append(core.format_qty(line["qty"]))
        cells.append(core.format_money(line["price"], nbsp=True))
    cells.append(core.format_money(line["sum"], nbsp=True))
    return cells


def draw_invoice(painter, m: float, number: int, date: datetime, buyer: str,
                 lines: List[dict], total: float,
                 total_weight: Optional[float]) -> None:
    """Рисует бланк. (0, 0) — верхний левый угол содержимого страницы.

    m — пикселей на миллиметр (для точных физических размеров).
    """
    c = _Canvas(painter, m)
    # строки — строго по порядку прайс-листа, независимо от порядка ввода
    rank = {p.name: i for i, p in enumerate(
        core.load_products(core.external_path(core.PRODUCTS_FILE)))}
    lines = [l for _, l in sorted(
        enumerate(lines), key=lambda t: (rank.get(t[1]["name"], 10 ** 6), t[0]))]
    has_weight = total_weight is not None
    dense = len(lines) > 11
    headers, col_w = _goods_columns(has_weight)
    table_w = sum(col_w)
    body_pt = 9.0 if dense else 10.0
    pad_v = 0.8 if dense else 1.3
    pad_h = 1.6 if dense else 2.0
    row_h = body_pt * PT + 2 * pad_v
    head_h = row_h
    total_rows = 2 if has_weight else 1
    total_h = (11.0 * PT + 2.5) * total_rows

    # --- замер содержимого, чтобы уместить в форму (как FIT_SCRIPT) ------
    title_h = (14.0 if dense else 15.0) * PT * 1.35
    sub_h = 10.5 * PT * 1.3
    parties_h = 2 * (10.5 * PT + 2.4) + 3.0
    goods_h = head_h + row_h * len(lines) + total_h
    summary_h = 2 * 10.0 * PT * 1.35 + 1.5
    sign_h = (3.0 if dense else 4.0) + 10.0 * PT * 1.3
    needed = (PAD_T + title_h + 1.0 + sub_h + parties_h + goods_h
              + 2.5 + summary_h + sign_h + PAD_B)
    scale = min(1.0, (FORM_H - 2.0) / needed) if needed > (FORM_H - 2.0) else 1.0

    painter.save()
    painter.translate(c.u(PAD_X), c.u(PAD_T))
    painter.scale(scale, scale)
    inner_w = (FORM_W - 2 * PAD_X) / scale

    # --- заголовок ------------------------------------------------------
    date_long = f"«{date.day:02d}» {core.MONTHS_RU[date.month - 1]} {date.year} г."
    c.text(0, 0, inner_w, title_h,
           f"НАКЛАДНАЯ № {number}".upper(),
           c.font(14.0 if dense else 15.0), Qt.AlignHCenter)
    cy = title_h + 1.0
    c.text(0, cy, inner_w, sub_h, f"от {date_long}",
           c.font(10.5), Qt.AlignHCenter)
    cy += sub_h

    # --- поставщик / покупатель ----------------------------------------
    key_font = c.font(10.5)
    val_font = c.font(10.5, bold=True)
    key_w = 26.0
    for key, value in (("Поставщик:", core.SUPPLIER_NAME),
                       ("Покупатель:", buyer)):
        line_h = 10.5 * PT + 2.4
        c.text(0, cy, key_w, line_h, key, key_font)
        c.text(key_w, cy, inner_w - key_w, line_h, str(value), val_font)
        pen = QPen(BLACK)
        pen.setWidthF(c.u(0.2))
        c.line(key_w, cy + line_h - 1.2,
               inner_w, cy + line_h - 1.2, pen)
        cy += line_h
    cy += 3.0

    # --- таблица --------------------------------------------------------
    head_font = c.font(body_pt - 0.5, bold=True)
    cell_font = c.font(body_pt)
    total_font = c.font(11.0, bold=True)

    x = 0.0
    for width, text in zip(col_w, headers):
        c.rect(x, cy, width, head_h, fill=HEAD_BG)
        c.text(x + pad_h, cy, width - 2 * pad_h, head_h, text,
               head_font, Qt.AlignHCenter)
        x += width
    cy += head_h

    for index, line in enumerate(lines, start=1):
        cells = _line_cells(index, line, has_weight)
        x = 0.0
        for col, (width, text) in enumerate(zip(col_w, cells)):
            c.rect(x, cy, width, row_h)
            if col == 0:
                align = Qt.AlignHCenter
            elif col == 1:
                align = Qt.AlignLeft
            elif not has_weight and col == 2:
                align = Qt.AlignHCenter
            else:
                align = Qt.AlignRight
            c.text(x + pad_h, cy, width - 2 * pad_h, row_h, text,
                   cell_font, align)
            x += width
        cy += row_h

    # --- итоги (без рамок) ---------------------------------------------
    money = core.format_money(total, nbsp=True)
    value_w = col_w[-1] + col_w[-2]
    label_w = table_w - value_w
    total_row_h = 11.0 * PT + 2.5
    c.text(0, cy, label_w, total_row_h, "ИТОГО:", total_font, Qt.AlignRight)
    c.text(label_w, cy, value_w, total_row_h, money, total_font, Qt.AlignRight)
    cy += total_row_h
    if has_weight:
        c.text(0, cy, label_w, total_row_h, "Общий вес:",
               total_font, Qt.AlignRight)
        c.text(label_w, cy, value_w, total_row_h,
               core.format_weight(total_weight, suffix=True),
               total_font, Qt.AlignRight)
        cy += total_row_h

    # --- «Всего наименований…» -----------------------------------------
    cy += 2.5
    summary_font = c.font(10.0)
    summary_bold = c.font(10.0, bold=True)
    line_h = 10.0 * PT * 1.35
    c.text(0, cy, inner_w, line_h,
           f"Всего наименований {len(lines)}, на сумму {money} руб.",
           summary_font)
    cy += line_h
    c.text(0, cy, inner_w, line_h, core.money_in_words(total), summary_bold)
    cy += line_h

    # --- подписи --------------------------------------------------------
    cy += 3.0 if dense else 4.0
    sign_font = c.font(10.0)
    half = inner_w / 2
    c.text(0, cy, half, line_h,
           "Отпустил ______________________ /______________/", sign_font)
    c.text(half, cy, half, line_h,
           "Получил ______________________ /______________/", sign_font)
    painter.restore()

    # --- линия отреза ---------------------------------------------------
    pen = QPen(GREY)
    pen.setStyle(Qt.DashLine)
    pen.setWidthF(c.u(0.3))
    c.line(0, CUTLINE_Y, FORM_W, CUTLINE_Y, pen)
    c.text(0, CUTLINE_Y + 1.0, FORM_W, 3.5, "линия отреза",
           c.font(7.5, family=SANS), Qt.AlignRight, GREY)


def _make_printer(number: int, pdf_path: Optional[str] = None) -> QPrinter:
    printer = QPrinter(QPrinter.HighResolution)
    if pdf_path:
        printer.setOutputFormat(QPrinter.PdfFormat)
        printer.setOutputFileName(pdf_path)
    printer.setPageSize(QPageSize(QPageSize.A4))
    printer.setPageMargins(QMarginsF(10.0, 8.0, 10.0, 8.0),
                           QPageLayout.Millimeter)
    printer.setDocName(f"Накладная № {number}")
    return printer


def _paint(printer, number, date, buyer, lines, total, total_weight) -> None:
    painter = QPainter(printer)
    m = printer.logicalDpiX() / 25.4
    draw_invoice(painter, m, number, date, buyer, lines, total, total_weight)
    painter.end()


def save_pdf(path: str, number: int, date: datetime, buyer: str,
             lines: List[dict], total: float,
             total_weight: Optional[float]) -> bool:
    """Сохраняет бланк в PDF. False — не получилось."""
    try:
        _paint(_make_printer(number, path), number, date, buyer,
               lines, total, total_weight)
        return True
    except Exception:
        return False


def print_invoice(parent, number: int, date: datetime, buyer: str,
                  lines: List[dict], total: float,
                  total_weight: Optional[float]) -> bool:
    """Открывает диалог печати и печатает бланк. False — пользователь отменил."""
    printer = _make_printer(number)
    dialog = QPrintDialog(printer, parent)
    if dialog.exec() != QPrintDialog.DialogCode.Accepted:
        return False
    _paint(printer, number, date, buyer, lines, total, total_weight)
    return True

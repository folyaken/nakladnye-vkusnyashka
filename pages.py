# -*- coding: utf-8 -*-
"""
pages.py — страницы «Накладные Вкусняшка» (PySide6).

Страницы: Накладная (по макету), История, Товары, Покупатели, Настройки.
Бизнес-логика — core.py; стили — theme.py; виджеты — widgets.py.
"""
from __future__ import annotations

import os
from datetime import datetime
from typing import Callable, List, Optional, Tuple

from PySide6.QtCore import QDate, QEvent, QObject, QSize, Qt, Signal
from PySide6.QtGui import QColor, QImage, QPainter, QPixmap
from PySide6.QtWidgets import (QAbstractItemView, QApplication, QCalendarWidget,
                               QComboBox, QCompleter, QFrame, QHBoxLayout,
                               QHeaderView, QInputDialog, QLabel, QLineEdit,
                               QListWidget, QListWidgetItem, QMenu, QMessageBox,
                               QPushButton, QScrollArea, QSpinBox, QTableWidget,
                               QTableWidgetItem, QVBoxLayout, QWidget)

import core
import print_form
import theme
import widgets
from widgets import (Badge, ChipIcon, FieldComboBox, StatusDot, StatCard,
                     ghost_button, icon_button, pill_button, primary_button,
                     set_button_icon, set_glow, style_field, tinted_icon)

# иконки сладостей (из v2.3.0) — образ товара в строках и подсказках
SWEET_ICON_KEYWORDS: Tuple[Tuple[str, str], ...] = (
    ("брауни", "brownie"), ("эклер", "eclair"), ("кольцо", "eclair"),
    ("трубоч", "roll"), ("рожок", "roll"), ("рулет", "roll"),
    ("круассан", "croissant"), ("слойк", "puff"), ("слоен", "puff"),
    ("слоё", "puff"), ("уголки", "puff"), ("шалунья", "puff"),
    ("бантики", "cookie"), ("печенье", "cookie"), ("полоска", "cookie"),
    ("язычок", "cookie"), ("косичка", "bun"), ("рогалик", "bun"),
    ("улитка", "bun"), ("хачапури", "bun"), ("кекс", "cupcake"),
    ("пирожное", "cake"), ("наполеон", "cake"), ("торт", "cake"),
    ("пудинг", "pudding"), ("фантазия", "macaron"), ("тути", "macaron"),
    ("фрути", "macaron"), ("макарон", "macaron"),
)


def sweet_icon_for(product_name: str) -> str:
    text = (product_name or "").lower()
    for key, icon in SWEET_ICON_KEYWORDS:
        if key in text:
            return icon
    return "box"


_SWEET_PIX = {}


def sweet_pixmap(icon: str, size: int = 30) -> QPixmap:
    key = (icon, size)
    if key not in _SWEET_PIX:
        path = core.resource_path(os.path.join("assets", "sweets", icon + ".png"))
        if not os.path.exists(path):
            path = core.external_path(os.path.join("assets", "sweets", icon + ".png"))
        pix = QPixmap(path)
        if pix.isNull():
            return QPixmap()
        _SWEET_PIX[key] = pix.scaled(size, size, Qt.KeepAspectRatio,
                                     Qt.SmoothTransformation)
    return _SWEET_PIX[key]


# ------------------------------------------------------------- диалоги

def _dialog_base(parent, title: str, text: str, glyph: str, kind: str):
    """Карточка-диалог в стиле приложения (не системное окно Windows)."""
    from PySide6.QtWidgets import QDialog

    p = theme.current()
    color = "#E5484D" if kind == "error" else (
        "#F5B942" if kind == "warning" else p["accent"])
    dialog = QDialog(parent)
    dialog.setWindowTitle(title)
    dialog.setWindowFlags(Qt.Dialog | Qt.FramelessWindowHint)   # без шапки Windows
    dialog.setModal(True)
    dialog.setMinimumWidth(430)
    dialog.setStyleSheet(
        f"QDialog {{ background: {p['card']}; border: 1px solid {p['border']};"
        f" border-radius: 14px; }}")
    layout = QVBoxLayout(dialog)
    layout.setContentsMargins(22, 20, 22, 18)
    layout.setSpacing(14)

    head = QHBoxLayout()
    head.setSpacing(14)
    badge = QLabel(glyph)
    badge.setFixedSize(44, 44)
    badge.setAlignment(Qt.AlignCenter)
    badge.setStyleSheet(
        f"background: {color}; color: #FFFFFF; border-radius: 22px;"
        f" font-size: 21px; font-weight: 800;")
    head.addWidget(badge)
    title_label = QLabel(title)
    title_label.setStyleSheet(
        f"color: {p['text']}; font-size: 17px; font-weight: 700;")
    head.addWidget(title_label, 2)
    close_btn = icon_button("cross", "#A98BA2", 16, kind="close", tip="Закрыть")
    close_btn.clicked.connect(dialog.reject)
    head.addWidget(close_btn)
    layout.addLayout(head)

    text_label = QLabel(text)
    text_label.setWordWrap(True)
    text_label.setStyleSheet(f"color: {p['muted']}; font-size: 13px;")
    layout.addWidget(text_label)
    return dialog, layout


def show_message(parent, title: str, text: str, kind: str = "info") -> None:
    """Компактный тост в правом нижнем углу (вместо модального окна).

    Диалоги с вопросами (ask_yes_no/ask_text) остаются окнами — там нужен ответ."""
    widgets.Toast.notify(parent, title, text, kind)


def ask_yes_no(parent, title: str, text: str) -> bool:
    from PySide6.QtWidgets import QDialog
    dialog, layout = _dialog_base(parent, title, text, "?", "warning")
    buttons = QHBoxLayout()
    buttons.addStretch(1)
    no = ghost_button("Нет")
    no.clicked.connect(dialog.reject)
    yes = primary_button("Да", "check")
    yes.setDefault(True)
    yes.clicked.connect(dialog.accept)
    buttons.addWidget(no)
    buttons.addSpacing(10)
    buttons.addWidget(yes)
    layout.addLayout(buttons)
    return dialog.exec() == QDialog.Accepted


def ask_text(parent, title: str, label: str, default: str = "") -> Optional[str]:
    from PySide6.QtWidgets import QDialog
    dialog, layout = _dialog_base(parent, title, label, "…", "info")
    field = QLineEdit(default)
    style_field(field)
    layout.addWidget(field)
    buttons = QHBoxLayout()
    buttons.addStretch(1)
    cancel = ghost_button("Отмена")
    cancel.clicked.connect(dialog.reject)
    ok = primary_button("Добавить", "plus")
    ok.setDefault(True)
    ok.clicked.connect(dialog.accept)
    buttons.addWidget(cancel)
    buttons.addSpacing(10)
    buttons.addWidget(ok)
    layout.addLayout(buttons)
    if dialog.exec() == QDialog.Accepted and field.text().strip():
        return " ".join(field.text().split())
    return None


# ------------------------------------------------------------- поиск

class SearchField(QLineEdit):
    """Поле поиска с лупой слева (как на макете)."""

    def __init__(self, placeholder: str = "", parent=None):
        super().__init__(parent)
        style_field(self, placeholder)
        self.setTextMargins(42, 0, 12, 0)

    def paintEvent(self, event):
        super().paintEvent(event)
        painter = QPainter(self)
        icon = tinted_icon("search", widgets.ICON_ACCENT, 16)
        if not icon.isNull():
            painter.drawPixmap(14, (self.height() - 16) // 2, icon)

    def mousePressEvent(self, event):
        super().mousePressEvent(event)
        # клик по поиску — сразу выпадающий список товаров
        if self.completer() is not None:
            self.completer().complete()


# ------------------------------------------------------------- строка заказа

class OrderRow(QWidget):
    """Строка заказа: сладость + товар + количество + вес + цена + сумма."""

    enter_pressed = Signal()
    changed = Signal()          # строка пересчиталась (товар/количество)

    def __init__(self, products: List[core.Product], parent=None):
        super().__init__(parent)
        self.setObjectName("orderRow")
        self.setAttribute(Qt.WA_Hover, True)
        self.products = products
        self.line_weight: Optional[float] = None
        self.total = 0.0
        self.price: Optional[float] = None

        layout = QHBoxLayout(self)
        layout.setContentsMargins(10, 8, 10, 8)
        layout.setSpacing(10)

        self.num = widgets.NumBadge("1")
        layout.addWidget(self.num)

        self.sweet = QLabel()
        self.sweet.setFixedSize(32, 32)
        layout.addWidget(self.sweet)

        self.product = FieldComboBox()
        self.product.addItems([p.name for p in products])
        self.product.setCurrentIndex(-1)   # пустое поле, без «Фантазия груша»
        self.product.setPlaceholderText("Начните вводить название товара…")
        layout.addWidget(self.product, 1)

        self.qty = QLineEdit("1")
        self.qty.setAlignment(Qt.AlignCenter)
        self.qty.setFixedWidth(72)
        style_field(self.qty)
        self.qty_minus = widgets.ActionButton("−", kind="ghost")
        self.qty_minus.setFixedSize(32, 36)
        self.qty_minus.setToolTip("Уменьшить количество")
        self.qty_plus = widgets.ActionButton("+", kind="ghost")
        self.qty_plus.setFixedSize(32, 36)
        self.qty_plus.setToolTip("Увеличить количество")
        self.qty_minus.clicked.connect(lambda: self._bump_qty(-1))
        self.qty_plus.clicked.connect(lambda: self._bump_qty(1))
        qty_box = QHBoxLayout()
        qty_box.setContentsMargins(0, 0, 0, 0)
        qty_box.setSpacing(6)
        qty_box.addWidget(self.qty_minus)
        qty_box.addWidget(self.qty)
        qty_box.addWidget(self.qty_plus)
        layout.addLayout(qty_box)

        self.weight = QLabel("—")
        self.weight.setFixedWidth(110)
        self.weight.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        layout.addWidget(self.weight)

        self.price_label = QLabel("—")
        self.price_label.setFixedWidth(110)
        self.price_label.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        layout.addWidget(self.price_label)

        self.sum_label = QLabel("—")
        self.sum_label.setFixedWidth(140)
        self.sum_label.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.sum_label.setStyleSheet("font-weight: 700;")
        layout.addWidget(self.sum_label)

        self.delete_btn = icon_button("cross", "#E5484D", 16, tip="Удалить строку")
        self.delete_btn.setFixedSize(38, 38)
        del_box = QWidget()
        del_box.setFixedWidth(84)
        del_layout = QHBoxLayout(del_box)
        del_layout.setContentsMargins(0, 0, 0, 0)
        del_layout.addStretch(1)
        del_layout.addWidget(self.delete_btn)
        layout.addWidget(del_box)

        self.product.currentTextChanged.connect(self._on_change)
        self.qty.textChanged.connect(self._on_change)
        self.qty.returnPressed.connect(self.enter_pressed.emit)
        if self.product.lineEdit() is not None:
            self.product.lineEdit().returnPressed.connect(self.enter_pressed.emit)
        self.recalculate()

    # --- данные ---------------------------------------------------------

    def set_number(self, index: int) -> None:
        self.num.setText(str(index))

    def product_text(self) -> str:
        return self.product.currentText().strip()

    def quantity(self) -> Optional[float]:
        value = core.parse_number(self.qty.text())
        if value is None or value <= 0:
            return None
        return round(value, 3)

    def is_empty(self) -> bool:
        return not self.product_text()

    def resolve_product(self) -> Optional[core.Product]:
        return core.resolve_product(self.products, self.product_text())

    # --- пересчёт --------------------------------------------------------

    def _bump_qty(self, delta: int) -> None:
        value = core.parse_number(self.qty.text()) or 0
        new = value + delta
        if new < 1:
            new = 1
        self.qty.setText(str(int(new)) if float(new).is_integer() else str(new))

    def _on_change(self, *_args) -> None:
        self.recalculate()
        self.changed.emit()

    def recalculate(self) -> None:
        product = self.resolve_product()
        quantity = self.quantity()
        self.sweet.setPixmap(sweet_pixmap(sweet_icon_for(self.product_text()), 30))

        if product is None:
            self.price = None
            self.line_weight = None
            self.price_label.setText("—")
            self.weight.setText("—")
        else:
            self.price = product.price
            self.price_label.setText(core.format_money(product.price))
            self.weight.setText(core.format_weight(product.weight, suffix=True)
                                if product.weight > 0 else "—")

        if product is None or quantity is None:
            self.total = 0.0
            self.line_weight = None
            self.sum_label.setText("—")
        else:
            self.total = round(product.price * quantity, 2)
            self.line_weight = (round(product.weight * quantity, 3)
                                if product.weight > 0 else None)
            self.sum_label.setText(core.format_money(self.total))


# ------------------------------------------------------------- страница заказа

class InvoicePage(QWidget):
    """Главная страница: заказ, статистика, итоги (по макету)."""

    navigate = Signal(str)

    COLS = ((28, "№"), (32, ""), (0, "Товар"), (150, "Количество"),
            (110, "Вес 1 шт"), (110, "Цена"), (140, "Сумма"), (84, "Действия"))

    def __init__(self, settings: dict, parent=None):
        super().__init__(parent)
        self.settings = settings
        self.products: List[core.Product] = []
        self.rows: List[OrderRow] = []
        self.invoice_date = QDate.currentDate()

        root = QVBoxLayout(self)
        root.setContentsMargins(16, 12, 16, 12)
        root.setSpacing(12)

        root.addLayout(self._build_cards())
        self.panel = self._build_panel()
        root.addWidget(self.panel, 1)
        root.addLayout(self._build_bottom())

        self.reload_catalog(initial=True)
        self._refresh_buyers()
        self._setup_search()
        self.refresh_stats()

    # --- верхние карточки -------------------------------------------------

    def _build_cards(self) -> QHBoxLayout:
        row = QHBoxLayout()
        row.setSpacing(12)

        self.date_card = QFrame()
        self.date_card.setObjectName("card")
        date_box = QHBoxLayout(self.date_card)
        date_box.setContentsMargins(16, 12, 14, 12)
        date_box.setSpacing(12)
        date_box.addWidget(ChipIcon("calendar", size=42, glyph=20, mode="accent"))
        self.date_label = QLabel(self._date_text())
        self.date_label.setStyleSheet("font-weight: 700; font-size: 15px;")
        date_box.addWidget(self.date_label, 1)
        chev = QLabel()
        chev.setPixmap(tinted_icon("chevron", widgets.ICON_MUTED, 14))
        date_box.addWidget(chev)
        self.date_card.setFixedWidth(292)
        self.date_card.mousePressEvent = self._pick_date  # type: ignore[assignment]
        row.addWidget(self.date_card)

        self.buyer_card = QFrame()
        self.buyer_card.setObjectName("card")
        buyer_box = QHBoxLayout(self.buyer_card)
        buyer_box.setContentsMargins(16, 10, 16, 10)
        buyer_box.setSpacing(12)
        buyer_box.addWidget(ChipIcon("person", size=42, glyph=20, mode="accent"))
        buyer_col = QVBoxLayout()
        buyer_col.setSpacing(2)
        caption = QLabel("Покупатель")
        caption.setObjectName("statLabel")
        buyer_col.addWidget(caption)
        self.buyer = FieldComboBox()
        self.buyer.setPlaceholderText("Выберите покупателя…")
        self.buyer.setMinimumHeight(38)
        buyer_col.addWidget(self.buyer)
        buyer_box.addLayout(buyer_col, 1)
        buyers_btn = icon_button("docs", widgets.ICON_ACCENT, 18,
                                 tip="Справочник покупателей")
        buyers_btn.clicked.connect(lambda: self.navigate.emit("buyers"))
        buyer_box.addWidget(buyers_btn)
        row.addWidget(self.buyer_card, 1)

        self.stat_orders = StatCard("box", "Заказов сегодня")
        self.stat_revenue = StatCard("coins", "Выручка сегодня", widgets.ICON_GOLD)
        self.stat_stock = StatCard("scale", "Товаров в наличии")
        self.stat_stock.setCursor(Qt.PointingHandCursor)
        self.stat_stock.setToolTip("Открыть справочник товаров")
        self.stat_stock.mousePressEvent = lambda _e: self.navigate.emit("products")
        for card in (self.stat_orders, self.stat_revenue, self.stat_stock):
            card.setFixedWidth(215)
            row.addWidget(card)
        return row

    def _date_text(self) -> str:
        d = self.invoice_date
        return f"{d.day()} {core.MONTHS_RU[d.month() - 1]} {d.year()}"

    def _pick_date(self, event=None) -> None:
        menu = QMenu(self)
        cal = QCalendarWidget()
        cal.setSelectedDate(self.invoice_date)
        cal.setGridVisible(True)
        action = QWidgetActionCompat(menu, cal)
        menu.addAction(action)
        cal.clicked.connect(lambda _d: menu.close())
        menu.exec(self.date_card.mapToGlobal(self.date_card.rect().bottomLeft()))
        picked = cal.selectedDate()
        self.invoice_date = picked
        self.date_label.setText(self._date_text())

    # --- панель заказа ----------------------------------------------------

    def _build_panel(self) -> QFrame:
        panel = PanelCard()
        layout = QVBoxLayout(panel)
        layout.setContentsMargins(18, 16, 18, 16)
        layout.setSpacing(12)

        head = QHBoxLayout()
        head.setSpacing(12)
        head.addWidget(ChipIcon("cart", size=40, glyph=20, mode="accent"))
        title = QLabel("Товары в заказе")
        title.setObjectName("h2")
        head.addWidget(title)
        self.count_badge = Badge("0 позиций")
        head.addWidget(self.count_badge)
        head.addStretch(1)

        self.search = SearchField("Поиск по товарам…")
        self.search.setFixedWidth(320)
        head.addWidget(self.search)
        self.add_btn = pill_button("Добавить товар", "plus")
        head.addWidget(self.add_btn)
        layout.addLayout(head)

        columns = QHBoxLayout()
        columns.setSpacing(10)
        columns.setContentsMargins(10, 0, 10, 0)
        for width, text in self.COLS:
            label = QLabel(text)
            label.setObjectName("thead" if text == "Действия" else "theadLine")
            if width:
                label.setFixedWidth(width)
            else:
                label.setMinimumWidth(120)
            if text in ("Вес 1 шт", "Цена", "Сумма"):
                label.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
            elif text != "Товар":
                label.setAlignment(Qt.AlignCenter)
            columns.addWidget(label, 1 if width == 0 else 0)
        layout.addLayout(columns)

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setFrameShape(QFrame.NoFrame)
        self.scroll.setStyleSheet("background: transparent;")
        self.rows_widget = QWidget()
        self.rows_widget.setStyleSheet("background: transparent;")
        self.rows_layout = QVBoxLayout(self.rows_widget)
        self.rows_layout.setContentsMargins(0, 0, 0, 0)
        self.rows_layout.setSpacing(0)
        self.rows_layout.addStretch(1)
        self.scroll.setWidget(self.rows_widget)
        layout.addWidget(self.scroll, 1)

        self.empty_state = QWidget()
        empty_box = QVBoxLayout(self.empty_state)
        empty_box.setAlignment(Qt.AlignCenter)
        empty_box.setSpacing(8)
        pic = QLabel()
        pix = QPixmap(core.resource_path(os.path.join("assets", "ui", "cupcake_photo.png")))
        if pix.isNull():
            pix = QPixmap(core.external_path(os.path.join("assets", "ui", "cupcake_photo.png")))
        if pix.isNull():
            pix = QPixmap(core.resource_path(os.path.join("assets", "ui", "cupcake_neon.png")))
        pic.setPixmap(pix.scaled(190, 190, Qt.KeepAspectRatio, Qt.SmoothTransformation))
        pic.setAlignment(Qt.AlignCenter)
        set_glow(pic, "#F42B8F", 26, 85)   # мягкое приглушённое свечение
        empty_box.addWidget(pic)
        empty_title = QLabel("Добавьте товары в заказ")
        empty_title.setObjectName("emptyTitle")
        empty_title.setAlignment(Qt.AlignCenter)
        empty_box.addWidget(empty_title)
        empty_hint = QLabel("Используйте поиск или кнопку «Добавить товар»")
        empty_hint.setObjectName("emptyHint")
        empty_hint.setAlignment(Qt.AlignCenter)
        empty_box.addWidget(empty_hint)
        self.rows_layout.insertWidget(0, self.empty_state)

        self.add_btn.clicked.connect(lambda: self.add_row(focus=True))
        return panel

    def _build_bottom(self) -> QHBoxLayout:
        row = QHBoxLayout()
        row.setSpacing(12)

        self.total_goods = StatCard("box", "Итого товаров")
        self.total_goods.setObjectName("totalsCard")
        self.total_weight = StatCard("scale", "Общий вес")
        self.total_weight.setObjectName("totalsCard")
        self.total_sum = StatCard("coins", "Итого к оплате", widgets.ICON_GOLD)
        self.total_sum.setObjectName("totalsCard")
        for card in (self.total_goods, self.total_weight, self.total_sum):
            card.setFixedWidth(215)
            set_glow(card, "#0B0410", 26, 120)   # глубина: мягкая тень
            row.addWidget(card)
        row.addStretch(1)

        self.clear_btn = ghost_button("Следующий\nзаказ", "refresh")
        self.clear_btn.setFixedSize(150, 64)
        self.clear_btn.setToolTip("Очистить заказ и начать следующий")
        self.print_btn = ghost_button("Печать\nнакладной", "printer")
        self.print_btn.setFixedSize(150, 64)
        self.submit_btn = primary_button("Сформировать\nнакладную", "check")
        self.submit_btn.setFixedSize(210, 64)
        set_glow(self.submit_btn, "#F42B8F", 24, 130)   # мягкое свечение главной кнопки
        row.addWidget(self.clear_btn)
        row.addWidget(self.print_btn)
        row.addWidget(self.submit_btn)

        self.clear_btn.clicked.connect(self.next_order)
        self.print_btn.clicked.connect(self.print_draft)
        self.submit_btn.clicked.connect(self.create_invoice)
        return row

    # --- строки заказа ----------------------------------------------------

    def add_row(self, focus: bool = False, product: str = "",
                qty: str = "1") -> OrderRow:
        if focus and not product and self.rows and self.rows[-1].is_empty():
            self._set_empty_state(False)
            self.rows[-1].setVisible(True)
            self.rows[-1].product.setFocus()
            self._scroll_to_bottom()
            return self.rows[-1]
        row = OrderRow(self.products, self.rows_widget)
        if product:
            row.product.setCurrentText(product)
            if row.product.lineEdit() is not None:
                row.product.lineEdit().setCursorPosition(0)
        row.qty.setText(qty)
        row.delete_btn.clicked.connect(lambda: self.remove_row(row))
        row.enter_pressed.connect(lambda: self.add_row(focus=True))
        row.changed.connect(self.update_totals)
        self.rows.append(row)
        self.rows_layout.insertWidget(self.rows_layout.count() - 1, row)
        self._renumber()
        self.update_totals()
        if focus:
            row.product.setFocus()
            self._scroll_to_bottom()
        return row

    def remove_row(self, row: OrderRow) -> None:
        if row not in self.rows:
            return
        self.rows.remove(row)
        row.setParent(None)
        row.deleteLater()
        self._renumber()
        self.update_totals()

    def _renumber(self) -> None:
        for index, row in enumerate(self.rows, start=1):
            row.set_number(index)

    def _scroll_to_bottom(self) -> None:
        bar = self.scroll.verticalScrollBar()
        bar.setValue(bar.maximum())

    def snapshot(self) -> List[Tuple[str, str]]:
        return [(row.product_text(), row.qty.text()) for row in self.rows
                if not row.is_empty() or row.qty.text() != "1"]

    def restore(self, data: List[Tuple[str, str]]) -> None:
        for row in list(self.rows):
            row.setParent(None)
            row.deleteLater()
        self.rows.clear()
        for product, qty in data:
            self.add_row(product=product, qty=qty)
        self.update_totals()

    # --- поиск -------------------------------------------------------------

    def _setup_search(self) -> None:
        self.search_completer = QCompleter([p.name for p in self.products], self.search)
        self.search_completer.setCaseSensitivity(Qt.CaseInsensitive)
        self.search_completer.setCompletionMode(QCompleter.PopupCompletion)
        self.search_completer.popup().setObjectName("suggestions")
        self.search_completer.activated.connect(self._pick_product)
        self.search_completer.popup().setAttribute(Qt.WA_TranslucentBackground, True)
        self.search.setCompleter(self.search_completer)
        self.search.returnPressed.connect(self._search_enter)

    def _pick_product(self, name: str) -> None:
        self.search.blockSignals(True)
        self.search.setText("")
        self.search.blockSignals(False)
        self.add_row(product=name)
        self.search.setFocus()

    def _search_enter(self) -> None:
        text = self.search.text().strip()
        if not text:
            return
        matches = [p.name for p in self.products if text.lower() in p.name.lower()]
        if matches:
            self._pick_product(matches[0])

    # --- итоги и статистика -------------------------------------------------

    def update_totals(self) -> None:
        count = sum(1 for row in self.rows if not row.is_empty())
        self.count_badge.setText(f"{count} {core._plural(count, ('позиция', 'позиции', 'позиций'))}")

        goods = sum(row.quantity() or 0 for row in self.rows if not row.is_empty())
        weights = [row.line_weight for row in self.rows if row.line_weight is not None]
        total = round(sum(row.total for row in self.rows), 2)

        self.total_goods.set_value(f"{core.format_qty(round(goods, 3))} шт.")
        self.total_weight.set_value(
            f"{core.format_weight(round(sum(weights), 3))} кг" if weights else "0,00 кг")
        self.total_sum.set_value(f"{core.format_money(total)} ₽")

        self._set_empty_state(not self.rows)

    def _set_empty_state(self, empty: bool) -> None:
        self.empty_state.setVisible(empty)
        for row in self.rows:
            row.setVisible(not empty)

    def refresh_stats(self) -> None:
        stats = core.today_stats(core.load_history(), len(self.products))
        self.stat_orders.set_value(str(stats["orders"]))
        if stats["orders_delta"]:
            delta = stats["orders_delta"]
            self.stat_orders.set_delta(f"{'↑' if delta >= 0 else '↓'} {abs(delta)}",
                                       good=delta >= 0)
        else:
            self.stat_orders.set_delta("")
        self.stat_revenue.set_value(f"{core.format_money(stats['revenue'])} ₽")
        if stats["revenue_delta_pct"]:
            pct = stats["revenue_delta_pct"]
            self.stat_revenue.set_delta(f"{'↑' if pct >= 0 else '↓'} {abs(pct):.0f}%",
                                        good=pct >= 0)
        else:
            self.stat_revenue.set_delta("")
        self.stat_stock.set_value(str(stats["stock"]))

    # --- каталог -------------------------------------------------------------

    def reload_catalog(self, initial: bool = False) -> None:
        if initial and core.in_temp_folder():
            show_message(self, "Программа запущена прямо из архива!",
                         "Все данные (прайс, накладные, копии) сохраняются во "
                         "временную папку Windows и ПРОПАДУТ.\n"
                         "Распакуйте архив в постоянную папку (например, на "
                         "рабочий стол) и запускайте Накладные.exe оттуда.",
                         kind="error")
        path = core.external_path(core.PRODUCTS_FILE)
        if not os.path.exists(path):
            if core.restore_data_file(core.PRODUCTS_FILE):
                show_message(self, "Прайс восстановлен",
                             "Файл products.xlsx не был найден — программа "
                             "восстановила его автоматически.", kind="info")
        if not os.path.exists(path):
            try:
                core.create_products_template(path)
                if initial:
                    show_message(self, "Создан прайс-лист",
                                 "Рядом с программой создан файл products.xlsx "
                                 "с примерами товаров.\nЗаполните его своими ценами.",
                                 kind="info")
            except OSError:
                if initial:
                    show_message(self, "Распакируйте архив",
                                 "Программа запущена прямо из архива — файлы создать "
                                 "не удалось.\nРаспакируйте архив в постоянную папку "
                                 "и запускайте программу оттуда.", kind="error")
        self.products = core.load_products(path)
        names = [p.name for p in self.products]
        for row in self.rows:
            row.products = self.products
            row.product.blockSignals(True)
            current = row.product.currentText()
            row.product.clear()
            row.product.addItems(names)
            row.product.setCurrentText(current)
            row.product.blockSignals(False)
            row.recalculate()
        if getattr(self, "search_completer", None):
            try:
                self.search_completer.model().setStringList(names)
            except Exception:
                pass
        self.update_totals()
        self.refresh_stats()

    def _refresh_buyers(self) -> None:
        current = self.buyer.currentText()
        values = buyer_values()
        self.buyer.blockSignals(True)
        self.buyer.clear()
        self.buyer.addItems(values)
        self.buyer.setCurrentText(current)
        self.buyer.blockSignals(False)
        if self.buyer.lineEdit() is not None:
            self.buyer.lineEdit().setCursorPosition(0)
        completer = QCompleter(values, self.buyer)
        completer.setCaseSensitivity(Qt.CaseInsensitive)
        completer.setCompletionMode(QCompleter.PopupCompletion)
        completer.setFilterMode(Qt.MatchContains)   # «маф» → все совпадения
        completer.popup().setObjectName("suggestions")
        completer.popup().setAttribute(Qt.WA_TranslucentBackground, True)
        self.buyer.setCompleter(completer)

    # --- заказ: сбор и создание ------------------------------------------------

    def collect_order(self) -> Optional[Tuple[str, list, float, Optional[float]]]:
        buyer = " ".join(self.buyer.currentText().split())
        if not buyer:
            show_message(self, "Не указан магазин",
                         "Впишите название магазина, для которого делаем накладную.",
                         kind="warning")
            self.buyer.setFocus()
            return None

        filled = [row for row in self.rows if not row.is_empty()]
        if not filled:
            show_message(self, "Заказ пустой",
                         "Добавьте хотя бы один товар: выберите его в списке "
                         "и укажите количество.", kind="warning")
            return None

        lines = []
        for index, row in enumerate(self.rows, start=1):
            if row.is_empty():
                continue
            product = row.resolve_product()
            if product is None:
                show_message(self, f"Строка {index}: товар не найден",
                             "Выберите товар из выпадающего списка — программа знает "
                             "только товары из файла products.xlsx.", kind="warning")
                row.product.setFocus()
                return None
            quantity = row.quantity()
            if quantity is None:
                show_message(self, f"Строка {index}: введите корректное количество",
                             "Количество должно быть числом больше нуля.\n"
                             "Например: 10 или 1,5 (дробная часть — через запятую).",
                             kind="warning")
                row.qty.setFocus()
                return None
            lines.append({"name": product.name, "qty": quantity,
                          "price": product.price,
                          "sum": round(product.price * quantity, 2),
                          "weight": (round(product.weight * quantity, 3)
                                     if product.weight > 0 else None)})

        total = round(sum(line["sum"] for line in lines), 2)
        weights = [line["weight"] for line in lines if line["weight"] is not None]
        total_weight = round(sum(weights), 3) if weights else None
        return buyer, lines, total, total_weight

    def _next_number(self) -> int:
        try:
            return int(self.settings.get("last_number", 0) or 0) + 1
        except (TypeError, ValueError):
            return 1

    def create_invoice(self) -> None:
        order = self.collect_order()
        if order is None:
            return
        buyer, lines, total, total_weight = order
        number = self._next_number()
        date = datetime(self.invoice_date.year(), self.invoice_date.month(),
                        self.invoice_date.day())
        html = core.build_invoice_html(number, date, buyer, lines, total, total_weight)

        folder = core.history_folder()
        file_name = (f"Накладная_{number}_{date.strftime('%Y-%m-%d')}_"
                     f"{core.safe_filename(buyer)}.html")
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

        self.settings["last_number"] = number
        buyers = [str(b) for b in self.settings.get("buyers", []) if str(b).strip()]
        buyers = [buyer] + [b for b in buyers if b.lower() != buyer.lower()]
        self.settings["buyers"] = buyers[:20]
        core.save_settings(self.settings)
        core.save_invoice_record(file_path, {
            "number": number,
            "created": date.isoformat(timespec="seconds"),
            "buyer": buyer,
            "lines": lines,
            "total": total,
            "total_weight": total_weight,
            "html": file_name,
        })
        self._refresh_buyers()
        self.refresh_stats()

        # PDF-копия рядом с накладной + печать напрямую, без браузера
        pdf_path = os.path.splitext(file_path)[0] + ".pdf"
        print_form.save_pdf(pdf_path, number, date, buyer,
                            lines, total, total_weight)
        print_form.print_invoice(self, number, date, buyer,
                                 lines, total, total_weight)

    def print_draft(self) -> None:
        """Печать без сохранения — сразу диалог печати, без браузера."""
        order = self.collect_order()
        if order is None:
            return
        buyer, lines, total, total_weight = order
        date = datetime(self.invoice_date.year(), self.invoice_date.month(),
                        self.invoice_date.day())
        print_form.print_invoice(self, self._next_number(), date, buyer,
                                 lines, total, total_weight)

    def next_order(self) -> None:
        """Следующий заказ: очистить форму, дата — сегодня, курсор в «Покупатель».

        Номер накладной не трогаем: он списывается только при сохранении,
        поэтому дырок в нумерации не будет."""
        has_data = (bool(self.buyer.currentText().strip())
                    or any(not row.is_empty() for row in self.rows))
        if has_data and not ask_yes_no(self, "Начать следующий заказ?",
                                       "Все введённые строки будут удалены. Продолжить?"):
            return
        self.buyer.setCurrentText("")
        self.restore([])
        self.invoice_date = QDate.currentDate()
        self.date_label.setText(self._date_text())
        self.buyer.setFocus()

    def clear_order(self) -> None:
        self.next_order()   # прежнее имя — для совместимости


class PanelCard(QFrame):
    """Большая карточка заказа с мягкими волнами на фоне."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("panelCard")
        self._waves = QPixmap(core.resource_path(
            os.path.join("assets", "ui", "panel_waves.png")))
        if self._waves.isNull():
            self._waves = QPixmap(core.external_path(
                os.path.join("assets", "ui", "panel_waves.png")))

    def paintEvent(self, event):
        super().paintEvent(event)
        if not self._waves.isNull():
            painter = QPainter(self)
            painter.setOpacity(0.5)
            painter.drawPixmap(self.rect(), self._waves)


class QWidgetActionCompat:
    """Календарь в выпадающем меню (замена QAction с кастомным виджетом)."""

    def __init__(self, menu: QMenu, widget: QWidget):
        from PySide6.QtWidgets import QWidgetAction
        self.action = QWidgetAction(menu)
        self.action.setDefaultWidget(widget)
        menu.addAction(self.action)
        self.widget = widget


def buyer_values() -> List[str]:
    """Покупатели: справочник xlsx + добавленные в программе."""
    path = core.external_path(core.BUYERS_FILE)
    if not os.path.exists(path):
        core.restore_data_file(core.BUYERS_FILE)
    if not os.path.exists(path):
        try:
            core.create_buyers_template(path)
        except OSError:
            pass  # запуск из архива: переживём без файла
    return list(core.load_buyers(path))


# ------------------------------------------------------------- история

class HistoryPage(QWidget):
    """История накладных по дням с поиском (по магазину, товарам, дате)."""

    navigate = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        root = QVBoxLayout(self)
        root.setContentsMargins(20, 16, 20, 16)
        root.setSpacing(12)

        head = QHBoxLayout()
        head.setSpacing(12)
        back = ghost_button("Назад", "arrow")
        back.clicked.connect(lambda: self.navigate.emit("invoice"))
        head.addWidget(back)
        title = QLabel("История накладных")
        title.setObjectName("pageTitle")
        head.addWidget(title)
        self.count_badge = Badge("0 записей")
        head.addWidget(self.count_badge)
        head.addStretch(1)
        self.search = SearchField("Поиск по магазину, товару, дате или номеру")
        self.search.setFixedWidth(360)
        head.addWidget(self.search)
        refresh = ghost_button("Обновить", "refresh")
        refresh.clicked.connect(self.rebuild)
        head.addWidget(refresh)
        root.addLayout(head)

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setFrameShape(QFrame.NoFrame)
        self.scroll.setStyleSheet("background: transparent;")
        self.list_widget = QWidget()
        self.list_layout = QVBoxLayout(self.list_widget)
        self.list_layout.setContentsMargins(0, 0, 0, 0)
        self.list_layout.setSpacing(4)
        self.list_layout.addStretch(1)
        self.scroll.setWidget(self.list_widget)
        root.addWidget(self.scroll, 1)

        self.search.textChanged.connect(lambda _t: self.rebuild())
        self.rebuild()

    def rebuild(self) -> None:
        while self.list_layout.count() > 1:
            item = self.list_layout.takeAt(0)
            if item.widget():
                item.widget().deleteLater()
        query = self.search.text().strip().lower()
        records = [r for r in core.load_history() if core.history_matches(r, query)]
        self.count_badge.setText(
            f"{len(records)} {core._plural(len(records), ('запись', 'записи', 'записей'))}")

        if not records:
            label = QLabel("Пока ни одной накладной." if not query
                           else "Ничего не нашлось. Проверьте написание.")
            label.setObjectName("muted")
            label.setAlignment(Qt.AlignCenter)
            self.list_layout.insertWidget(0, label)
            return

        current_day = None
        for record in records:
            day_key = str(record.get("created", ""))[:10]
            if day_key != current_day:
                current_day = day_key
                self.list_layout.insertWidget(
                    self.list_layout.count() - 1, self._day_header(record))
            self.list_layout.insertWidget(
                self.list_layout.count() - 1, self._record_row(record))

    def _day_header(self, record: dict) -> QWidget:
        date = core._record_date(record)
        block = QWidget()
        block.setObjectName("dayHeader")
        box = QHBoxLayout(block)
        box.setContentsMargins(12, 12, 12, 6)
        label = QLabel(f"{date.day} {core.MONTHS_RU[date.month - 1]} {date.year}, "
                       f"{core.WEEKDAYS_RU[date.weekday()]}")
        label.setObjectName("muted")
        label.setStyleSheet("font-weight: 600;")
        box.addWidget(label)
        box.addStretch(1)
        summary = ghost_button("Итог дня", "printer")
        summary.clicked.connect(lambda _c=False, rec=record: self._day_summary(rec))
        box.addWidget(summary)
        return block

    def _day_summary(self, record: dict) -> None:
        """Печатный итог за день: коробки по товарам, по порядку прайса."""
        import tempfile
        date = core._record_date(record)
        rows = core.day_totals(date.strftime("%Y-%m-%d"))
        if not rows:
            show_message(self, "За этот день пусто",
                         "В этот день накладных с товарами нет.", kind="info")
            return
        html = core.build_day_summary_html(date, rows)
        try:
            handle, path = tempfile.mkstemp(prefix="Итог_", suffix=".html")
            with os.fdopen(handle, "w", encoding="utf-8") as file:
                file.write(html)
        except OSError as error:
            show_message(self, "Не удалось сохранить итог", str(error), kind="error")
            return
        if not core.open_in_browser(path):
            show_message(self, "Не удалось открыть итог",
                         f"Файл сохранён: {path}", kind="error")

    def _record_row(self, record: dict) -> QWidget:
        date = core._record_date(record)
        number = int(record.get("number", 0) or 0)
        buyer = str(record.get("buyer", ""))
        total = float(record.get("total", 0) or 0)
        weight = record.get("total_weight")
        weight_text = f"  ·  вес {core.format_weight(weight, suffix=True)}" if weight else ""

        row = QWidget()
        row.setObjectName("recordRow")
        box = QHBoxLayout(row)
        box.setContentsMargins(12, 10, 12, 10)
        box.setSpacing(12)

        badge = widgets.NumBadge(f"№{number}")
        badge.setFixedSize(52, 28)
        box.addWidget(badge)

        info = QVBoxLayout()
        info.setSpacing(2)
        name = QLabel(buyer)
        name.setStyleSheet("font-weight: 700;")
        info.addWidget(name)
        sub = QLabel(f"{date.strftime('%H:%M')}  ·  {core.format_money(total)} руб."
                     f"{weight_text}")
        sub.setObjectName("muted")
        sub.setStyleSheet("font-size: 12px;")
        info.addWidget(sub)
        box.addLayout(info, 1)

        open_btn = ghost_button("Открыть", "docs")
        open_btn.clicked.connect(lambda _c=False, r=record: self._open(r, False))
        box.addWidget(open_btn)
        print_btn = ghost_button("Печать", "printer")
        print_btn.clicked.connect(lambda _c=False, r=record: self._open(r, True))
        box.addWidget(print_btn)
        return row

    def _open(self, record: dict, auto_print: bool = False) -> None:
        try:
            if auto_print:
                path = core.record_print_copy(record)
            else:
                path = core.record_html_path(record)
            if path and core.open_in_browser(path):
                return
            raise RuntimeError("браузер не открылся")
        except Exception as error:
            show_message(self, "Не удалось открыть накладную",
                         f"Накладная № {record.get('number')}\n\n{error}", kind="error")


# ------------------------------------------------------------- товары

class ProductsPage(QWidget):
    """Справочник товаров: просмотр и открытие в Excel."""

    navigate = Signal(str)

    def __init__(self, on_changed: Optional[Callable] = None, parent=None):
        super().__init__(parent)
        self._on_changed = on_changed
        root = QVBoxLayout(self)
        root.setContentsMargins(20, 16, 20, 16)
        root.setSpacing(12)

        head = QHBoxLayout()
        head.setSpacing(12)
        back = ghost_button("Назад", "arrow")
        back.clicked.connect(lambda: self.navigate.emit("invoice"))
        head.addWidget(back)
        title = QLabel("Товары")
        title.setObjectName("pageTitle")
        head.addWidget(title)
        self.count_badge = Badge("0 товаров")
        head.addWidget(self.count_badge)
        head.addStretch(1)
        open_btn = ghost_button("Открыть в Excel", "docs")
        open_btn.clicked.connect(self._open_excel)
        head.addWidget(open_btn)
        reload_btn = ghost_button("Обновить", "refresh")
        reload_btn.clicked.connect(self.reload)
        head.addWidget(reload_btn)
        root.addLayout(head)

        self.table = QTableWidget(0, 4)
        self.table.setHorizontalHeaderLabels(
            ["Наименование", "Кг за коробку", "Цена за 1 кг", "Цена за коробку"])
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.table.setColumnWidth(1, 160)   # Кг за коробку
        self.table.setColumnWidth(2, 160)   # Цена за 1 кг
        self.table.setColumnWidth(3, 170)   # Цена за коробку
        self.table.setEditTriggers(QAbstractItemView.DoubleClicked
                                   | QAbstractItemView.EditKeyPressed)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.verticalHeader().setVisible(False)
        self._loading = False
        self.table.itemChanged.connect(self._on_item_changed)
        hint = QLabel("Двойной клик по ячейке «Кг за коробку» или «Цена за коробку» "
                      "— и можно менять значения прямо здесь.")
        hint.setObjectName("muted")
        root.addWidget(hint)
        root.addWidget(self.table, 1)
        self.reload()

    def reload(self) -> None:
        path = core.external_path(core.PRODUCTS_FILE)
        if not os.path.exists(path):
            try:
                core.create_products_template(path)
            except OSError:
                show_message(self, "Распакируйте архив",
                             "Программа запущена прямо из архива — файлы создать "
                             "не удалось.\nРаспакируйте архив в постоянную папку "
                             "и запускайте программу оттуда.", kind="error")
        products = core.load_products(path)
        self._loading = True
        self.table.setRowCount(len(products))
        for row, product in enumerate(products):
            kg = (core.format_qty(product.weight) if product.weight > 0 else "—")
            per_kg = (core.format_money(product.price / product.weight)
                      if product.weight > 0 else "—")
            values = (product.name, kg, per_kg,
                      core.format_money(product.price))
            for col, text in enumerate(values):
                item = QTableWidgetItem(text)
                if col not in (1, 3):
                    item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                self.table.setItem(row, col, item)
        self._loading = False
        self.count_badge.setText(
            f"{len(products)} {core._plural(len(products), ('товар', 'товара', 'товаров'))}")
        if self._on_changed:
            self._on_changed()

    def _on_item_changed(self, item) -> None:
        if self._loading:
            return
        row, col = item.row(), item.column()
        if col not in (1, 3):
            return
        name_item = self.table.item(row, 0)
        if name_item is None:
            return
        name = name_item.text()
        kg_item = self.table.item(row, 1)
        price_item = self.table.item(row, 3)
        weight = core.parse_number(kg_item.text() if kg_item else None)
        price = core.parse_number(price_item.text() if price_item else None)
        if weight is None or weight < 0 or price is None or price < 0:
            show_message(self, "Неверное число",
                         "Впишите число: кг — например 2 или 0,625, "
                         "цену — например 630 или 1 234,50.", kind="error")
            self.reload()   # возвращаем прежние значения
            return
        path = core.external_path(core.PRODUCTS_FILE)
        if not core.save_product_price(path, name, weight, price):
            show_message(self, "Не сохранилось",
                         "Не удалось записать изменения в products.xlsx. "
                         "Проверьте, не открыт ли файл в Excel.", kind="error")
            self.reload()
            return
        self._loading = True
        per_kg_item = self.table.item(row, 2)
        if per_kg_item is not None:
            per_kg_item.setText(core.format_money(price / weight) if weight > 0 else "—")
        kg_item.setText(core.format_qty(weight) if weight > 0 else "—")
        price_item.setText(core.format_money(price))
        self._loading = False
        if self._on_changed:
            self._on_changed()

    def _open_excel(self) -> None:
        core.open_in_browser(core.external_path(core.PRODUCTS_FILE))


# ------------------------------------------------------------- покупатели

class BuyersPage(QWidget):
    """Покупатели: список, добавление, открытие справочника."""

    navigate = Signal(str)

    def __init__(self, settings: dict, parent=None):
        super().__init__(parent)
        self.settings = settings
        root = QVBoxLayout(self)
        root.setContentsMargins(20, 16, 20, 16)
        root.setSpacing(12)

        head = QHBoxLayout()
        head.setSpacing(12)
        back = ghost_button("Назад", "arrow")
        back.clicked.connect(lambda: self.navigate.emit("invoice"))
        head.addWidget(back)
        title = QLabel("Покупатели")
        title.setObjectName("pageTitle")
        head.addWidget(title)
        self.count_badge = Badge("0 покупателей")
        head.addWidget(self.count_badge)
        head.addStretch(1)
        add_btn = pill_button("Новый покупатель", "plus")
        add_btn.clicked.connect(self.add_buyer)
        head.addWidget(add_btn)
        del_btn = ghost_button("Удалить", "cross")
        del_btn.clicked.connect(self.delete_buyer)
        head.addWidget(del_btn)
        open_btn = ghost_button("Открыть в Excel", "docs")
        open_btn.clicked.connect(
            lambda: core.open_in_browser(core.external_path(core.BUYERS_FILE)))
        head.addWidget(open_btn)
        root.addLayout(head)

        self.table = QTableWidget(0, 3)
        self.table.setHorizontalHeaderLabels(
            ["Покупатель", "Телефон", "Дни"])
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.table.verticalHeader().setVisible(False)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setEditTriggers(QAbstractItemView.DoubleClicked
                                   | QAbstractItemView.EditKeyPressed)
        self._loading = False
        self.table.itemChanged.connect(self._on_rename)
        hint = QLabel("Двойной клик по названию — можно переименовать, "
                      "кнопка «Удалить» убирает выбранного покупателя. "
                      "Телефоны и дни — справочно, правятся в Excel.")
        hint.setObjectName("muted")
        root.addWidget(hint)
        root.addWidget(self.table, 1)
        self.reload()

    def reload(self) -> None:
        self._loading = True
        self.table.setRowCount(0)
        info = {name: (phone, days) for name, phone, days
                in core.load_buyers_full(core.external_path(core.BUYERS_FILE))}
        xlsx = buyer_values()
        added = [str(b) for b in self.settings.get("buyers", []) if str(b).strip()]
        for name in xlsx:
            self._append_row("xlsx", name, *info.get(name, ("", "")))
        for name in added:
            self._append_row("settings", name, "", "")
        total = len(xlsx) + len(added)
        self.count_badge.setText(
            f"{total} {core._plural(total, ('покупатель', 'покупателя', 'покупателей'))}")
        self._loading = False

    def _append_row(self, source: str, name: str, phone: str, days: str) -> None:
        row = self.table.rowCount()
        self.table.insertRow(row)
        item = QTableWidgetItem(name)
        item.setData(Qt.UserRole, (source, name))
        item.setToolTip("из файла buyers.xlsx" if source == "xlsx"
                        else "добавлен в программе")
        self.table.setItem(row, 0, item)
        for col, text in ((1, phone), (2, days)):
            cell = QTableWidgetItem(text)
            cell.setFlags(cell.flags() & ~Qt.ItemIsEditable)
            self.table.setItem(row, col, cell)

    def add_buyer(self) -> None:
        name = ask_text(self, "Новый покупатель",
                        "Название магазина или ИП:", "")
        if not name:
            return
        name = " ".join(name.split())
        path = core.external_path(core.BUYERS_FILE)
        if not os.path.exists(path):
            try:
                core.create_buyers_template(path)
            except OSError:
                pass
        if core.add_buyer_row(path, name):
            self.reload()
            return
        # файл недоступен — сохраняем в настройках, как раньше
        buyers = [str(b) for b in self.settings.get("buyers", []) if str(b).strip()]
        if name.lower() not in (b.lower() for b in buyers):
            buyers.insert(0, name)
        self.settings["buyers"] = buyers[:40]
        core.save_settings(self.settings)
        self.reload()

    def delete_buyer(self) -> None:
        row = self.table.currentRow()
        if row < 0 or self.table.item(row, 0) is None:
            show_message(self, "Кого удалить?",
                         "Сначала выберите покупателя в списке.", kind="info")
            return
        source, name = self.table.item(row, 0).data(Qt.UserRole)
        if source == "xlsx":
            core.delete_buyer_row(core.external_path(core.BUYERS_FILE), name)
        else:
            buyers = [str(b) for b in self.settings.get("buyers", []) if str(b).strip()]
            self.settings["buyers"] = [b for b in buyers if b != name]
            core.save_settings(self.settings)
        self.reload()

    def _on_rename(self, item) -> None:
        if self._loading or item.column() != 0:
            return
        source, old = item.data(Qt.UserRole)
        if source is None:
            return
        new = " ".join(item.text().split())
        if not new:
            item.setText(old)
            return
        if new == old:
            return
        if source == "xlsx":
            if not core.rename_buyer_row(core.external_path(core.BUYERS_FILE), old, new):
                item.setText(old)
                return
        else:
            buyers = [str(b) for b in self.settings.get("buyers", []) if str(b).strip()]
            self.settings["buyers"] = [new if b == old else b for b in buyers]
            core.save_settings(self.settings)
        item.setData(Qt.UserRole, (source, new))
        self.reload()


# ------------------------------------------------------------- настройки

class SettingsPage(QWidget):
    """Настройки: тема, номер накладной, папка данных, о программе."""

    navigate = Signal(str)
    theme_selected = Signal(str)

    def __init__(self, settings: dict, on_restored=None, parent=None):
        super().__init__(parent)
        self.settings = settings
        self._on_restored = on_restored
        root = QVBoxLayout(self)
        root.setContentsMargins(20, 16, 20, 16)
        root.setSpacing(12)

        head = QHBoxLayout()
        back = ghost_button("Назад", "arrow")
        back.clicked.connect(lambda: self.navigate.emit("invoice"))
        head.addWidget(back)
        title = QLabel("Настройки")
        title.setObjectName("pageTitle")
        head.addWidget(title)
        head.addStretch(1)
        root.addLayout(head)

        form = QHBoxLayout()
        form.setSpacing(12)

        theme_card = QFrame()
        theme_card.setObjectName("card")
        theme_box = QVBoxLayout(theme_card)
        theme_box.setContentsMargins(18, 14, 18, 14)
        theme_box.setSpacing(8)
        label = QLabel("Тема оформления")
        label.setObjectName("statLabel")
        theme_box.addWidget(label)
        self.theme_combo = QComboBox()
        self.theme_combo.addItems(["Тёмная", "Светлая"])
        self.theme_combo.setCurrentIndex(1 if settings.get("theme") == "light" else 0)
        self.theme_combo.currentIndexChanged.connect(self._theme_changed)
        style_field(self.theme_combo)
        theme_box.addWidget(self.theme_combo)
        form.addWidget(theme_card, 1)

        number_card = QFrame()
        number_card.setObjectName("card")
        number_box = QVBoxLayout(number_card)
        number_box.setContentsMargins(18, 14, 18, 14)
        number_box.setSpacing(8)
        label2 = QLabel("Номер следующей накладной")
        label2.setObjectName("statLabel")
        number_box.addWidget(label2)
        self.number_spin = QSpinBox()
        self.number_spin.setRange(1, 999999)
        try:
            self.number_spin.setValue(int(settings.get("last_number", 0) or 0) + 1)
        except (TypeError, ValueError):
            self.number_spin.setValue(1)
        self.number_spin.valueChanged.connect(self._number_changed)
        style_field(self.number_spin)
        number_box.addWidget(self.number_spin)
        form.addWidget(number_card, 1)

        files_card = QFrame()
        files_card.setObjectName("card")
        files_box = QVBoxLayout(files_card)
        files_box.setContentsMargins(18, 14, 18, 14)
        files_box.setSpacing(8)
        label3 = QLabel("Файлы и папки")
        label3.setObjectName("statLabel")
        files_box.addWidget(label3)
        for text, icon, handler in (
                ("Открыть папку с данными", "box", self._open_folder),
                ("Открыть прайс-лист", "docs",
                 lambda: core.open_in_browser(core.external_path(core.PRODUCTS_FILE))),
                ("Открыть инструкцию", "docs", self._open_manual)):
            button = ghost_button(text, icon)
            button.clicked.connect(handler)
            files_box.addWidget(button)
        form.addWidget(files_card, 1)

        backup_card = QFrame()
        backup_card.setObjectName("card")
        backup_box = QVBoxLayout(backup_card)
        backup_box.setContentsMargins(18, 14, 18, 14)
        backup_box.setSpacing(8)
        label4 = QLabel("Резервная копия")
        label4.setObjectName("statLabel")
        backup_box.addWidget(label4)
        for text, icon, handler in (
                ("Сделать копию", "box", self._make_backup),
                ("Восстановить из копии", "history", self._restore_backup),
                ("Открыть папку копий", "docs", self._open_backups)):
            button = ghost_button(text, icon)
            button.clicked.connect(handler)
            backup_box.addWidget(button)
        form.addWidget(backup_card, 1)

        root.addLayout(form)

        about = QLabel(f"{core.APP_TITLE}\nВерсия: {theme.VERSION}  ·  "
                       f"{core.SUPPLIER_NAME}\n"
                       "Печать накладных на А4 с линией отреза.")
        about.setObjectName("muted")
        about.setStyleSheet("font-size: 13px;")
        root.addWidget(about)
        root.addStretch(1)

    def _theme_changed(self, index: int) -> None:
        self.theme_selected.emit("light" if index == 1 else "dark")

    def _number_changed(self, value: int) -> None:
        self.settings["last_number"] = max(0, value - 1)
        core.save_settings(self.settings)

    def _open_folder(self) -> None:
        core.open_in_browser(core.external_path(""))

    def _open_manual(self) -> None:
        core.open_in_browser(core.external_path("ИНСТРУКЦИЯ.html"))

    # --- резервные копии -------------------------------------------------

    def _make_backup(self) -> None:
        path = core.make_backup()
        if path:
            show_message(self, "Копия создана",
                         f"Все данные сохранены в файл:\n{path}\n\n"
                         "Товары, покупатели, настройки и история накладных.",
                         kind="info")
        else:
            show_message(self, "Не удалось создать копию",
                         "Проверьте, что программа лежит не в защищённой "
                         "папке (например, перенесите её на Рабочий стол).",
                         kind="error")

    def _restore_backup(self) -> None:
        source = core.latest_backup()
        if not source:
            show_message(self, "Копий пока нет",
                         "Сначала нажмите «Сделать копию».", kind="info")
            return
        if not ask_yes_no(self, "Восстановить данные?",
                          f"Будет загружена копия:\n{source}\n\n"
                          "Текущие товары, покупатели и история будут "
                          "заменены данными из копии. Продолжить?"):
            return
        restored = core.restore_backup(source)
        if restored:
            if self._on_restored is not None:
                self._on_restored()
            show_message(self, "Данные восстановлены",
                         f"Копия загружена:\n{restored}", kind="info")
        else:
            show_message(self, "Не удалось восстановить",
                         "Файл копии повреждён или недоступен.", kind="error")

    def _open_backups(self) -> None:
        os.makedirs(core.backup_folder(), exist_ok=True)
        core.open_in_browser(core.backup_folder())

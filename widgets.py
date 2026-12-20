# -*- coding: utf-8 -*-
"""
widgets.py — переиспользуемые виджеты «Вкусняшка» (PySide6).

Иконки-глифы из icons/ раскрашиваются в фиксированные цвета (розовый/золотой/
белый/приглушённый) — одинаково смотрятся в обеих темах, без перекраски.
Свечение (glow) — QGraphicsDropShadowEffect, только на primary, фокусе
и активных элементах (по правилам дизайн-брифа).
"""
from __future__ import annotations

import os
from typing import Dict, Optional, Tuple

from PySide6.QtCore import QObject, QRectF, QSize, Qt, QEvent
from PySide6.QtGui import (QBrush, QColor, QImage, QLinearGradient,
                           QPainter, QPen, QPixmap)
from PySide6.QtWidgets import (QComboBox, QFrame, QGraphicsDropShadowEffect,
                               QHBoxLayout, QLabel, QPushButton, QVBoxLayout,
                               QWidget)

import core

# фиксированные цвета иконок (не зависят от темы)
ICON_ACCENT = "#F42B8F"
ICON_GOLD = "#F5B942"
ICON_WHITE = "#FFFFFF"
ICON_MUTED = "#A98BA2"

_PIX_CACHE: Dict[Tuple[str, str, int], QPixmap] = {}


def tinted_icon(name: str, color: str, size: int) -> QPixmap:
    """Белый глиф icons/<name>.png, окрашенный в color, размер size×size."""
    key = (name, color, size)
    if key in _PIX_CACHE:
        return _PIX_CACHE[key]
    path = core.resource_path(os.path.join("icons", name + ".png"))
    if not os.path.exists(path):
        path = core.external_path(os.path.join("icons", name + ".png"))
    src = QImage(path)
    if src.isNull():
        return QPixmap()
    src = src.convertToFormat(QImage.Format_ARGB32)
    out = QImage(src.size(), QImage.Format_ARGB32)
    out.fill(QColor(0, 0, 0, 0))
    painter = QPainter(out)
    painter.drawImage(0, 0, src)
    painter.setCompositionMode(QPainter.CompositionMode_SourceIn)
    painter.fillRect(out.rect(), QColor(color))
    painter.end()
    out = out.scaled(size, size, Qt.KeepAspectRatio, Qt.SmoothTransformation)
    _PIX_CACHE[key] = QPixmap.fromImage(out)
    return _PIX_CACHE[key]


def set_button_icon(button: QPushButton, name: str, color: str, size: int = 18) -> None:
    button.setIcon(tinted_icon(name, color, size))
    button.setIconSize(QSize(size, size))


# ---------------------------------------------------------------- свечение

def set_glow(widget: QWidget, color: str, radius: int = 26, alpha: int = 120) -> None:
    effect = QGraphicsDropShadowEffect(widget)
    c = QColor(color)
    c.setAlpha(alpha)
    effect.setColor(c)
    effect.setBlurRadius(radius)
    effect.setOffset(0, 0)
    widget.setGraphicsEffect(effect)


def clear_glow(widget: QWidget) -> None:
    widget.setGraphicsEffect(None)


class FocusGlowFilter(QObject):
    """Мягкое свечение поля при фокусе (и только при фокусе)."""

    def __init__(self, parent: QWidget, color: str, radius: int = 24):
        super().__init__(parent)
        self._color = color
        self._radius = radius
        self._target = parent

    def eventFilter(self, obj, event):
        if event.type() == QEvent.FocusIn:
            set_glow(self._target, self._color, self._radius, 110)
        elif event.type() == QEvent.FocusOut:
            clear_glow(self._target)
        return False


def attach_focus_glow(field: QWidget, color: str = "#F42B8F") -> None:
    field.installEventFilter(FocusGlowFilter(field, color))


# ---------------------------------------------------------------- плашки

class Badge(QLabel):
    """Пилюля-бейдж («0 позиций»)."""

    def __init__(self, text: str = "", parent=None):
        super().__init__(text, parent)
        self.setObjectName("badge")
        self.setAlignment(Qt.AlignCenter)


class StatusDot(QLabel):
    """Цветная точка статуса (футер)."""

    def __init__(self, color: str = "#3ECF6E", diameter: int = 8, parent=None):
        super().__init__(parent)
        self._color = color
        self._d = diameter
        self.setFixedSize(diameter + 2, diameter + 2)

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        painter.setPen(Qt.NoPen)
        painter.setBrush(QColor(self._color))
        painter.drawEllipse(1, 1, self._d, self._d)


class ChipIcon(QLabel):
    """Квадратная плашка с глифом: градиентная (accent) или тёмная."""

    def __init__(self, icon: str, size: int = 46, glyph: int = 22,
                 mode: str = "accent", parent=None):
        super().__init__(parent)
        self._icon = icon
        self._size = size
        self._glyph = glyph
        self._mode = mode
        self._glyph_color = ICON_ACCENT
        self.setFixedSize(size, size)

    def set_icon_color(self, color: str) -> None:
        self._glyph_color = color
        self.update()

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        rect = QRectF(0, 0, self._size, self._size).adjusted(0.5, 0.5, -0.5, -0.5)
        radius = int(self._size * 0.28)
        if self._mode == "accent":
            grad = QLinearGradient(0, 0, 0, self._size)
            grad.setColorAt(0.0, QColor("#FE64BC"))
            grad.setColorAt(1.0, QColor("#C2176B"))
            painter.setBrush(QBrush(grad))
            painter.setPen(QPen(QColor(255, 255, 255, 40), 1))
            glyph_color = ICON_WHITE
        else:
            painter.setBrush(QBrush(QColor("#2A1229")))
            painter.setPen(QPen(QColor("#4A2044"), 1))
            glyph_color = self._glyph_color
        painter.drawRoundedRect(rect, radius, radius)
        icon = tinted_icon(self._icon, glyph_color, self._glyph)
        if not icon.isNull():
            painter.drawPixmap((self._size - icon.width()) // 2,
                               (self._size - icon.height()) // 2, icon)


class StatCard(QFrame):
    """Карточка-статистика: иконка + подпись + значение + дельта."""

    def __init__(self, icon: str, label: str, icon_color: str = ICON_ACCENT,
                 parent=None):
        super().__init__(parent)
        self.setObjectName("statCard")
        layout = QHBoxLayout(self)
        layout.setContentsMargins(18, 14, 18, 14)
        layout.setSpacing(14)

        self.chip = ChipIcon(icon, size=46, glyph=22, mode="dark")
        self.chip.set_icon_color(icon_color)
        layout.addWidget(self.chip)

        text_col = QVBoxLayout()
        text_col.setSpacing(2)
        self.label = QLabel(label)
        self.label.setObjectName("statLabel")
        self.value = QLabel("0")
        self.value.setObjectName("statValue")
        row = QHBoxLayout()
        row.setSpacing(10)
        row.addWidget(self.value)
        self.delta = QLabel("")
        self.delta.setObjectName("statDeltaGood")
        row.addWidget(self.delta)
        row.addStretch(1)
        text_col.addWidget(self.label)
        text_col.addLayout(row)
        layout.addLayout(text_col, 1)

    def set_value(self, text: str) -> None:
        self.value.setText(text)

    def set_delta(self, text: str, good: bool = True) -> None:
        self.delta.setText(text)
        self.delta.setObjectName("statDeltaGood" if good else "statDeltaBad")
        style = self.delta.style()
        style.unpolish(self.delta)
        style.polish(self.delta)


# ----------------------------------------------------------------- кнопки

def ghost_button(text: str, icon: Optional[str] = None,
                 icon_color: str = ICON_ACCENT, parent=None) -> QPushButton:
    button = QPushButton(text, parent)
    button.setProperty("kind", "ghost")
    button.setCursor(Qt.PointingHandCursor)
    if icon:
        set_button_icon(button, icon, icon_color, 18)
    return button


def pill_button(text: str, icon: Optional[str] = None, parent=None) -> QPushButton:
    button = QPushButton(text, parent)
    button.setProperty("kind", "pill")
    button.setCursor(Qt.PointingHandCursor)
    if icon:
        set_button_icon(button, icon, ICON_WHITE, 18)
    return button


def primary_button(text: str, icon: Optional[str] = "check", parent=None) -> QPushButton:
    button = QPushButton(text, parent)
    button.setProperty("kind", "primary")
    button.setCursor(Qt.PointingHandCursor)
    if icon:
        set_button_icon(button, icon, ICON_WHITE, 18)   # единый размер значков
    set_glow(button, "#F42B8F", 30, 130)   # glow — только у primary
    return button


def icon_button(icon: str, color: str = ICON_MUTED, size: int = 18,
                kind: str = "icon", tip: str = "", parent=None) -> QPushButton:
    button = QPushButton(parent)
    button.setProperty("kind", kind)
    button.setCursor(Qt.PointingHandCursor)
    set_button_icon(button, icon, color, size)
    button.setFixedSize(38, 32)
    if tip:
        button.setToolTip(tip)
    return button


# ----------------------------------------------------------------- поля

def style_field(widget: QWidget, placeholder: str = "") -> None:
    widget.setMinimumHeight(44)
    if placeholder and hasattr(widget, "setPlaceholderText"):
        widget.setPlaceholderText(placeholder)
    attach_focus_glow(widget)


class FieldComboBox(QComboBox):
    """Выпадающее поле с розовой стрелкой (покупатель, товар)."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setEditable(True)
        self.setInsertPolicy(QComboBox.NoInsert)
        style_field(self)
        self.setMinimumWidth(160)

    def paintEvent(self, event):
        super().paintEvent(event)
        painter = QPainter(self)
        icon = tinted_icon("chevron", ICON_ACCENT, 14)
        if not icon.isNull():
            painter.drawPixmap(self.width() - 26, (self.height() - 14) // 2, icon)

class NumBadge(QLabel):
    """Круглый бейдж номера строки — рисуется вручную (пилюля + белый текст)."""

    def __init__(self, text: str = "1", parent=None):
        super().__init__(text, parent)
        self.setAlignment(Qt.AlignCenter)
        self.setFixedSize(28, 28)

    def paintEvent(self, event):
        from PySide6.QtGui import QFont, QFontMetrics
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        grad = QLinearGradient(0, 0, 0, self.height())
        grad.setColorAt(0.0, QColor("#F42B8F"))
        grad.setColorAt(1.0, QColor("#B0105F"))
        painter.setBrush(QBrush(grad))
        painter.setPen(QPen(QColor(255, 255, 255, 50), 1))
        painter.drawRoundedRect(1, 1, self.width() - 2, self.height() - 2, 9, 9)
        painter.setPen(QPen(QColor("#FFFFFF")))
        font = QFont(self.font())
        font.setBold(True)
        font.setPointSizeF(11.5)
        painter.setFont(font)
        painter.drawText(self.rect(), Qt.AlignCenter, self.text())

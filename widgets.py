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

from PySide6.QtCore import (Property, QEasingCurve, QEvent,
                           QObject, QPropertyAnimation, QRect, QRectF,
                           QSize, Qt, QTimer)
from PySide6.QtGui import (QBrush, QColor, QFont, QFontMetrics, QImage,
                           QLinearGradient, QPainter, QPainterPath, QPen,
                           QPixmap, QTransform)
from PySide6.QtWidgets import (QComboBox, QCompleter, QFrame,
                               QGraphicsDropShadowEffect,
                               QGraphicsOpacityEffect,
                               QHBoxLayout, QLabel, QPushButton, QVBoxLayout,
                               QWidget)

import core
import theme

def _hover_bg(base: QColor) -> QColor:
    """Цвет кнопки при наведении: СВОЙ цвет, но светлее (никогда не темнее).

    Оттенок и насыщенность сохраняются — розовая кнопка светлеет в розовый,
    тёмная — в тёмный, без серого налёта."""
    if base.lightnessF() >= 0.97:   # белая база (светлая тема) — лёгкий розовый тон
        return QColor(250, 238, 245)
    return base.lighter(122)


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


def gradient_icon(name: str, top: str, bottom: str, size: int) -> QPixmap:
    """Глиф, окрашенный вертикальным градиентом (активный пункт меню)."""
    key = (name, top + ">" + bottom, size)
    if key in _PIX_CACHE:
        return _PIX_CACHE[key]
    base = tinted_icon(name, "#FFFFFF", size)   # исходный белый глиф
    out = QImage(base.size(), QImage.Format_ARGB32)
    out.fill(QColor(0, 0, 0, 0))
    painter = QPainter(out)
    painter.drawImage(0, 0, base.toImage())
    painter.setCompositionMode(QPainter.CompositionMode_SourceIn)
    grad = QLinearGradient(0, 0, 0, out.height())
    grad.setColorAt(0.0, QColor(top))
    grad.setColorAt(1.0, QColor(bottom))
    painter.fillRect(out.rect(), grad)
    painter.end()
    _PIX_CACHE[key] = QPixmap.fromImage(out)
    return _PIX_CACHE[key]


def set_button_icon(button: QPushButton, name: str, color: str, size: int = 18) -> None:
    if isinstance(button, ActionButton):
        button.set_icon(name, color, size)
        return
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
        try:
            if event.type() == QEvent.FocusIn:
                set_glow(self._target, self._color, self._radius, 110)
            elif event.type() == QEvent.FocusOut:
                clear_glow(self._target)
        except RuntimeError:
            pass  # виджет уже удалён (выход из приложения)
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
    """Карточка-статистика: иконка + подпись + значение (чистые цифры)."""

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
        row.addStretch(1)
        text_col.addWidget(self.label)
        text_col.addLayout(row)
        layout.addLayout(text_col, 1)

    def set_value(self, text: str) -> None:
        self.value.setText(text)
        self._fit_value()

    def set_delta(self, text: str, good: bool = True) -> None:
        """Дельты со стрелочками и % убраны — картошки показывают чистые цифры."""

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._fit_value()

    def _fit_value(self) -> None:
        """Если число не влезает — слегка уменьшаем шрифт (но не ниже пола).

        Ширина считается от карточки, а не от метки: метка отстаёт от смены
        текста и раньше «съедала» размер цифр (жалоба пользователя)."""
        text = self.value.text()
        available = self.width() - self.chip.width() - 36 - 14
        if available <= 0:
            return  # ещё не разложено — подгонит resizeEvent
        totals = self.objectName() == "totalsCard"
        base = 17.0 if totals else 21.0
        floor = 15.0 if totals else 18.0
        size = base
        while size > floor:
            font = QFont(self.value.font())
            font.setPixelSize(int(round(size)))
            if QFontMetrics(font).horizontalAdvance(text) <= available - 2:
                break
            size -= 0.5
        if size >= base - 0.01:
            self.value.setStyleSheet("")      # штатный размер из темы
        else:
            self.value.setStyleSheet(f"font-size: {size:.1f}px;")


# ----------------------------------------------------------------- кнопки

class ActionButton(QPushButton):
    """Кнопка: фон + иконка + текст одной группой строго по центру.

    Qt сам по умолчанию центрирует текст в остатке после иконки — поэтому
    значки «плывут». Здесь группа рисуется вручную и всегда симметрична.
    """

    def __init__(self, text: str = "", icon: str = "", kind: str = "ghost",
                 icon_color: str = ICON_WHITE, glyph: int = 18, parent=None):
        super().__init__(text, parent)
        self._kind = kind
        self._icon_color = icon_color
        self._glyph = glyph
        self._pix = tinted_icon(icon, icon_color, glyph) if icon else QPixmap()
        self.setCursor(Qt.PointingHandCursor)
        self.setAttribute(Qt.WA_Hover, True)
        # --- анимации: сжатие при нажатии, блик при наведении, свечение ---
        self._scale = 1.0    # масштаб кнопки («резинка» при нажатии)
        self._shine = -0.2   # положение полосы блика (-0.2..1.2, вне зоны = выкл)
        self._glow = 0.0     # яркость «змейки» по контуру 0..1
        self._snake = 0.0    # положение головы «змейки» по периметру (0..1)
        self._anims: Dict[str, QPropertyAnimation] = {}

    # свойства, которыми управляют QPropertyAnimation
    def get_scale(self) -> float:
        return self._scale

    def set_scale(self, value: float) -> None:
        self._scale = value
        self.update()

    anim_scale = Property(float, get_scale, set_scale)

    def get_shine(self) -> float:
        return self._shine

    def set_shine(self, value: float) -> None:
        self._shine = value
        self.update()

    anim_shine = Property(float, get_shine, set_shine)

    def get_glow(self) -> float:
        return self._glow

    def set_glow(self, value: float) -> None:
        self._glow = value
        self.update()

    anim_glow = Property(float, get_glow, set_glow)

    def get_snake(self) -> float:
        return self._snake

    def set_snake(self, value: float) -> None:
        self._snake = value
        self.update()

    anim_snake = Property(float, get_snake, set_snake)

    def _current(self, prop: str) -> float:
        return {"anim_scale": self._scale, "anim_shine": self._shine,
                "anim_glow": self._glow, "anim_snake": self._snake}[prop]

    def _animate(self, prop: str, end: float, duration: int,
                 easing=QEasingCurve.OutCubic, start: Optional[float] = None) -> None:
        anim = self._anims.get(prop)
        if anim is None:
            anim = QPropertyAnimation(self, prop.encode(), self)
            self._anims[prop] = anim
        anim.stop()
        anim.setDuration(duration)
        anim.setEasingCurve(easing)
        anim.setStartValue(self._current(prop) if start is None else start)
        anim.setEndValue(end)
        anim.start()

    def _snake_loop(self) -> QPropertyAnimation:
        """Бесконечный пробег «змейки» по контуру, пока курсор над кнопкой."""
        anim = self._anims.get("anim_snake")
        if anim is None:
            anim = QPropertyAnimation(self, b"anim_snake", self)
            anim.setDuration(1400)
            anim.setLoopCount(-1)
            anim.setEasingCurve(QEasingCurve.Linear)
            anim.setStartValue(0.0)
            anim.setEndValue(1.0)
            self._anims["anim_snake"] = anim
        return anim

    def _draw_snake(self, painter: QPainter, rect: QRectF, radius: float) -> None:
        """Тонкая светящаяся полоска с хвостом бежит по периметру кнопки."""
        path = QPainterPath()
        path.addRoundedRect(rect, radius, radius)
        painter.setPen(Qt.NoPen)
        steps = 18
        head = self._snake % 1.0
        for i in range(steps):
            t = (head - i * 0.012) % 1.0
            pt = path.pointAtPercent(t)
            fade = 1.0 - i / steps
            alpha = int(210 * fade * self._glow)
            color = QColor(255, 255, 255, alpha) if i < 3 else QColor(254, 100, 188, alpha)
            painter.setBrush(color)
            r = 1.7 if i < 3 else 1.3
            painter.drawEllipse(QRectF(pt.x() - r, pt.y() - r, r * 2, r * 2))

    def set_icon(self, icon: str, color: Optional[str] = None,
                 glyph: Optional[int] = None) -> None:
        if color is not None:
            self._icon_color = color
        if glyph is not None:
            self._glyph = glyph
        self._pix = tinted_icon(icon, self._icon_color, self._glyph) if icon else QPixmap()
        self.update()

    def _bold_metrics(self):
        font = QFont(self.font()); font.setBold(True)
        return QFontMetrics(font)

    def _text_extent(self):
        """(ширина текста, кол-во строк) по жирному шрифту — как при рисовании."""
        text = self.text()
        if not text:
            return 0, 0
        fm = self._bold_metrics()
        paragraphs = text.split("\n")
        w = max((fm.horizontalAdvance(p) for p in paragraphs), default=0) + 4
        return w, len(paragraphs)

    def sizeHint(self):
        base = super().sizeHint()
        text_w, nlines = self._text_extent()
        has_pix = not self._pix.isNull()
        gap = 8 if (has_pix and self.text()) else 0
        width = (self._pix.width() if has_pix else 0) + gap + text_w + 24
        height = max(40, nlines * self._bold_metrics().height() + 12)
        return QSize(max(width, base.width()), max(height, base.height(), 40))

    def minimumSizeHint(self):
        return self.sizeHint()

    def enterEvent(self, event):
        self._animate("anim_glow", 1.0, 250)                       # «змейка» проявляется
        self._snake_loop().start()
        self._animate("anim_shine", 1.2, 380,                      # блик — один проход
                      QEasingCurve.Linear, start=-0.2)
        self.update(); super().enterEvent(event)

    def leaveEvent(self, event):
        self._animate("anim_glow", 0.0, 250)                       # «змейка» плавно гаснет
        if "anim_snake" in self._anims:
            self._anims["anim_snake"].stop()
        self.update(); super().leaveEvent(event)

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton and self.isEnabled():
            self._animate("anim_scale", 0.95, 120)                 # продавливание
        self.update(); super().mousePressEvent(event)

    def mouseReleaseEvent(self, event):
        self._animate("anim_scale", 1.0, 220, QEasingCurve.OutBack)  # отдача-«резинка»
        self.update(); super().mouseReleaseEvent(event)

    def paintEvent(self, event):
        p = theme.current()
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        if not self.isEnabled():
            painter.setOpacity(0.45)

        rect = QRectF(self.rect()).adjusted(1, 1, -1, -1)
        hover = self.underMouse()
        down = self.isDown()
        radius = rect.height() / 2 if self._kind in (
            "pill", "primary", "ghost", "round", "close") else 10

        # сжатие при нажатии («резинка»)
        if abs(self._scale - 1.0) > 0.001:
            cx, cy = self.width() / 2.0, self.height() / 2.0
            painter.translate(cx, cy)
            painter.scale(self._scale, self._scale)
            painter.translate(-cx, -cy)

        if self._kind == "ghost":
            base = QColor(p["panel"])
            painter.setBrush(_hover_bg(base) if hover else base)
            painter.setPen(QPen(QColor(p["border"]).lighter(118) if hover
                                else QColor(p["border"]), 1))
        elif self._kind == "primary":
            grad = QLinearGradient(0, 0, 0, self.height())
            top = QColor("#FE64BC")
            bottom = QColor(p["accent"])
            if hover:
                top, bottom = top.lighter(116), bottom.lighter(116)
            if down:
                top, bottom = bottom, top
            grad.setColorAt(0.0, top); grad.setColorAt(1.0, bottom)
            painter.setBrush(QBrush(grad)); painter.setPen(Qt.NoPen)
        elif self._kind == "pill":
            grad = QLinearGradient(0, 0, 0, self.height())
            top = QColor(p["accent_hi"])
            bottom = QColor(p["accent"])
            if hover:
                top, bottom = top.lighter(114), bottom.lighter(114)
            grad.setColorAt(0.0, top); grad.setColorAt(1.0, bottom)
            painter.setBrush(QBrush(grad)); painter.setPen(Qt.NoPen)
        elif self._kind == "round":
            grad = QLinearGradient(0, 0, 0, self.height())
            top = QColor("#FE64BC"); bottom = QColor(p["accent"])
            if hover:
                top, bottom = top.lighter(116), bottom.lighter(116)
            grad.setColorAt(0.0, top); grad.setColorAt(1.0, bottom)
            painter.setBrush(QBrush(grad))
            painter.setPen(QPen(QColor(255, 255, 255, 60), 1))
            radius = rect.height() / 2
        elif self._kind == "close":
            painter.setBrush(QColor(p["red"] if hover else Qt.transparent))
            painter.setPen(Qt.NoPen)
        else:  # icon / maximize и пр.
            painter.setBrush(QColor(255, 255, 255, 36) if hover else Qt.transparent)
            painter.setPen(Qt.NoPen)
        painter.drawRoundedRect(rect, radius, radius)

        # --- иконка + текст одной группой по центру ---
        has_pix = not self._pix.isNull()
        text = self.text()
        font = QFont(self.font()); font.setBold(True)
        fm = QFontMetrics(font)
        gap = 8 if (has_pix and text) else 0
        max_text_w = max(40, self.width() - (self._glyph + gap if has_pix else 0) - 24)
        lines: list = []
        for paragraph in text.split("\n"):
            cur = ""
            for word in paragraph.split():
                trial = (cur + " " + word).strip()
                if cur and fm.horizontalAdvance(trial) > max_text_w:
                    lines.append(cur)
                    cur = word
                else:
                    cur = trial
            lines.append(cur)
        text_w = max((fm.horizontalAdvance(line) for line in lines), default=0) + 4 if text else 0
        line_h = fm.height()
        text_h = line_h * len(lines) if text else 0
        group_w = (self._pix.width() if has_pix else 0) + gap + text_w
        x = (self.width() - group_w) / 2

        if has_pix:
            painter.drawPixmap(int(x), int((self.height() - self._pix.height()) / 2), self._pix)
            x += self._pix.width() + gap

        if text:
            if self._kind in ("pill", "primary", "round"):
                color = QColor("#FFFFFF")
            elif self._kind in ("icon", "close"):
                color = QColor(self._icon_color)
            else:
                color = QColor(p["text"])
            painter.setPen(QPen(color))
            painter.setFont(font)
            y0 = (self.height() - text_h) / 2
            for i, line in enumerate(lines):
                painter.drawText(QRect(int(x), int(y0 + i * line_h),
                                       int(text_w), int(line_h)),
                                 int(Qt.AlignCenter), line)

        # световой блик: один проход полосы по кнопке при наведении
        if -0.19 < self._shine < 1.19 and self.isEnabled():
            path = QPainterPath()
            path.addRoundedRect(rect, radius, radius)
            painter.setClipPath(path)
            band = rect.width() * 0.4
            pos = (self._shine + 0.2) / 1.4
            x0 = rect.left() - band + (rect.width() + band * 2) * pos
            grad = QLinearGradient(x0, rect.top(), x0 + band * 0.55, rect.bottom())
            grad.setColorAt(0.0, QColor(255, 255, 255, 0))
            grad.setColorAt(0.5, QColor(255, 255, 255, 50))
            grad.setColorAt(1.0, QColor(255, 255, 255, 0))
            painter.setClipping(True)
            painter.fillRect(rect, grad)
            painter.setClipping(False)

        # тонкая световая «змейка» бежит по контуру кнопки
        if self._glow > 0.01 and self.isEnabled():
            self._draw_snake(painter, rect, radius)


def ghost_button(text: str, icon: Optional[str] = None,
                 icon_color: str = ICON_ACCENT, parent=None) -> ActionButton:
    return ActionButton(text, icon or "", kind="ghost",
                        icon_color=icon_color, parent=parent)


def pill_button(text: str, icon: Optional[str] = None, parent=None) -> ActionButton:
    return ActionButton(text, icon or "", kind="pill",
                        icon_color=ICON_WHITE, parent=parent)


def primary_button(text: str, icon: Optional[str] = "check", parent=None) -> ActionButton:
    button = ActionButton(text, icon or "", kind="primary",
                          icon_color=ICON_WHITE, parent=parent)
    set_glow(button, "#F42B8F", 30, 130)   # glow — только у primary
    return button


def icon_button(icon: str, color: str = ICON_MUTED, size: int = 18,
                kind: str = "icon", tip: str = "", parent=None) -> ActionButton:
    button = ActionButton("", icon, kind=kind, icon_color=color, glyph=size,
                          parent=parent)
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
        completer = QCompleter(self)
        completer.setCompletionMode(QCompleter.PopupCompletion)
        completer.setCaseSensitivity(Qt.CaseInsensitive)
        completer.setFilterMode(Qt.MatchContains)   # «маф» → все совпадения
        completer.popup().setObjectName("suggestions")
        completer.setModel(self.model())            # без модели подсказки пустые
        completer.setCompletionColumn(0)
        self.setCompleter(completer)
        for popup in (completer.popup(), self.view().window()):
            popup.setAttribute(Qt.WA_TranslucentBackground, True)

    def paintEvent(self, event):
        super().paintEvent(event)
        painter = QPainter(self)
        icon = tinted_icon("chevron", ICON_ACCENT, 14)
        if not icon.isNull():
            painter.drawPixmap(self.width() - 26, (self.height() - 14) // 2, icon)

    def wheelEvent(self, event):
        # колесо НЕ меняет товар/покупателя — иначе случайная прокрутка портит строки
        event.ignore()

    def mousePressEvent(self, event):
        super().mousePressEvent(event)
        # клик по полю — сразу выпадающий список (а не только по стрелке)
        if self.count() > 0 and not self.view().isVisible():
            self.showPopup()

class EdgeToggle(QPushButton):
    """Кнопка-шеврон на краю бокового меню: свернуть/развернуть (как в NEXUS).

    Шеврон поворачивается анимацией и всегда смотрит ТУДА, куда уедет панель:
    «‹» — свернуть влево, «›» — развернуть вправо."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setFixedSize(26, 26)
        self.setCursor(Qt.PointingHandCursor)
        self._turn = 0.0      # 0 = «‹» (свернуть), 180 = «›» (развернуть)
        self._scale = 1.0
        self._pix = tinted_icon("navtoggle", "#D8C4D2", 13)
        self.setToolTip("Свернуть меню")
        self._anims: Dict[str, QPropertyAnimation] = {}

    def get_turn(self) -> float:
        return self._turn

    def set_turn(self, value: float) -> None:
        self._turn = value
        self.update()

    anim_turn = Property(float, get_turn, set_turn)

    def get_scale(self) -> float:
        return self._scale

    def set_scale(self, value: float) -> None:
        self._scale = value
        self.update()

    anim_scale = Property(float, get_scale, set_scale)

    def _animate(self, prop: str, end: float, duration: int,
                 easing=QEasingCurve.OutCubic) -> None:
        anim = self._anims.get(prop)
        if anim is None:
            anim = QPropertyAnimation(self, prop.encode(), self)
            self._anims[prop] = anim
        anim.stop()
        anim.setDuration(duration)
        anim.setEasingCurve(easing)
        anim.setStartValue(getattr(self, prop))
        anim.setEndValue(end)
        anim.start()

    def set_state(self, collapsed: bool, animate: bool = True) -> None:
        """Поворачивает шеврон в сторону движения панели."""
        self.setToolTip("Развернуть меню" if collapsed else "Свернуть меню")
        target = 180.0 if collapsed else 0.0
        if animate:
            self._animate("anim_turn", target, 220, QEasingCurve.OutCubic)
        else:
            self.set_turn(target)

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton and self.isEnabled():
            self._animate("anim_scale", 0.88, 90)
        super().mousePressEvent(event)

    def mouseReleaseEvent(self, event):
        self._animate("anim_scale", 1.0, 180, QEasingCurve.OutBack)
        super().mouseReleaseEvent(event)

    def paintEvent(self, event):
        p = theme.current()
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        rect = QRectF(self.rect()).adjusted(1, 1, -1, -1)
        hover = self.underMouse()
        painter.setBrush(_hover_bg(QColor(p["card"])) if hover
                         else QColor(p["card"]))
        painter.setPen(QPen(QColor(p["border"]), 1))
        painter.drawRoundedRect(rect, 8, 8)
        if abs(self._scale - 1.0) > 0.001:
            cx, cy = self.width() / 2.0, self.height() / 2.0
            painter.translate(cx, cy)
            painter.scale(self._scale, self._scale)
            painter.translate(-cx, -cy)
        painter.translate(self.width() / 2.0, self.height() / 2.0)
        painter.rotate(self._turn)
        painter.drawPixmap(int(-self._pix.width() / 2),
                           int(-self._pix.height() / 2), self._pix)


class NavButton(QPushButton):
    """Пункт бокового меню: иконка сверху, подпись снизу.

    Активный пункт — розовая градиентная карточка (как на макете),
    неакидный — прозрачный с приглушённой подписью.
    """

    def __init__(self, text: str, icon: str, parent=None):
        super().__init__(text, parent)
        self.setCheckable(True)
        self.setCursor(Qt.PointingHandCursor)
        self.setFixedSize(96, 78)
        self._t = 0.0   # 0 = развёрнут, 1 = свёрнут (см. set_collapse_t)
        # серая иконка — обычное состояние; цветная — у активного пункта
        self._pix_on = tinted_icon(icon, ICON_WHITE, 22)
        self._pix_off = tinted_icon(icon, "#8E8E97", 22)
        self._pix_grad = gradient_icon(icon, "#FE64BC", ICON_ACCENT, 22)
        self._scale = 1.0
        self._shine = -0.2
        self._glow = 0.0
        self._snake = 0.0
        self._anims: Dict[str, QPropertyAnimation] = {}

    def get_scale(self) -> float:
        return self._scale

    def set_scale(self, value: float) -> None:
        self._scale = value
        self.update()

    anim_scale = Property(float, get_scale, set_scale)

    def get_shine(self) -> float:
        return self._shine

    def set_shine(self, value: float) -> None:
        self._shine = value
        self.update()

    anim_shine = Property(float, get_shine, set_shine)

    def get_glow(self) -> float:
        return self._glow

    def set_glow(self, value: float) -> None:
        self._glow = value
        self.update()

    anim_glow = Property(float, get_glow, set_glow)

    def get_snake(self) -> float:
        return self._snake

    def set_snake(self, value: float) -> None:
        self._snake = value
        self.update()

    anim_snake = Property(float, get_snake, set_snake)

    def _current(self, prop: str) -> float:
        return {"anim_scale": self._scale, "anim_shine": self._shine,
                "anim_glow": self._glow, "anim_snake": self._snake}[prop]

    def _animate(self, prop: str, end: float, duration: int,
                 easing=QEasingCurve.OutCubic, start: Optional[float] = None) -> None:
        anim = self._anims.get(prop)
        if anim is None:
            anim = QPropertyAnimation(self, prop.encode(), self)
            self._anims[prop] = anim
        anim.stop()
        anim.setDuration(duration)
        anim.setEasingCurve(easing)
        anim.setStartValue(self._current(prop) if start is None else start)
        anim.setEndValue(end)
        anim.start()

    def _snake_loop(self) -> QPropertyAnimation:
        anim = self._anims.get("anim_snake")
        if anim is None:
            anim = QPropertyAnimation(self, b"anim_snake", self)
            anim.setDuration(1400)
            anim.setLoopCount(-1)
            anim.setEasingCurve(QEasingCurve.Linear)
            anim.setStartValue(0.0)
            anim.setEndValue(1.0)
            self._anims["anim_snake"] = anim
        return anim

    def set_collapse_t(self, t: float) -> None:
        """Плавное сворачивание пункта: t=0 — с подписью, t=1 — только значок.

        Размер и прозрачность подписи меняются вместе с t — без рывков."""
        self._t = max(0.0, min(1.0, t))
        self.setFixedSize(round(96 - 40 * self._t), round(78 - 22 * self._t))
        self.setToolTip(self.text() if self._t > 0.9 else "")
        self.update()

    def enterEvent(self, event):
        # «змейка»-пунктир убран по решению пользователя;
        # при наведении — мягкий розовый ореол (anim_glow)
        self._animate("anim_glow", 1.0, 250)
        self.update(); super().enterEvent(event)

    def leaveEvent(self, event):
        self._animate("anim_glow", 0.0, 250)
        self.update(); super().leaveEvent(event)

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton and self.isEnabled():
            self._animate("anim_scale", 0.95, 120)
        self.update(); super().mousePressEvent(event)

    def mouseReleaseEvent(self, event):
        self._animate("anim_scale", 1.0, 220, QEasingCurve.OutBack)
        self.update(); super().mouseReleaseEvent(event)

    def paintEvent(self, event):
        p = theme.current()
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        rect = QRectF(self.rect()).adjusted(2, 2, -2, -2)
        hover = self.underMouse()

        if abs(self._scale - 1.0) > 0.001:
            cx, cy = self.width() / 2.0, self.height() / 2.0
            painter.translate(cx, cy)
            painter.scale(self._scale, self._scale)
            painter.translate(-cx, -cy)

        # три чётко различимых состояния:
        # обычное — тёмная карточка; наведение — светлее + розовый ореол;
        # выбранное — мягкая розовая заливка-градиент (не слишком яркая)
        painter.setPen(Qt.NoPen)
        if self.isChecked():
            painter.setBrush(QColor(p["card"]))
            painter.drawRoundedRect(rect, 14, 14)
            grad = QLinearGradient(0, rect.top(), 0, rect.bottom())
            low = QColor(p["accent"]); low.setAlpha(38)
            high = QColor(p["accent"]); high.setAlpha(105)
            grad.setColorAt(0.0, low)
            grad.setColorAt(1.0, high)
            painter.setBrush(grad)
            painter.drawRoundedRect(rect, 14, 14)
            painter.setPen(QPen(QColor(p["accent"]).lighter(128), 1))
            painter.drawRoundedRect(rect, 14, 14)
            halo = QColor(p["accent"]); halo.setAlpha(95)
            painter.setBrush(Qt.NoBrush)
            painter.setPen(QPen(halo, 2.2))
            painter.drawRoundedRect(rect.adjusted(-1.4, -1.4, 1.4, 1.4), 15, 15)
            pix, color = self._pix_on, QColor(p["white"])
        else:
            painter.setBrush(_hover_bg(QColor(p["card"])) if hover
                             else QColor(p["card"]))
            painter.drawRoundedRect(rect, 14, 14)
            pix = self._pix_on if hover else self._pix_off
            color = QColor(p["white"] if hover else p["muted"])
        t = self._t
        icon_y = 13 * (1 - t) + (self.height() - pix.height()) / 2 * t
        painter.drawPixmap(int((self.width() - pix.width()) / 2),
                           int(icon_y), pix)
        if t < 0.99 and self.text():
            painter.save()
            painter.setOpacity(1.0 - t)   # подпись плавно растворяется
            font = QFont(self.font())
            font.setBold(True)
            font.setPointSizeF(10.5)
            painter.setFont(font)
            painter.setPen(QPen(color))
            painter.drawText(QRect(0, 46, self.width(), 22),
                             int(Qt.AlignHCenter | Qt.AlignTop), self.text())
            painter.restore()

        if -0.19 < self._shine < 1.19 and self.isEnabled():
            path = QPainterPath()
            path.addRoundedRect(rect, 14, 14)
            painter.setClipPath(path)
            band = rect.width() * 0.4
            pos = (self._shine + 0.2) / 1.4
            x0 = rect.left() - band + (rect.width() + band * 2) * pos
            grad = QLinearGradient(x0, rect.top(), x0 + band * 0.55, rect.bottom())
            grad.setColorAt(0.0, QColor(255, 255, 255, 0))
            grad.setColorAt(0.5, QColor(255, 255, 255, 50))
            grad.setColorAt(1.0, QColor(255, 255, 255, 0))
            painter.fillRect(rect, grad)

        if self._glow > 0.01 and self.isEnabled():
            # мягкий розовый ореол при наведении (вместо «змейки»-пунктира)
            painter.setBrush(Qt.NoBrush)
            halo = QColor(p["accent"])
            halo.setAlpha(int(120 * self._glow))
            painter.setPen(QPen(halo, 1.8))
            painter.drawRoundedRect(rect, 14, 14)
            halo.setAlpha(int(48 * self._glow))
            painter.setPen(QPen(halo, 3.6))
            painter.drawRoundedRect(rect.adjusted(-1.6, -1.6, 1.6, 1.6), 15, 15)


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


class Toast(QWidget):
    """Компактное уведомление в правом нижнем углу — вместо модальных окон.

    Toast.notify(window, «Товары обновлены!», «Список товаров актуален.», \"success\")
    Показывается ~3 секунды, закрывается крестиком или сам, с плавным проявлением.
    kind: \"success\" | \"info\" | \"error\".
    """

    _current: Optional["Toast"] = None

    def __init__(self, parent: QWidget, title: str, text: str,
                 kind: str = "info"):
        super().__init__(parent)
        p = theme.current()
        color = {"success": "#4ADE80", "error": "#F87171"}.get(kind, "#7DD3FC")
        glyph = {"success": "\u2713", "error": "\u00d7"}.get(kind, "i")
        self._closing = False
        self.setFixedWidth(330)

        root = QHBoxLayout(self)
        root.setContentsMargins(14, 12, 10, 12)
        root.setSpacing(12)
        badge = QLabel(glyph)
        badge.setFixedSize(36, 36)
        badge.setAlignment(Qt.AlignCenter)
        badge.setStyleSheet(
            f"background: {color}; color: #1A0B1E; border-radius: 18px;"
            " font-size: 18px; font-weight: bold;")
        root.addWidget(badge, 0, Qt.AlignTop)
        box = QVBoxLayout()
        box.setSpacing(2)
        t1 = QLabel(title)
        t1.setStyleSheet("color: #FFFFFF; font-size: 14px;"
                         " font-weight: bold; background: transparent;")
        t2 = QLabel(text)
        t2.setStyleSheet("color: #B9A8C4; font-size: 12px;"
                         " background: transparent;")
        t2.setWordWrap(True)
        box.addWidget(t1)
        box.addWidget(t2)
        root.addLayout(box, 1)
        close = QPushButton("\u00d7")
        close.setFixedSize(26, 26)
        close.setCursor(Qt.PointingHandCursor)
        close.setStyleSheet(
            "QPushButton { color: #8E8E97; background: transparent;"
            " border: none; font-size: 16px; }"
            "QPushButton:hover { color: #FFFFFF; }")
        close.clicked.connect(self._dismiss)
        root.addWidget(close, 0, Qt.AlignTop)

        self.setStyleSheet(
            f"Toast {{ background: {p['card']}; border: 1px solid {p['border']};"
            f" border-radius: 10px; }}")

        self._effect = QGraphicsOpacityEffect(self)
        self._effect.setOpacity(0.0)
        self.setGraphicsEffect(self._effect)
        self._anim = QPropertyAnimation(self._effect, b"opacity", self)
        self._anim.setDuration(180)
        self._anim.setStartValue(0.0)
        self._anim.setEndValue(1.0)
        self._anim.start()
        QTimer.singleShot(3200, self._dismiss)

    def _dismiss(self) -> None:
        if self._closing:
            return
        self._closing = True
        self._anim.stop()
        self._anim.setDuration(200)
        self._anim.setStartValue(self._effect.opacity())
        self._anim.setEndValue(0.0)
        self._anim.finished.connect(self.close)
        self._anim.start()

    @classmethod
    def notify(cls, parent: QWidget, title: str, text: str,
               kind: str = "info") -> None:
        if parent is None:
            return
        if cls._current is not None:
            cls._current.close()
        toast = cls(parent, title, text, kind)
        cls._current = toast
        toast.adjustSize()
        toast.move(parent.width() - toast.width() - 18,
                   parent.height() - toast.height() - 136)
        toast.show()
        toast.raise_()

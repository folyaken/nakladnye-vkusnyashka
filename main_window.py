# -*- coding: utf-8 -*-
"""
main_window.py — каркас «Накладные Вкусняшка» (PySide6).

Frameless-окно: шапка с волнами и кнопками, стек страниц, футер статуса.
Навигация: Накладная · История · Товары · Покупатели · Настройки.
"""
from __future__ import annotations

import os

from PySide6.QtCore import (QEvent, QEasingCurve, QPropertyAnimation, QRectF,
                            Qt, QVariantAnimation, Signal)
from PySide6.QtGui import (QColor, QIcon, QPainter, QPainterPath, QPen,
                           QPixmap, QTransform)
from PySide6.QtWidgets import (QApplication, QButtonGroup, QFrame,
                               QGraphicsOpacityEffect, QHBoxLayout, QLabel,
                               QMainWindow, QMenu, QPushButton,
                               QStackedWidget, QVBoxLayout, QWidget)

import core
import pages
import theme
import widgets
from widgets import (ghost_button, icon_button, pill_button, clear_glow,
                     set_glow, set_button_icon, tinted_icon)


def window_icon():
    """Иконка окна: logo.ico из пакета — для панели задач Windows."""
    from PySide6.QtGui import QIcon
    for name in ("logo.ico", "logo.png"):
        for base in (core.resource_path, core.external_path):
            path = base(name)
            if os.path.exists(path):
                return QIcon(path)
    return QIcon()


class ShadowFrame(QFrame):
    """Обёртка окна: мягкая тень под рамкой (окно безрамочное)."""

    def paintEvent(self, event):
        if self.window().isMaximized():
            return  # развёрнутое окно занимает весь экран — тень не нужна
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        painter.setPen(Qt.NoPen)
        # мягкая тень вокруг скруглённого корня: радиус растёт вместе со
        # слоем, прозрачность затухает к краю — углы плавные, без чёрных вставок
        root = self.rect().adjusted(16, 14, -16, -16)  # геометрия корня (radius 8)
        layers = 14
        for i in range(layers, 0, -1):
            t = i / layers                                  # 1.0 снаружи → 1/layers у корня
            spread = int(round(12 * t)) + 1                 # 13..2 px за край корня
            alpha = int(round(2 + 10 * (1.0 - t)))          # снаружи почти прозрачно
            rect = root.adjusted(-spread, -spread, spread, spread)
            painter.setBrush(QColor(0, 0, 0, alpha))
            painter.drawRoundedRect(rect, 8 + spread, 8 + spread)


class RootFrame(QFrame):
    """Содержимое окна: фон, рамка, скругление."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("root")

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        p = theme.current()
        painter.setBrush(QColor(p["bg"]))
        if self.window().isMaximized():
            painter.setPen(Qt.NoPen)
            painter.drawRect(self.rect())  # весь экран, без зазоров
            return
        rect = self.rect().adjusted(1, 1, -1, -1)
        painter.setPen(QPen(QColor(p["border_soft"]), 1))
        painter.drawRoundedRect(rect, 8, 8)


class TitleBar(QFrame):
    """Шапка окна: логотип, название, кнопки действий и управления окном."""

    navigate = Signal(str)
    refresh_requested = Signal()
    theme_selected = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("titleBar")
        self.setFixedHeight(72)

        self._waves = QPixmap(core.resource_path(
            os.path.join("assets", "ui", "header_waves.png")))
        if self._waves.isNull():
            self._waves = QPixmap(core.external_path(
                os.path.join("assets", "ui", "header_waves.png")))

        layout = QHBoxLayout(self)
        layout.setContentsMargins(18, 8, 12, 8)
        layout.setSpacing(12)

        logo = QLabel()
        logo_pix = QPixmap(core.resource_path("logo.png"))
        if logo_pix.isNull():
            logo_pix = QPixmap(core.external_path("logo.png"))
        logo.setPixmap(logo_pix.scaled(52, 52, Qt.KeepAspectRatio,
                                       Qt.SmoothTransformation))
        layout.addWidget(logo)

        titles = QVBoxLayout()
        titles.setSpacing(0)
        name = QLabel(core.APP_TITLE)
        name.setObjectName("titleLabel")
        sub = QLabel("Пекарня · Система управления накладными")
        sub.setObjectName("subtitleLabel")
        titles.addWidget(name)
        titles.addWidget(sub)
        layout.addLayout(titles)
        layout.addStretch(1)

        self.refresh_btn = ghost_button("Обновить товары", "refresh")
        self.refresh_btn.clicked.connect(self.refresh_requested.emit)
        layout.addWidget(self.refresh_btn)

        self.theme_btn = ghost_button("Тема", "palette")
        self.theme_btn.clicked.connect(self._theme_menu)
        layout.addWidget(self.theme_btn)

        layout.addSpacing(8)
        self.min_btn = icon_button("minus", widgets.ICON_MUTED, 16,
                                   tip="Свернуть")
        self.min_btn.clicked.connect(lambda: self.window().showMinimized())
        layout.addWidget(self.min_btn)
        self.max_btn = icon_button("maximize", widgets.ICON_MUTED, 16,
                                   tip="Развернуть")
        self.max_btn.clicked.connect(self._toggle_max)
        layout.addWidget(self.max_btn)
        self.close_btn = icon_button("cross", widgets.ICON_MUTED, 16,
                                     kind="close", tip="Закрыть")
        self.close_btn.clicked.connect(lambda: self.window().close())
        layout.addWidget(self.close_btn)

    def paintEvent(self, event):
        super().paintEvent(event)
        if not self._waves.isNull():
            painter = QPainter(self)
            painter.setRenderHint(QPainter.Antialiasing)
            path = QPainterPath()
            path.setFillRule(Qt.WindingFill)
            radius = 0 if self.window().isMaximized() else 8
            path.addRoundedRect(QRectF(self.rect()), radius, radius)
            path.addRect(QRectF(0, 8, self.width(), self.height() - 8))
            painter.setClipPath(path)
            painter.setOpacity(0.85)
            painter.drawPixmap(self.rect(), self._waves)

    def _theme_menu(self) -> None:
        menu = QMenu(self)
        dark = menu.addAction("🌙  Тёмная тема")
        light = menu.addAction("☀️  Светлая тема")
        action = menu.exec(self.theme_btn.mapToGlobal(self.theme_btn.rect().bottomLeft()))
        if action == dark:
            self.theme_selected.emit("dark")
        elif action == light:
            self.theme_selected.emit("light")

    def _toggle_max(self) -> None:
        window = self.window()
        if window.isMaximized():
            window.showNormal()
        else:
            window.showMaximized()
        self.update_max_icon()

    def update_max_icon(self) -> None:
        """Иконка «развернуть» ↔ «два квадратика» (вернуть в окно)."""
        maximized = self.window().isMaximized()
        set_button_icon(self.max_btn,
                        "restore" if maximized else "maximize",
                        widgets.ICON_MUTED, 16)
        self.max_btn.setToolTip("Вернуть в окно" if maximized else "Развернуть")

    # перетаскивание frameless-окна за шапку
    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            handle = self.window().windowHandle()
            if handle is not None and handle.startSystemMove():
                return
        super().mousePressEvent(event)

    def mouseDoubleClickEvent(self, event):
        if event.button() == Qt.LeftButton:
            self._toggle_max()
            return
        super().mouseDoubleClickEvent(event)


class FooterBar(QFrame):
    """Футер: статус, версия, вход в настройки."""

    navigate = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("footerBar")
        self.setFixedHeight(24)   # компактная полоска — просьба пользователя
        layout = QHBoxLayout(self)
        layout.setContentsMargins(12, 0, 10, 0)
        layout.setSpacing(8)

        layout.addWidget(widgets.StatusDot("#3ECF6E", 6))
        status = QLabel("Готов к работе")
        status.setObjectName("statusOk")
        layout.addWidget(status)
        layout.addSpacing(4)
        version = QLabel(f"Версия: {theme.VERSION}")
        version.setObjectName("muted")
        version.setStyleSheet("font-size: 10px;")
        layout.addWidget(version)
        layout.addStretch(1)


class MainWindow(QMainWindow):
    """Главное окно: страницы + шапка + футер."""

    PAGES = ("invoice", "history", "products", "buyers", "settings")

    def __init__(self):
        super().__init__()
        self.setWindowTitle(core.APP_TITLE)
        self.setWindowFlags(Qt.FramelessWindowHint)
        self.setWindowIcon(window_icon())
        self.setAttribute(Qt.WA_TranslucentBackground, True)
        self.settings = core.load_settings()
        core.auto_backup()   # раз в сутки — молчаливая копия данных

        shadow = ShadowFrame()
        outer = QVBoxLayout(shadow)
        outer.setContentsMargins(16, 14, 16, 16)
        self._outer = outer
        root = RootFrame()
        outer.addWidget(root)
        layout = QVBoxLayout(root)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)

        self.title_bar = TitleBar()
        self.stack = QStackedWidget()

        self.invoice = pages.InvoicePage(self.settings)
        self.history = pages.HistoryPage()
        self.products = pages.ProductsPage(on_changed=self.invoice.refresh_stats)
        self.buyers = pages.BuyersPage(self.settings)
        self.settings_page = pages.SettingsPage(self.settings,
                                                on_restored=self._after_restore)

        self._pages = {
            "invoice": self.invoice,
            "history": self.history,
            "products": self.products,
            "buyers": self.buyers,
            "settings": self.settings_page,
        }
        for key in self.PAGES:
            self.stack.addWidget(self._pages[key])

        self.footer = FooterBar()
        layout.addWidget(self.title_bar)

        self.side_nav = QFrame()
        self.side_nav.setObjectName("sideNav")
        nav_layout = QVBoxLayout(self.side_nav)
        nav_layout.setContentsMargins(0, 14, 0, 14)
        nav_layout.setSpacing(6)
        nav_layout.setAlignment(Qt.AlignHCenter)

        self._nav_buttons = {}
        self._nav_group = QButtonGroup(self)
        self._nav_group.setExclusive(True)
        for key, label, icon in (("invoice", "Главная", "home"),
                                 ("history", "История", "history"),
                                 ("buyers", "Покупатели", "person"),
                                 ("products", "Товары", "box"),
                                 ("settings", "Настройки", "gear")):
            button = widgets.NavButton(label, icon)
            button.clicked.connect(lambda _checked=False, k=key: self.show_page(k))
            self._nav_group.addButton(button)
            self._nav_buttons[key] = button
            nav_layout.addWidget(button)
        nav_layout.addStretch(1)

        body = QWidget()
        body_layout = QHBoxLayout(body)
        body_layout.setContentsMargins(0, 0, 0, 0)
        body_layout.setSpacing(0)
        body_layout.addWidget(self.side_nav)
        body_layout.addWidget(self.stack, 1)

        # кнопка-шеврон живёт на КРАЮ меню (как в NEXUS)
        self.nav_toggle = widgets.EdgeToggle(body)
        self.nav_toggle.clicked.connect(self._toggle_nav)
        self._set_nav_collapsed(bool(self.settings.get("nav_collapsed", False)),
                                animate=False)
        layout.addWidget(body, 1)
        layout.addWidget(self.footer)
        self.setCentralWidget(shadow)

        for page in self._pages.values():
            page.navigate.connect(self.show_page)
        self.title_bar.navigate.connect(self.show_page)
        self.footer.navigate.connect(self.show_page)
        self.title_bar.refresh_requested.connect(self._refresh_catalog)
        self.title_bar.theme_selected.connect(self.apply_theme)
        self.settings_page.theme_selected.connect(self.apply_theme)

        self.setMinimumSize(1150, 700)
        self.resize(1450, 910)
        self.show_page("invoice")
        self.apply_theme(self.settings.get("theme", "dark"), save=False)

    # --- навигация -------------------------------------------------------

    def _toggle_nav(self) -> None:
        self._set_nav_collapsed(not self._nav_collapsed, save=True)

    def _place_nav_toggle(self) -> None:
        """Шеврон всегда на правом краю меню (наполовину за его границей)."""
        self.nav_toggle.move(self.side_nav.width() - self.nav_toggle.width() // 2,
                             10)

    def _animate_nav_width(self, target: int, on_done=None) -> None:
        """Плавное сдвижение меню туда-сюда (200 мс)."""
        start = self.side_nav.width()
        if start == target:
            if on_done is not None:
                on_done()
            self._place_nav_toggle()
            return
        anim = QVariantAnimation(self)
        anim.setDuration(200)
        anim.setEasingCurve(QEasingCurve.OutCubic)
        anim.setStartValue(start)
        anim.setEndValue(target)
        anim.valueChanged.connect(
            lambda w: (self.side_nav.setFixedWidth(int(w)),
                       self._place_nav_toggle(),
                       self._set_nav_buttons_t((118 - w) / 60.0)))
        if on_done is not None:
            anim.finished.connect(on_done)
        anim.finished.connect(self._place_nav_toggle)
        anim.start()
        self._nav_anim = anim   # держим ссылку, чтобы не удалился

    def _set_nav_buttons_t(self, t: float) -> None:
        """Пункты меню плавно сжимаются/разжимаются вместе с панелью."""
        for button in self._nav_buttons.values():
            button.set_collapse_t(t)

    def _set_nav_collapsed(self, collapsed: bool, save: bool = False,
                           animate: bool = True) -> None:
        """Боковое меню: 118px с подписями или 58px только значками."""
        self._nav_collapsed = collapsed
        self.nav_toggle.set_state(collapsed, animate=animate)
        target = 58 if collapsed else 118

        if not animate:
            self._set_nav_buttons_t(1.0 if collapsed else 0.0)
            self.side_nav.setFixedWidth(target)
            self._place_nav_toggle()
        else:
            # кадры анимации двигают и панель, и пункты, и шеврон — всё вместе
            self._animate_nav_width(target)
        if save:
            self.settings["nav_collapsed"] = collapsed
            core.save_settings(self.settings)

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        if hasattr(self, "nav_toggle"):
            self._place_nav_toggle()

    def show_page(self, key: str) -> None:
        page = self._pages.get(key, self.invoice)
        if key == "history":
            self.history.rebuild()
        elif key == "invoice":
            self.invoice.refresh_stats()
        elif key == "products":
            self.products.reload()
        elif key == "buyers":
            self.buyers.reload()
        if self.stack.currentWidget() is not page:
            self.stack.setCurrentWidget(page)
            self._fade_in(page)
        self._sync_nav_glow(key)

    def _fade_in(self, widget: QWidget) -> None:
        """Мягкий переход: новая страница проявляется за 200 мс."""
        effect = QGraphicsOpacityEffect(widget)
        widget.setGraphicsEffect(effect)
        anim = QPropertyAnimation(effect, b"opacity", widget)
        anim.setDuration(200)
        anim.setStartValue(0.0)
        anim.setEndValue(1.0)
        anim.setEasingCurve(QEasingCurve.OutCubic)
        anim.finished.connect(lambda w=widget: w.setGraphicsEffect(None))
        anim.start()

    def _sync_nav_glow(self, key: str) -> None:
        for nav_key, button in self._nav_buttons.items():
            button.setChecked(nav_key == key)

    # --- тема ------------------------------------------------------------

    def apply_theme(self, name: str, save: bool = True) -> None:
        theme.ACTIVE_NAME = name
        from PySide6.QtWidgets import QApplication
        instance = QApplication.instance()
        if instance is not None:
            instance.setStyleSheet(theme.build_stylesheet(theme.palette(name)))
        if save:
            self.settings["theme"] = name
            core.save_settings(self.settings)

    # --- обновление справочников -------------------------------------------

    def _after_restore(self) -> None:
        """Восстановили копию — перечитываем все справочники."""
        self.invoice.reload_catalog()
        self.invoice._refresh_buyers()
        self.products.reload()
        self.buyers.reload()

    def _refresh_catalog(self) -> None:
        self.invoice.reload_catalog()
        self.invoice._refresh_buyers()
        pages.show_message(self, "Готово", "Список товаров обновлён.", "info")

    # --- геометрия ----------------------------------------------------------

    def center_on_screen(self) -> None:
        frame = self.frameGeometry()
        screen = self.screen()
        if screen is not None:
            frame.moveCenter(screen.availableGeometry().center())
            self.move(frame.topLeft())

    def changeEvent(self, event):
        super().changeEvent(event)
        if event.type() == QEvent.WindowStateChange:
            self.title_bar.update_max_icon()
            maximized = self.isMaximized()
            if maximized:
                self._outer.setContentsMargins(0, 0, 0, 0)
            else:
                self._outer.setContentsMargins(16, 14, 16, 16)
            self.title_bar.setProperty("max", "1" if maximized else "0")
            self.title_bar.style().unpolish(self.title_bar)
            self.title_bar.style().polish(self.title_bar)
            # НЕ трогаем геометрию: setGeometry сбивает состояние максимизации
            # и возвращает теневые отступы — появляются зазоры по краям.
            self.update()

    def showEvent(self, event):
        super().showEvent(event)
        if not getattr(self, "_centered", False):
            self._centered = True
            self.center_on_screen()

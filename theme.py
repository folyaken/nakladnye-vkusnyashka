# -*- coding: utf-8 -*-
"""
theme.py — палитра и стили «Накладные Вкусняшка» (PySide6).

Тёмная тема — по макету: тёмно-сливовая база, мажента-акцент, золотые монетки.
Светлая тема — та же вёрстка в фарфорово-розовой гамме.
Все цвета интерфейса берутся ОТСЮДА (единый источник стилей).
"""
from __future__ import annotations

from typing import Dict

VERSION = "2.6.3"

# ---------------------------------------------------------------- палитры

DARK: Dict[str, str] = {
    "bg": "#0D050F",
    "panel": "#170817",
    "panel2": "#1C0A1C",
    "card": "#1B0A1B",
    "card2": "#231023",
    "field": "#251026",
    "row_alt": "#200D20",
    "border": "#3A1B38",
    "border_soft": "#2A1229",
    "text": "#F7EDF4",
    "muted": "#A98BA2",
    "faint": "#6E5268",
    "accent": "#F42B8F",
    "accent2": "#C2176B",
    "accent_hi": "#FE64BC",
    "accent_bg": "#3A122C",
    "gold": "#F5B942",
    "green": "#3ECF6E",
    "red": "#E5484D",
    "white": "#FFFFFF",
    "hover": "rgba(244, 43, 143, 13)",     # подсветка строки 5%
    "glass": "rgba(255, 255, 255, 12)",    # светлые наведения
}

LIGHT: Dict[str, str] = {
    "bg": "#F4EAEE",
    "panel": "#FFFFFF",
    "panel2": "#FBF3F7",
    "card": "#FFFFFF",
    "card2": "#FAF2F6",
    "field": "#F6EBF0",
    "row_alt": "#FBF4F7",
    "border": "#E8CEDC",
    "border_soft": "#F1DFE9",
    "text": "#2C1524",
    "muted": "#8A6B7E",
    "faint": "#B39AAA",
    "accent": "#E0157C",
    "accent2": "#B0105F",
    "accent_hi": "#F42B8F",
    "accent_bg": "#FBE4F0",
    "gold": "#D99A2B",
    "green": "#1FA855",
    "red": "#D93838",
    "white": "#FFFFFF",
    "hover": "rgba(224, 21, 124, 13)",
    "glass": "rgba(44, 21, 36, 10)",
}


def palette(name: str = "dark") -> Dict[str, str]:
    """Палитра по имени темы ('dark' / 'light')."""
    return dict(LIGHT if name == "light" else DARK)


# ---------------------------------------------------------------- шрифты

FONT_FAMILY = "Inter"          # из fonts/, подключается в app.py
FONT_FALLBACK = "Segoe UI"


def build_stylesheet(p: Dict[str, str], font_family: str = FONT_FAMILY) -> str:
    """Собирает QSS-стиль интерфейса из палитры p."""
    return f"""
/* ============================== база ============================== */
* {{
    font-family: "{font_family}", "Segoe UI", "Arial", sans-serif;
    font-size: 14px;
    color: {p["text"]};
}}
QDialog {{
    background: {p["bg"]};
}}
QToolTip {{
    background: {p["panel"]};
    color: {p["text"]};
    border: 1px solid {p["border"]};
    border-radius: 8px;
    padding: 6px 10px;
}}
QScrollBar:vertical {{
    background: transparent;
    width: 12px;
    margin: 3px;
}}
QScrollBar::handle:vertical {{
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
        stop:0 {p["accent2"]}, stop:1 {p["accent"]});
    border-radius: 6px;
    min-height: 42px;
}}
QScrollBar::handle:vertical:hover {{
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
        stop:0 {p["accent_hi"]}, stop:1 {p["accent2"]});
}}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{ height: 0; }}
QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {{ background: transparent; }}
QScrollBar:horizontal {{
    background: transparent;
    height: 12px;
    margin: 3px;
}}
QScrollBar::handle:horizontal {{
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 {p["accent2"]}, stop:1 {p["accent"]});
    border-radius: 6px;
    min-width: 42px;
}}
QScrollBar::handle:horizontal:hover {{
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 {p["accent_hi"]}, stop:1 {p["accent2"]});
}}
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{ width: 0; }}
QScrollBar::add-page:horizontal, QScrollBar::sub-page:horizontal {{ background: transparent; }}

QMenu {{
    background: {p["panel"]};
    border: 1px solid {p["border"]};
    border-radius: 12px;
    padding: 6px;
}}
QMenu::item {{
    background: transparent;
    border-radius: 8px;
    padding: 8px 26px 8px 14px;
    color: {p["text"]};
}}
QMenu::item:selected {{ background: {p["accent_bg"]}; color: {p["accent_hi"]}; }}
QMenu::separator {{ height: 1px; background: {p["border_soft"]}; margin: 6px 8px; }}

/* ============================== кнопки ============================== */
QPushButton {{
    background: transparent;
    border: none;
    outline: none;
}}
QPushButton[kind="pill"] {{
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 {p["accent_hi"]}, stop:0.55 {p["accent"]}, stop:1 {p["accent2"]});
    border: none;
    border-radius: 18px;
    padding: 9px 20px;
    color: {p["white"]};
    font-weight: 700;
    font-size: 14px;
}}
QPushButton[kind="pill"]:hover {{
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 {p["white"]}, stop:0.25 {p["accent_hi"]}, stop:1 {p["accent"]});
}}
QPushButton[kind="pill"]:pressed {{ background: {p["accent2"]}; }}

QPushButton[kind="primary"] {{
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 {p["accent_hi"]}, stop:0.5 {p["accent"]}, stop:1 {p["accent2"]});
    border: none;
    border-radius: 16px;
    padding: 12px 22px;
    color: {p["white"]};
    font-weight: 700;
    font-size: 15px;
}}
QPushButton[kind="primary"]:hover {{
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 {p["white"]}, stop:0.22 {p["accent_hi"]}, stop:1 {p["accent"]});
}}
QPushButton[kind="primary"]:pressed {{ background: {p["accent2"]}; }}

QPushButton[kind="ghost"] {{
    background: {p["card"]};
    border: 1px solid {p["border"]};
    border-radius: 14px;
    padding: 10px 18px;
    color: {p["text"]};
    font-weight: 600;
}}
QPushButton[kind="ghost"]:hover {{
    border-color: {p["accent"]};
    color: {p["accent_hi"]};
    background: {p["card2"]};
}}
QPushButton[kind="ghost"]:pressed {{ background: {p["accent_bg"]}; }}

QPushButton[kind="icon"] {{
    background: transparent;
    border-radius: 10px;
    padding: 6px;
}}
QPushButton[kind="icon"]:hover {{ background: {p["glass"]}; }}
QPushButton[kind="icon"]:pressed {{ background: {p["accent_bg"]}; }}

QPushButton[kind="close"]:hover {{ background: {p["red"]}; }}
QPushButton[kind="close"]:pressed {{ background: {p["red"]}; }}

QPushButton[kind="link"] {{
    color: {p["muted"]};
    font-weight: 600;
    padding: 8px 12px;
    border-radius: 10px;
}}
QPushButton[kind="link"]:hover {{ color: {p["accent_hi"]}; background: {p["glass"]}; }}

/* ============================== поля ============================== */
QLineEdit, QComboBox, QPlainTextEdit, QSpinBox, QDoubleSpinBox {{
    background: {p["field"]};
    border: 1px solid {p["border"]};
    border-radius: 12px;
    padding: 10px 14px;
    color: {p["text"]};
    selection-background-color: {p["accent2"]};
    selection-color: {p["white"]};
    min-height: 22px;
}}
QLineEdit:focus, QComboBox:focus, QPlainTextEdit:focus,
QSpinBox:focus, QDoubleSpinBox:focus {{
    border-color: {p["accent"]};
    background: {p["field"]};
}}
QLineEdit:disabled, QComboBox:disabled {{ color: {p["faint"]}; }}
QComboBox::drop-down {{ border: none; width: 34px; }}
QComboBox QAbstractItemView {{
    background: {p["panel2"]};
    border: 1px solid {p["border_soft"]};
    border-radius: 14px;
    padding: 8px;
    margin: 2px 0px 0px 0px;
    selection-background-color: {p["accent_bg"]};
    selection-color: {p["accent_hi"]};
    outline: none;
}}
QComboBox QAbstractItemView::item {{
    padding: 9px 14px;
    border-radius: 10px;
    min-height: 26px;
    color: {p["text"]};
}}
QComboBox QAbstractItemView::item:hover {{
    background: {p["hover"]};
    color: {p["white"]};
}}
QSpinBox::up-button, QDoubleSpinBox::up-button,
QSpinBox::down-button, QDoubleSpinBox::down-button {{
    background: transparent;
    border: none;
    width: 26px;
}}

/* ============================== карточки ============================== */
QFrame#card, QFrame#statCard, QFrame#totalsCard, QFrame#panelCard {{
    background: {p["card"]};
    border: 1px solid {p["border"]};
    border-radius: 16px;
}}
/* карточки итогов — с глубиной: лёгкий блик сверху + тень снаружи (set_glow) */
QFrame#totalsCard {{
    background-color: {p["card"]};
    background-image: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 rgba(255, 255, 255, 18), stop:1 rgba(255, 255, 255, 0));
}}
QFrame#panelCard {{
    background: {p["panel"]};
    border-radius: 20px;
}}
QFrame#flatBar {{
    background: {p["panel"]};
    border: none;
}}
QFrame#separator {{
    background: {p["border_soft"]};
    border: none;
    max-width: 1px;
    min-width: 1px;
}}

/* ============================== подписи ============================== */
QLabel {{ background: transparent; border: none; }}
QLabel#muted {{ color: {p["muted"]}; }}
QLabel#faint {{ color: {p["faint"]}; }}
QLabel#h1 {{ font-size: 20px; font-weight: 700; }}
QLabel#h2 {{ font-size: 16px; font-weight: 700; }}
QLabel#statLabel {{ color: {p["muted"]}; font-size: 12px; font-weight: 600; }}
QLabel#statValue {{ font-size: 21px; font-weight: 700; }}
QLabel#statDeltaGood {{ color: {p["green"]}; font-size: 12px; font-weight: 700; }}
QLabel#statDeltaBad {{ color: {p["red"]}; font-size: 12px; font-weight: 700; }}
QLabel#totalsLabel {{ color: {p["muted"]}; font-size: 12px; font-weight: 600; }}
QLabel#totalsValue {{ font-size: 20px; font-weight: 700; }}
QLabel#badge {{
    background: {p["accent2"]};
    color: {p["white"]};
    border-radius: 11px;
    padding: 4px 12px;
    font-size: 11px;
    font-weight: 700;
}}
QLabel#numBadge {{
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
        stop:0 {p["accent_hi"]}, stop:1 {p["accent2"]});
    color: {p["white"]};
    border-radius: 8px;
    font-size: 12px;
    font-weight: 700;
}}
QLabel#thead {{
    color: {p["muted"]};
    font-size: 12px;
    font-weight: 600;
    padding: 10px 12px;
}}
QLabel#theadLine {{
    color: {p["muted"]};
    font-size: 12px;
    font-weight: 600;
    padding: 10px 12px;
    border-right: 1px solid {p["border_soft"]};
}}
QLabel#emptyTitle {{ font-size: 18px; font-weight: 700; }}
QLabel#emptyHint {{ color: {p["muted"]}; font-size: 13px; }}
QLabel#pageTitle {{ font-size: 20px; font-weight: 700; }}
QLabel#statusOk {{ color: {p["green"]}; font-size: 11px; font-weight: 600; }}

/* подсказки — лёгкие, полупрозрачные, минималистичные (по концепту) */
QToolTip {{
  background-color: rgba(28, 14, 30, 228);
  color: #F5EAF1;
  border: 1px solid rgba(255, 255, 255, 36);
  border-radius: 8px;
  padding: 6px 10px;
  font-size: 12px;
  font-weight: 500;
}}

/* ============================== строки заказа ============================== */
QWidget#orderRow {{
    background: transparent;
    border-bottom: 1px solid {p["border_soft"]};
}}
QWidget#orderRow:hover {{ background: {p["hover"]}; }}
QWidget#dayHeader {{
    background: transparent;
    border-bottom: 1px solid {p["border"]};
}}
QWidget#recordRow {{
    background: transparent;
    border-bottom: 1px solid {p["border_soft"]};
}}
QWidget#recordRow:hover {{ background: {p["hover"]}; }}

/* ============================== подсказки/поиск ============================== */
QListView#suggestions {{
    background: {p["panel2"]};
    border: 1px solid {p["border_soft"]};
    border-radius: 14px;
    padding: 8px;
    outline: none;
}}
QListView#suggestions::item {{
    padding: 9px 14px;
    border-radius: 10px;
    min-height: 26px;
    color: {p["text"]};
}}
QListView#suggestions::item:hover {{
    background: {p["hover"]};
    color: {p["white"]};
}}
QListView#suggestions::item:selected {{
    background: {p["accent_bg"]};
    color: {p["accent_hi"]};
}}
QTableView, QTableWidget {{
    background: {p["panel"]};
    border: 1px solid {p["border"]};
    border-radius: 14px;
    gridline-color: {p["border_soft"]};
    selection-background-color: {p["accent_bg"]};
    selection-color: {p["accent_hi"]};
}}
QHeaderView::section {{
    background: {p["panel2"]};
    color: {p["muted"]};
    border: none;
    border-bottom: 1px solid {p["border"]};
    padding: 10px 12px;
    font-size: 12px;
    font-weight: 600;
}}
QTableView::item {{ padding: 6px 10px; }}

/* итоговые карточки — компактные значения, «₽» влезает */
QFrame#totalsCard QLabel#statValue {{ font-size: 17px; }}

/* строка ввода внутри комбокса — без двойной рамки */
QComboBox QLineEdit {{ background: transparent; border: none; padding: 0 2px; }}

/* заголовок окна (цвет зависит от темы) */
#sideNav {{
    background: {p["panel"]};
    border-right: 1px solid {p["border_soft"]};
}}
#titleBar {{ border-radius: 8px 8px 0px 0px; }}
#titleBar[max="1"] {{ border-radius: 0px; }}
#titleLabel {{ font-size: 19px; font-weight: 700; color: {p["text"]}; }}
#subtitleLabel {{ font-size: 12px; color: {p["muted"]}; }}
"""


# активная тема (для диалогов и кастомной отрисовки)
ACTIVE_NAME = "dark"


def current() -> Dict[str, str]:
    """Палитра активной темы."""
    return palette(ACTIVE_NAME)


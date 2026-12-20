# -*- coding: utf-8 -*-
"""
app.py — точка входа «Накладные Вкусняшка» (PySide6).

Компиляция:
    pyinstaller --onefile --windowed --name "Накладные" ^
                --icon logo.ico --add-data "fonts;fonts" --add-data "icons;icons" ^
                --add-data "assets;assets" --add-data "logo.png;." ^
                --add-data "logo.ico;." ^
                --add-data "Справочник_товаров.xlsx;." ^
                --add-data "Справочник_покупателей.xlsx;." ^
                --add-data "ИНСТРУКЦИЯ.html;." app.py
"""
import os
import sys


def _load_fonts() -> list:
    """Подключает шрифты Inter из папки fonts/. Возвращает цепочку семейств."""
    from PySide6.QtGui import QFontDatabase
    import core

    fonts_dir = core.resource_path("fonts")
    if not os.path.isdir(fonts_dir):
        fonts_dir = core.external_path("fonts")
    if os.path.isdir(fonts_dir):
        for name in sorted(os.listdir(fonts_dir)):
            if name.lower().endswith((".ttf", ".otf")):
                QFontDatabase.addApplicationFont(os.path.join(fonts_dir, name))
    if "Inter" in QFontDatabase.families():
        return ["Inter", "Segoe UI", "Arial"]
    return ["Segoe UI", "Arial"]


def main() -> int:
    from PySide6.QtGui import QFont
    from PySide6.QtWidgets import QApplication

    from main_window import MainWindow, window_icon

    app = QApplication(sys.argv)
    app.setApplicationName("Накладные Вкусняшка")
    app.setOrganizationName("Вкусняшка")

    icon = window_icon()
    if not icon.isNull():
        app.setWindowIcon(icon)   # значок на панели задач Windows

    font = QFont()
    font.setFamilies(_load_fonts())
    font.setPointSize(10)
    app.setFont(font)

    window = MainWindow()
    window.show()
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())

# -*- coding: utf-8 -*-
"""
app.py — точка входа «Накладные Вкусняшка» (PySide6).

Компиляция:
    pyinstaller --onefile --windowed --name "Накладные" ^
                --icon logo.ico --add-data "fonts;fonts" --add-data "icons;icons" ^
                --add-data "assets;assets" --add-data "logo.png;." ^
                --add-data "Справочник_товаров.xlsx;." ^
                --add-data "Справочник_покупателей.xlsx;." ^
                --add-data "ИНСТРУКЦИЯ.html;." app.py
"""
import os
import sys


def _load_fonts() -> str:
    """Подключает шрифты Inter из папки fonts/. Возвращает семейство."""
    from PySide6.QtGui import QFontDatabase
    import core

    fonts_dir = core.resource_path("fonts")
    if not os.path.isdir(fonts_dir):
        fonts_dir = core.external_path("fonts")
    if os.path.isdir(fonts_dir):
        for name in sorted(os.listdir(fonts_dir)):
            if name.lower().endswith((".ttf", ".otf")):
                QFontDatabase.addApplicationFont(os.path.join(fonts_dir, name))
    return "Inter"


def main() -> int:
    from PySide6.QtGui import QFont
    from PySide6.QtWidgets import QApplication

    from main_window import MainWindow

    app = QApplication(sys.argv)
    app.setApplicationName("Накладные Вкусняшка")
    app.setOrganizationName("Вкусняшка")
    app.setFont(QFont(_load_fonts(), 10))

    window = MainWindow()
    window.show()
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())

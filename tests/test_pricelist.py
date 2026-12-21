# -*- coding: utf-8 -*-
"""
Регрессионные тесты (v2.5.3):
1) прайс-лист: «Кг за коробку» и «Цена за коробку» на своих местах;
2) «Добавить товар» добавляет ПУСТУЮ строку, без первого товара каталога.
"""
import os
import shutil
import sys
import tempfile
import unittest

os.environ["QT_QPA_PLATFORM"] = "offscreen"
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import core

TMP = tempfile.mkdtemp(prefix="nakladnye-test-price-")
core.app_folder = lambda: TMP  # изоляция

from openpyxl import Workbook  # noqa: E402

from PySide6.QtWidgets import QApplication  # noqa: E402

import pages  # noqa: E402
import main_window as mw  # noqa: E402

pages.show_message = lambda parent, title, text, kind="info": None
pages.ask_yes_no = lambda parent, title, text: True
core.open_in_browser = lambda path: True

# (наименование, вес коробки кг, цена за 1 кг, цена коробки)
CATALOG_ROWS = [
    ("Сырники", 2, 315, 630),
    ("Язычок", 2, 284, 568),
]


def qt_app() -> QApplication:
    return QApplication.instance() or QApplication([])


class PriceListRegression(unittest.TestCase):
    def setUp(self):
        qt_app()
        settings_path = os.path.join(core.app_folder(), core.SETTINGS_FILE)
        if os.path.exists(settings_path):
            os.remove(settings_path)
        shutil.rmtree(core.history_folder(), ignore_errors=True)
        self.win = mw.MainWindow()
        self.inv = self.win.invoice
        path = core.external_path(core.PRODUCTS_FILE)
        wb = Workbook()
        ws = wb.active
        ws.title = "Товары"
        ws.append(["Наименование", "Вес, кг", "Цена за 1 кг", "Цена коробки"])
        for row in CATALOG_ROWS:
            ws.append(list(row))
        wb.save(path)
        wb.close()

    def tearDown(self):
        self.win.close()
        self.win.deleteLater()
        qt_app().processEvents()

    def test_01_pricelist_columns(self):
        """Кг за коробку и цена за коробку — на своих местах, цена за кг считается."""
        self.win.products.reload()
        table = self.win.products.table
        headers = [table.horizontalHeaderItem(i).text() for i in range(4)]
        self.assertEqual(headers, ["Наименование", "Кг за коробку",
                                   "Цена за 1 кг", "Цена за коробку"])
        row = [table.item(0, col).text() for col in range(4)]
        self.assertEqual(row, ["Сырники", "2", "315,00", "630,00"],
                         'кг=2, цена за кг=315, цена коробки=630')

    def test_02_add_row_is_empty(self):
        """«Добавить товар» создаёт пустую строку — без «Фантазия груша»."""
        row = self.inv.add_row()
        self.assertEqual(row.product_text(), "", 'поле товара пустое')
        self.assertTrue(row.is_empty())
        self.assertEqual(self.inv.total_sum.value.text(), "0,00 ₽",
                         'итоги не меняются от пустой строки')
        # повторный клик переиспользует пустую строку
        count = len(self.inv.rows)
        self.inv.add_row(focus=True)
        self.assertEqual(len(self.inv.rows), count, 'пустая строка не дублируется')

    def test_03_add_row_with_product(self):
        """Явный выбор товара по-прежнему работает."""
        row = self.inv.add_row(product="Сырники", qty="2")
        self.assertEqual(row.product_text(), "Сырники")
        self.assertEqual(self.inv.total_sum.value.text(), "1 260,00 ₽")


if __name__ == "__main__":
    unittest.main(verbosity=2)

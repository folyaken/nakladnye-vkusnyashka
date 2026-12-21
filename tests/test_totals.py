# -*- coding: utf-8 -*-
"""
Регрессионные тесты итогов заказа (v2.4.4).

Баг: карточки «Итого к оплате / Общий вес / Итого товаров» пересчитывались
только при добавлении/удалении строки, но не при смене товара или количества.
Проверяем все пути изменения строки + передачу итогов в накладную (HTML)
и запись истории. Excel-справочник — источник цен/весов (проверяем
маршрут products.xlsx → каталог → расчёты).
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

TMP = tempfile.mkdtemp(prefix="nakladnye-test-totals-")
core.app_folder = lambda: TMP  # изоляция: не пишем в папку репозитория

from openpyxl import Workbook  # noqa: E402

from PySide6.QtWidgets import QApplication  # noqa: E402

import pages  # noqa: E402
import print_form  # noqa: E402
import main_window as mw  # noqa: E402

DIALOGS = []
OPENED = []
pages.show_message = lambda parent, title, text, kind="info": DIALOGS.append(
    (title, text, kind))
pages.ask_yes_no = lambda parent, title, text: True
core.open_in_browser = lambda path: OPENED.append(path) or True
PRINTED = []
print_form.print_invoice = lambda *a, **k: PRINTED.append(a) or True   # без диалога
print_form.save_pdf = lambda *a, **k: True

# каталог из «тестового заказа» на скриншоте:
# (наименование, вес коробки кг, цена за 1 кг, цена коробки)
CATALOG_ROWS = [
    ("Сырники", 2, 315, 630),
    ("Язычок", 2, 284, 568),
    ("Косичка с карамелью", 2, 336, 672),
    ("Полоска песочная", 3, 331, 993),
    ("Фантазия груша", 2.5, 332, 830),  # старый товар 4-й строки (2,5 кг / 830 ₽)
]


def qt_app() -> QApplication:
    return QApplication.instance() or QApplication([])


class TotalsRegression(unittest.TestCase):
    def setUp(self):
        qt_app()
        DIALOGS.clear()
        OPENED.clear()
        settings_path = os.path.join(core.app_folder(), core.SETTINGS_FILE)
        if os.path.exists(settings_path):
            os.remove(settings_path)
        shutil.rmtree(core.history_folder(), ignore_errors=True)
        self.win = mw.MainWindow()
        self.inv = self.win.invoice
        self._install_catalog()

    def tearDown(self):
        self.win.close()
        self.win.deleteLater()
        qt_app().processEvents()

    # ------------------------------------------------------------- вспомогательное

    def _install_catalog(self):
        """products.xlsx (Excel) → каталог программы — как у пользователя."""
        path = core.external_path(core.PRODUCTS_FILE)
        wb = Workbook()
        ws = wb.active
        ws.title = "Товары"
        ws.append(["Наименование", "Вес, кг", "Цена за 1 кг", "Цена коробки"])
        for row in CATALOG_ROWS:
            ws.append(list(row))
        wb.save(path)
        wb.close()
        self.inv.reload_catalog()

    def _screenshot_order(self):
        """Заказ со скриншота (строки 1–3 + строка 4)."""
        self.inv.add_row(product="Сырники", qty="2")
        self.inv.add_row(product="Язычок", qty="1")
        self.inv.add_row(product="Косичка с карамелью", qty="2")
        return self.inv.add_row(product="Полоска песочная", qty="1")

    def _cards(self):
        return (self.inv.total_sum.value.text(),
                self.inv.total_weight.value.text(),
                self.inv.total_goods.value.text())

    # ------------------------------------------------------------- карточки

    def test_01_screenshot_order_cards(self):
        """Заказ со скриншота: карточки = сумма строк (4165 ₽ / 13 кг / 6 шт.)."""
        self._screenshot_order()
        qt_app().processEvents()
        self.assertEqual(self._cards(),
                         ("4 165,00 ₽", "13 кг", "6 шт."),
                         'карточки сходятся со строками заказа')

    def test_02_product_change_updates_cards(self):
        """Смена товара в строке пересчитывает карточки (регрессия v2.4.4)."""
        row = self._screenshot_order()
        # до правки: строка 4 — «Фантазия груша» (2,5 кг / 830 ₽)
        row.product.setCurrentText("Фантазия груша")
        qt_app().processEvents()
        self.assertEqual(self._cards()[:2], ("4 002,00 ₽", "12,5 кг"),
                         'исходное состояние, как на скриншоте ДО замены')
        # пользователь меняет товар — карточки должны обновиться
        row.product.setCurrentText("Полоска песочная")
        qt_app().processEvents()
        self.assertEqual(self._cards(),
                         ("4 165,00 ₽", "13 кг", "6 шт."),
                         'после смены товара карточки пересчитаны')

    def test_03_qty_typing_updates_cards(self):
        """Ручной ввод количества пересчитывает карточки."""
        row = self.inv.add_row(product="Сырники", qty="1")
        self.assertEqual(self._cards()[:2], ("630,00 ₽", "2 кг"))
        row.qty.setText("3")
        qt_app().processEvents()
        self.assertEqual(self._cards(),
                         ("1 890,00 ₽", "6 кг", "3 шт."),
                         'после ввода количества карточки пересчитаны')

    def test_04_qty_buttons_update_cards(self):
        """Кнопки «−/+» у количества пересчитывают карточки."""
        row = self.inv.add_row(product="Сырники", qty="1")
        row.qty_plus.click()
        qt_app().processEvents()
        self.assertEqual(self._cards(),
                         ("1 260,00 ₽", "4 кг", "2 шт."),
                         'после «+» карточки пересчитаны')
        row.qty_minus.click()
        qt_app().processEvents()
        self.assertEqual(self._cards(),
                         ("630,00 ₽", "2 кг", "1 шт."),
                         'после «−» карточки пересчитаны')

    def test_05_add_remove_update_cards(self):
        """Добавление и удаление строк пересчитывает карточки."""
        row = self.inv.add_row(product="Сырники", qty="2")
        self.inv.add_row(product="Язычок", qty="1")
        self.assertEqual(self._cards(),
                         ("1 828,00 ₽", "6 кг", "3 шт."))
        self.inv.remove_row(row)
        qt_app().processEvents()
        self.assertEqual(self._cards(),
                         ("568,00 ₽", "2 кг", "1 шт."),
                         'после удаления строки карточки пересчитаны')

    # ------------------------------------------------------------- накладная / история

    def test_06_invoice_gets_correct_totals(self):
        """4165 ₽ / 13 кг уходят в collect_order, HTML накладной и историю."""
        self._screenshot_order()
        self.inv.buyer.setCurrentText("Магазин «Ромашка», ул. Ленина, 14")
        qt_app().processEvents()

        order = self.inv.collect_order()
        self.assertIsNotNone(order)
        buyer, lines, total, total_weight = order
        self.assertEqual(total, 4165.0, 'сумма накладной = сумме строк')
        self.assertEqual(total_weight, 13.0, 'вес накладной = весу строк')

        html = core.build_invoice_html(1, core.datetime(2026, 12, 21),
                                       buyer, lines, total, total_weight)
        self.assertIn("4\u00a0165,00", html, 'сумма в HTML накладной')
        self.assertIn("13 кг", html, 'вес в HTML накладной')

        # печать (черновик): те же значения уходят в печать напрямую
        self.inv.print_draft()
        self.assertEqual(len(PRINTED), 1, 'черновик отправлен на печать')
        _p, _num, _date, p_buyer, p_lines, p_total, p_weight = PRINTED[-1]
        self.assertEqual(p_buyer, buyer, 'покупатель в печатной форме')
        self.assertEqual(float(p_total), 4165.0, 'сумма в печатной форме')
        self.assertEqual(float(p_weight), 13.0, 'вес в печатной форме')

        # создание накладной: запись истории содержит те же итоги
        self.inv.create_invoice()
        records = core.load_history()
        self.assertEqual(len(records), 1, 'одна накладная в истории')
        self.assertEqual(float(records[0]["total"]), 4165.0)
        self.assertEqual(float(records[0]["total_weight"]), 13.0)
        self.assertEqual(len(records[0]["lines"]), 4, 'все строки заказа сохранены')


if __name__ == "__main__":
    unittest.main(verbosity=2)

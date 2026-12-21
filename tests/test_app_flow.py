# -*- coding: utf-8 -*-
"""
Тесты интерфейса «Накладные Вкусняшка» (PySide6, offscreen)
+ бизнес-проверки из v2.3.0 (цены, веса, покупатели, поиск, нумерация).

Изоляция: история и настройки пишутся во временную папку, браузер и
диалоги подменяются заглушками.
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

TMP = tempfile.mkdtemp(prefix="nakladnye-test-ui-")
core.app_folder = lambda: TMP  # изоляция: не пишем в папку репозитория

from PySide6.QtWidgets import QApplication  # noqa: E402

import pages  # noqa: E402
import print_form  # noqa: E402
import main_window as mw  # noqa: E402

DIALOGS = []
OPENED = []
pages.show_message = lambda parent, title, text, kind="info": DIALOGS.append(
    (title, text, kind))
pages.ask_yes_no = lambda parent, title, text: True
pages.ask_text = lambda parent, title, label, default="": "ИП Новый Н. Н."
core.open_in_browser = lambda path: OPENED.append(path) or True

PRINTED = []   # (номер, покупатель) — куда ушла прямая печать
PDFS = []      # пути PDF-копий

print_form.print_invoice = (
    lambda parent, number, date, buyer, lines, total, total_weight:
    PRINTED.append((number, buyer)) or True)
print_form.save_pdf = (
    lambda path, number, date, buyer, lines, total, total_weight:
    PDFS.append(path) or True)


def qt_app() -> QApplication:
    return QApplication.instance() or QApplication([])


class AppFlow(unittest.TestCase):
    def setUp(self):
        qt_app()
        DIALOGS.clear()
        OPENED.clear()
        PRINTED.clear()
        PDFS.clear()
        settings_path = os.path.join(core.app_folder(), core.SETTINGS_FILE)
        if os.path.exists(settings_path):
            os.remove(settings_path)
        shutil.rmtree(core.history_folder(), ignore_errors=True)
        self.win = mw.MainWindow()
        DIALOGS.clear()  # стартовое предупреждение про временную папку — не ошибка
        self.inv = self.win.invoice

    def tearDown(self):
        self.win.close()
        self.win.deleteLater()
        qt_app().processEvents()

    # ------------------------------------------------------------- старт

    def test_01_templates_created(self):
        """Справочники создаются при первом запуске."""
        self.assertTrue(os.path.exists(core.external_path(core.PRODUCTS_FILE)),
                        'products.xlsx создан')
        self.assertTrue(os.path.exists(core.external_path(core.BUYERS_FILE)),
                        'buyers.xlsx создан')

    def test_02_empty_state(self):
        """Старт: пустое состояние, нули в итогах."""
        self.assertEqual(len(self.inv.rows), 0)
        self.assertFalse(self.inv.empty_state.isHidden(), 'empty-state виден')
        self.assertEqual(self.inv.count_badge.text(), '0 позиций')
        self.assertEqual(self.inv.total_goods.value.text(), '0 шт.')
        self.assertEqual(self.inv.total_weight.value.text(), '0,00 кг')
        self.assertEqual(self.inv.total_sum.value.text(), '0,00 ₽',
                         'итог к оплате пустой')
        self.assertEqual(self.inv.buyer.currentText(), '')

    # ------------------------------------------------------------- товары

    def test_03_goods_template(self):
        """Каталог: все товары из шаблона, цены на месте."""
        names = {p.name for p in self.inv.products}
        self.assertEqual(names, {row[0] for row in core.SAMPLE_PRODUCTS},
                         'все товары из шаблона')
        product = core.resolve_product(self.inv.products, 'Фантазия груша')
        self.assertIsNotNone(product, 'товар найден')
        self.assertEqual(product.price, 830.0, 'цена как в тесте v2.3.0')
        self.assertEqual(product.weight, 2.5)

    def test_04_row_values(self):
        """Строка: цена и вес в карточке товара (как в старой карточке)."""
        row = self.inv.add_row(product='Фантазия груша', qty='2')
        self.assertEqual(row.price, 830.0, 'цена подставилась')
        self.assertEqual(row.weight.text(), '2,5 кг', 'вес как в тесте v2.3.0')
        self.assertEqual(row.sum_label.text(), '1 660,00', 'сумма строки')
        self.assertEqual(self.inv.count_badge.text(), '1 позиция')
        self.assertEqual(self.inv.total_goods.value.text(), '2 шт.')
        self.assertEqual(self.inv.total_weight.value.text(), '5 кг')
        self.assertEqual(self.inv.total_sum.value.text(), '1 660,00 ₽')
        self.assertTrue(self.inv.empty_state.isHidden(), 'empty-state скрыт')

    def test_05_quantities(self):
        """Количества: дробные через запятую, сумма и вес по строкам."""
        row1 = self.inv.add_row(product='Пудинг шоколадный', qty='1,5')
        row2 = self.inv.add_row(product='Сырники', qty='2')
        self.assertEqual(row1.price, 684.0)
        self.assertEqual(row1.total, 1026.0)
        self.assertEqual(row2.price, 630.0)
        self.assertEqual(row2.total, 1260.0)
        self.assertEqual(self.inv.total_sum.value.text(), '2 286,00 ₽')
        self.assertEqual(self.inv.count_badge.text(), '2 позиции')

    def test_06_search_enter(self):
        """Поиск: Enter добавляет единственный похожий товар."""
        self.inv.search.setText('Фантазия')
        self.inv._search_enter()
        self.assertEqual(len(self.inv.rows), 1)
        self.assertEqual(self.inv.rows[0].product_text(), 'Фантазия груша')
        self.assertEqual(self.inv.search.text(), '', 'строка поиска очищена')

    def test_07_delete_row(self):
        """Удаление строки: счётчик и пустое состояние."""
        row1 = self.inv.add_row(product='Сырники', qty='1')
        self.inv.add_row(product='Слойка яблочная', qty='1')
        self.inv.remove_row(row1)
        self.assertEqual(len(self.inv.rows), 1)
        self.inv.remove_row(self.inv.rows[0])
        self.assertEqual(len(self.inv.rows), 0)
        self.assertFalse(self.inv.empty_state.isHidden(), 'вернулось пустое состояние')

    # ------------------------------------------------------------- заказ

    def test_08_create_invoice(self):
        """Сформировать: файл, нумерация, история, покупатель в подсказках."""
        self.inv.buyer.setCurrentText('Магазин У дома')
        self.inv.add_row(product='Фантазия груша', qty='2')
        self.inv.create_invoice()
        self.assertEqual(DIALOGS, [], 'без ошибок')
        files = os.listdir(core.history_folder())
        html_files = [f for f in files if f.endswith('.html')]
        json_files = [f for f in files if f.endswith('.json')]
        self.assertEqual(len(html_files), 1, 'файл накладной создан')
        self.assertEqual(len(json_files), 1, 'запись истории создана')
        self.assertTrue(html_files[0].startswith('Накладная_1_'), 'первая накладная')
        history = core.load_history()
        self.assertEqual(len(history), 1, 'запись в истории')
        self.assertEqual(history[0]['buyer'], 'Магазин У дома')
        self.assertEqual(self.win.settings.get('last_number'), 1, 'номер списан')
        self.assertIn('Магазин У дома', self.win.settings.get('buyers', []),
                      'покупатель в подсказках')
        self.assertTrue(PRINTED, 'печать вызывалась')
        self.assertTrue(PDFS and PDFS[-1].endswith('.pdf'), 'PDF-копия сохранена')

        self.inv.add_row(product='Слойка яблочная', qty='1')
        self.inv.create_invoice()
        files = sorted(os.listdir(core.history_folder()))
        self.assertTrue(any(f.startswith('Накладная_2_') for f in files),
                        'вторая накладная № 2')
        self.assertEqual(self.win.settings.get('last_number'), 2)

    def test_09_validations(self):
        """Проверки как в v2.3.0: покупатель, пустой заказ, товар, количество."""
        self.inv.create_invoice()
        self.assertEqual(DIALOGS[-1][0], 'Не указан магазин')

        self.inv.buyer.setCurrentText('Магазин У дома')
        self.inv.create_invoice()
        self.assertEqual(DIALOGS[-1][0], 'Заказ пустой')

        self.inv.add_row(product='абракадабра', qty='1')
        self.inv.create_invoice()
        self.assertEqual(DIALOGS[-1][0], 'Строка 1: товар не найден')

        row = self.inv.rows[0]
        row.product.setCurrentText('Сырники')
        row.qty.setText('0')
        self.inv.create_invoice()
        self.assertEqual(DIALOGS[-1][0], 'Строка 1: введите корректное количество')
        self.assertEqual(row.quantity(), None)

    def test_10_print_draft(self):
        """«Печать накладной»: сразу диалог печати, без браузера и без истории."""
        self.inv.buyer.setCurrentText('Магазин У дома')
        self.inv.add_row(product='Сырники', qty='2')
        self.inv.print_draft()
        self.assertEqual(len(core.load_history()), 0, 'черновик не в истории')
        self.assertEqual(len(OPENED), 0, 'браузер не открывался')
        self.assertEqual(PRINTED, [(self.inv._next_number(), 'Магазин У дома')],
                         'печать напрямую, с покупателем')
        self.assertEqual(len(PDFS), 0, 'PDF — только при сохранении')

    def test_11_clear_order(self):
        """Очистка заказа: строки и покупатель сброшены."""
        self.inv.buyer.setCurrentText('Магазин У дома')
        self.inv.add_row(product='Сырники', qty='1')
        self.inv.clear_order()
        self.assertEqual(len(self.inv.rows), 0)
        self.assertEqual(self.inv.buyer.currentText(), '')
        self.assertFalse(self.inv.empty_state.isHidden())

    # ------------------------------------------------------------- история

    def _seed_history(self, created='2026-12-19T10:00:00'):
        os.makedirs(core.history_folder(), exist_ok=True)
        for number, buyer, total in ((1, 'Магазин У дома', 700.0),
                                     (2, 'Магазин Центр', 1500.0),
                                     (3, 'ИП Петров П. П.', 300.0)):
            core.save_invoice_record(
                os.path.join(core.history_folder(), f'запись_{number}.html'),
                {'number': number, 'created': created,
                 'buyer': buyer, 'lines': [{'name': 'Слойка яблочная', 'qty': 1}],
                 'total': total, 'total_weight': None, 'html': f'запись_{number}.html'})

    def test_12_history_search(self):
        """Поиск истории: магазин и пустой запрос."""
        self._seed_history()
        self.win.show_page('history')
        history_win = self.win.history

        history_win.search.setText('У дома')
        history_win.rebuild()
        self.assertEqual(history_win.count_badge.text(), '1 запись',
                         'нашли магазин')

        history_win.search.setText('')
        history_win.rebuild()
        self.assertEqual(history_win.count_badge.text(), '3 записи',
                         'без фильтра все записи')

        history_win.search.setText('неизвестный магазин')
        history_win.rebuild()
        self.assertEqual(history_win.count_badge.text(), '0 записей')
        self.assertEqual(DIALOGS, [], 'ошибок нет')

    def test_13_history_days(self):
        """История группирует записи по дням."""
        self._seed_history()
        self.win.show_page('history')
        from PySide6.QtWidgets import QWidget
        headers = [w for w in self.win.history.list_widget.findChildren(QWidget)
                   if w.objectName() == 'dayHeader']
        self.assertEqual(len(headers), 1, 'один день')

    # ------------------------------------------------------------- статистика

    def test_14_today_stats(self):
        """Карточки статистики: заказы и выручка сегодня."""
        from datetime import datetime
        self._seed_history(created=datetime.now().isoformat(timespec='seconds'))
        self.inv.refresh_stats()
        self.assertEqual(self.inv.stat_orders.value.text(), '3')
        self.assertEqual(self.inv.stat_revenue.value.text(), '2 500,00 ₽')
        self.assertEqual(self.inv.stat_stock.value.text(),
                         str(len(self.inv.products)), 'товаров в наличии')

    # ------------------------------------------------------------- настройки

    def test_15_theme_switch(self):
        """Смена темы сохраняется."""
        self.win.apply_theme('light')
        self.assertEqual(self.win.settings.get('theme'), 'light')
        self.win.apply_theme('dark')
        self.assertEqual(self.win.settings.get('theme'), 'dark')
        settings = core.load_settings()
        self.assertEqual(settings.get('theme'), 'dark', 'тема в файле')

    def test_16_next_number_setting(self):
        """Настройка номера: следующая накладная получает его."""
        self.win.show_page('settings')
        self.win.settings_page.number_spin.setValue(5)
        self.assertEqual(self.win.settings.get('last_number'), 4)
        self.inv.buyer.setCurrentText('Магазин У дома')
        self.inv.add_row(product='Сырники', qty='1')
        self.inv.create_invoice()
        files = os.listdir(core.history_folder())
        self.assertTrue(any(f.startswith('Накладная_5_') for f in files),
                        'накладная № 5')

    def test_17_buyers_page(self):
        """Покупатели: добавление сохраняется в справочник buyers.xlsx."""
        self.win.show_page('buyers')
        self.win.buyers.add_buyer()
        self.assertIn('ИП Новый Н. Н.',
                      core.load_buyers(core.external_path(core.BUYERS_FILE)),
                      'покупатель сохранён в buyers.xlsx')
        self.assertEqual(self.win.buyers.count_badge.text().split()[0], str(
            len(core.load_buyers(core.external_path(core.BUYERS_FILE)))
            + len(self.win.settings.get('buyers', []))), 'счётчик покупателей')

    def test_17b_enter_and_navigation(self):
        """Enter добавляет строку; стат-карточка ведёт в «Товары»."""
        row = self.inv.add_row(product='Сырники', qty='1')
        row.qty.returnPressed.emit()
        self.assertEqual(len(self.inv.rows), 2, 'строка добавлена по Enter')
        self.inv.stat_stock.mousePressEvent(None)
        self.assertIs(self.win.stack.currentWidget(), self.win.products,
                      'клик по «Товаров в наличии» открывает Товары')

    def test_18_products_page(self):
        """Страница товаров: все позиции в таблице."""
        self.win.show_page('products')
        self.assertEqual(self.win.products.table.rowCount(),
                         len(core.SAMPLE_PRODUCTS), 'все товары')
        self.assertEqual(self.win.products.table.item(0, 0).text(),
                         core.SAMPLE_PRODUCTS[0][0], 'первая строка')


if __name__ == '__main__':
    unittest.main(verbosity=2)

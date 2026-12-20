# -*- coding: utf-8 -*-
"""
Смоук-тесты анимаций кнопок (v2.5.0):
сжатие при нажатии, блик при наведении, мягкое свечение.
"""
import os
import sys
import unittest

os.environ["QT_QPA_PLATFORM"] = "offscreen"
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from PySide6.QtWidgets import QApplication  # noqa: E402

import widgets  # noqa: E402
import theme  # noqa: E402


def qt_app() -> QApplication:
    return QApplication.instance() or QApplication([])


class ButtonAnimations(unittest.TestCase):
    def setUp(self):
        qt_app()
        self.btn = widgets.ActionButton("Тест", "check", kind="primary")

    def test_01_properties(self):
        """У кнопки есть свойства анимации с исходными значениями."""
        self.assertEqual(self.btn.anim_scale, 1.0)
        self.assertEqual(self.btn.anim_shine, -0.2)
        self.assertEqual(self.btn.anim_glow, 0.0)
        self.assertEqual(self.btn.anim_snake, 0.0)

    def test_02_press_and_release(self):
        """Нажатие сжимает кнопку, отпускание возвращает (OutBack)."""
        self.btn._animate("anim_scale", 0.95, 120)
        self.btn._animate("anim_scale", 1.0, 220)
        self.assertTrue(self.btn._anims["anim_scale"].state()
                        == self.btn._anims["anim_scale"].State.Running)
        self.btn._anims["anim_scale"].stop()
        self.btn.set_scale(1.0)

    def test_03_paint_extremes(self):
        """Отрисовка на крайних значениях не падает (glow/shine/scale)."""
        self.btn.resize(160, 44)
        self.btn.set_scale(0.95)
        self.btn.set_shine(0.5)
        self.btn.set_glow(1.0)
        self.btn.set_snake(0.3)
        self.assertIsNotNone(self.btn.grab())
        self.btn.set_shine(1.2)   # блик завершён — не рисуется
        self.btn.set_glow(0.0)
        self.assertIsNotNone(self.btn.grab())

    def test_04_nav_button(self):
        """NavButton получил те же анимации."""
        nav = widgets.NavButton("Главная", "home")
        nav.set_scale(0.95)
        nav.set_shine(0.5)
        nav.set_glow(1.0)
        self.assertIsNotNone(nav.grab())

    def test_05_event_flows(self):
        """Анимационные потоки запускаются и рисуются без ошибок."""
        self.btn.show()
        qt_app().processEvents()
        self.btn._animate("anim_glow", 1.0, 250)
        self.btn._animate("anim_shine", 1.2, 380, start=-0.2)
        qt_app().processEvents()
        self.btn._animate("anim_glow", 0.0, 250)
        qt_app().processEvents()
        self.assertIsNotNone(self.btn.grab())


if __name__ == "__main__":
    unittest.main(verbosity=2)

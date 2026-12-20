# -*- coding: utf-8 -*-
"""
Прогон всей логики App/OrderRow/HistoryWindow с подменой customtkinter на заглушки:
сборка окна, пересчёты, проверки ввода, накладная с весом, история, покупатели,
первый запуск без файлов (как у мамы после скачивания .exe).
Запуск: python tests/test_app_flow.py
"""
import importlib.util
import os
import shutil
import sys
import tempfile
import types
from pathlib import Path

# на Windows консоль по умолчанию cp1252 — кириллица в логах её ломает
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

ROOT = Path(__file__).resolve().parents[1]
TMP = Path(tempfile.mkdtemp(prefix="nakladnye_flow_"))

# --------------------------------------------------------------- заглушки
class FakeVar:
    def __init__(self, master=None, value=""):
        self._value = value
        self._traces = []

    def get(self):
        return self._value

    def set(self, value):
        self._value = value
        for callback in list(self._traces):
            callback("name", "", "write")

    def trace_add(self, _mode, callback):
        self._traces.append(callback)


class FakeWidget:
    def __init__(self, master=None, **kwargs):
        self.master = master
        self.kwargs = dict(kwargs)
        self.destroyed = False
        self.calls = []            # системные вызовы: iconify, overrideredirect...
        self.geometry_calls = []
        self._geometry = "640x480+0+0"
        self.variable = kwargs.get("variable") or kwargs.get("textvariable")

    def grid(self, **kwargs):
        self.grid_info_ = kwargs

    def pack(self, **kwargs):
        pass

    def place(self, **kwargs):
        pass

    def place_forget(self):
        pass

    def configure(self, **kwargs):
        self.kwargs.update(kwargs)

    def cget(self, name):
        return self.kwargs.get(name)

    def destroy(self):
        self.destroyed = True

    def bind(self, *a, **k):
        pass

    def focus_set(self):
        pass

    def focus_force(self):
        pass

    def lift(self):
        pass

    def grid_columnconfigure(self, *a, **k):
        pass

    def grid_rowconfigure(self, *a, **k):
        pass

    def grid_propagate(self, *a, **k):
        pass

    def lower(self, *a, **k):
        pass

    def lift(self, *a, **k):
        pass

    def update_idletasks(self):
        pass

    def winfo_children(self):
        return []

    def winfo_rootx(self):
        return 0

    def winfo_rooty(self):
        return 0

    def winfo_x(self):
        return 0

    def winfo_y(self):
        return 0

    def winfo_width(self):
        return 400

    def winfo_height(self):
        return 300

    def winfo_id(self):
        return 1

    def winfo_viewable(self):
        return True

    def title(self, *a):
        pass

    def geometry(self, *a):
        if a:
            self.geometry_calls.append(a[0])
            self._geometry = a[0]
            return None
        return self._geometry

    def minsize(self, *a):
        pass

    def resizable(self, *a):
        pass

    def transient(self, *a):
        pass

    def protocol(self, *a):
        pass

    def iconbitmap(self, *a):
        pass

    def iconify(self):
        self.calls.append(("iconify",))

    def deiconify(self):
        self.calls.append(("deiconify",))

    def withdraw(self):
        self.calls.append(("withdraw",))

    def overrideredirect(self, *a):
        self.calls.append(("overrideredirect",) + a)

    def grab_set(self):
        pass

    def grab_release(self):
        pass

    def after(self, _ms, callback=None, *args):
        return "timer"

    def after_cancel(self, _id):
        pass

    def wait_window(self, *a):
        pass

    def winfo_screenwidth(self):
        return 1920

    def winfo_screenheight(self):
        return 1080

    def mainloop(self):
        pass

    def _reverse_window_scaling(self, value):
        return value

    def _apply_window_scaling(self, value):
        return value

    def set(self, value):
        if self.variable is not None:
            self.variable.set(value)

    def get(self):
        return self.variable.get() if self.variable is not None else ""


stub = types.ModuleType("customtkinter")
stub.StringVar = FakeVar
for cls_name in ("CTk", "CTkToplevel", "CTkFrame", "CTkScrollableFrame", "CTkLabel",
                 "CTkButton", "CTkEntry", "CTkComboBox", "CTkFont", "CTkImage"):
    setattr(stub, cls_name, type(cls_name, (FakeWidget,), {}))
stub.set_appearance_mode = lambda *a, **k: None
stub.set_default_color_theme = lambda *a, **k: None
sys.modules["customtkinter"] = stub

shutil.copy2(ROOT / "app.py", TMP / "app.py")
spec = importlib.util.spec_from_file_location("app", TMP / "app.py")
app = importlib.util.module_from_spec(spec)
sys.modules["app"] = app
spec.loader.exec_module(app)

# перехват диалогов и открытия браузера
dialogs = []
app.show_message = lambda master, title, message, kind="info": dialogs.append((kind, title))
app.ask_yes_no = lambda master, title, message: True
opened = []
app.open_in_browser = lambda path: opened.append(path) or True

ok = True


def check(label, got, expected):
    global ok
    good = got == expected
    ok = ok and good
    print(("  OK  " if good else " FAIL "), label, "->", repr(got),
          "" if good else f"(ожидалось {expected!r})")


# --------------------------------------------------------------- прогон
# «экран» фиксированный: проверки окна одинаковы и в Linux, и в Windows CI
app.App._work_area = lambda self: (0, 0, 1920, 1080)

window = app.App()
check("файлы справочников создались сами",
      all(os.path.exists(os.path.join(TMP, n))
          for n in ("products.xlsx", "buyers.xlsx")), True)
check("старт: одна пустая строка", len(window.rows), 1)
check("окно залочено: стартовый размер 1450×900",
      window.geometry_calls[0].split("+")[0], "1450x900")
check("итого при старте", window.total_label.kwargs["text"], "0,00 руб.")
check("вес при старте", window.weight_label.kwargs["text"], "—")
check("счётчик позиций", window.count_label.kwargs["text"], "0 позиций")
check("товары загружены", len(window.products) > 0, True)
check("покупатели из файла в подсказках",
      "ИП Иванов И. И." in window.buyer_suggest.values(), True)
check("подсказки по товарам работают",
      any("Слойка" in v for v in window.rows[0].suggest.values()), True)

# тень карточки — размытая картинка (PIL), а не фрейм-раздуватель строк
shadow_card = app.NeuCard(window)
check("тень — картинка, а не фрейм 200×200",
      (getattr(shadow_card, "_shadow", None), hasattr(shadow_card, "_shadow_label")),
      (None, True))

# темы (по умолчанию — тёмная)
check("кнопка темы в панели", window.title_bar.theme_btn.cget("text").strip(), "Светлая тема")
window.toggle_theme()
check("тема переключилась на светлую", app.load_settings()["theme"], "light")
check("текст кнопки сменился", window.title_bar.theme_btn.cget("text").strip(), "Тёмная тема")
window.toggle_theme()
check("тема обратно на тёмную", app.load_settings()["theme"], "dark")

row = window.rows[0]
row.product_var.set("Фантазия груша")
check("цена подтянулась (коробки)", row.price, 830.0)
check("вес упаковки в строке", row.weight_label.kwargs["text"], "2,5 кг")
row.qty_var.set("2")
check("сумма строки", row.total, 1660.0)
check("вес строки", row.line_weight, 5.0)
check("итого обновилось", window.total_label.kwargs["text"], "1 660,00 руб.")
check("вес заказа", window.weight_label.kwargs["text"], "5 кг")
check("счётчик позиций", window.count_label.kwargs["text"], "1 позиция")

window.add_row(focus=True)
check("вторая строка добавилась", len(window.rows), 2)
window.rows[1].product_var.set("Рулет")
check("поиск по части названия", window.rows[1].price, 1324.0)
window.rows[1].qty_var.set("1,5")
check("дробное количество", window.rows[1].total, 1986.0)
check("вес второй строки", window.rows[1].line_weight, 6.0)
check("общий вес", window.weight_label.kwargs["text"], "11 кг")
check("счётчик позиций", window.count_label.kwargs["text"], "2 позиции")

# пустой магазин
dialogs.clear()
window.create_invoice()
check("окно про магазин", dialogs[0][1], "Не указан магазин")

# буквы вместо количества
window.buyer_var.set("Магазин «У дома»")
window.rows[1].qty_var.set("две штуки")
check("кривое количество -> 0", window.rows[1].total, 0.0)
dialogs.clear()
window.create_invoice()
check("окно про количество", bool(dialogs) and "количество" in dialogs[0][1], True)
window.rows[1].qty_var.set("1,5")

# нормальная накладная
dialogs.clear()
window.create_invoice()
check("ошибок нет", dialogs, [])
check("браузер открыт", len(opened), 1)
folder = app.history_folder()
files = sorted(os.listdir(folder))
check("html + json сохранены",
      (sum(f.endswith(".html") for f in files), sum(f.endswith(".json") for f in files)),
      (1, 1))
html_text = open(os.path.join(folder, [f for f in files if f.endswith(".html")][0]),
                 encoding="utf-8").read()
check("колонка «Вес» в накладной", "<th>Вес, кг</th>" in html_text, True)
check("общий вес в накладной", "11 кг" in html_text.replace("\xa0", " "), True)
check("итого в накладной", "3 646,00".replace(" ", "\xa0") in html_text, True)
check("формат пол-А4", "линия отреза" in html_text, True)

record = app.load_history()[0]
check("история записана", (record["number"], record["buyer"], record["total_weight"]),
      (1, "Магазин «У дома»", 11.0))

# добавление покупателя
app.ask_text = lambda *a, **k: "ИП Новый Н. Н."
dialogs.clear()
window.add_buyer()
check("покупатель в настройках", app.load_settings()["added_buyers"], ["ИП Новый Н. Н."])
check("покупатель в автодополнении",
      "ИП Новый Н. Н." in window.buyer_suggest.values(), True)
check("подставлен в поле", window.buyer_var.get(), "ИП Новый Н. Н.")

# вторая накладная — нумерация растёт
window.buyer_var.set("ИП Новый Н. Н.")
window.create_invoice()
check("номер 2", app.load_settings()["last_number"], 2)
check("в истории две", len(app.load_history()), 2)

# окно истории
history_win = app.HistoryWindow(window)
check("история: все записи на экране", len(history_win._items) > 2, True)
history_win.search_var.set("У дома")
check("поиск фильтрует", len(history_win._items) > 0, True)
history_win.search_var.set("")

# печать из истории: временная копия с автопечатью
opened.clear()
history_win._open(app.load_history()[0], auto_print=True)
check("копия отправлена в браузер", len(opened), 1)
check("имя копии", "печать_накладная" in os.path.basename(opened[0]), True)
check("в копии автопечать",
      "window.print(); }, 400)" in open(opened[0], encoding="utf-8").read(), True)

# открытие из истории: обычный HTML
opened.clear()
history_win._open(app.load_history()[1], auto_print=False)
check("обычный HTML открыт", len(opened) == 1 and opened[0].endswith(".html"), True)

# история закрывается кнопкой ✕
check("история: кнопка закрытия", callable(history_win.close_btn.cget("command")), True)
check("история: обновление в панели", callable(history_win.refresh_btn.cget("command")), True)
check("история: счётчик записей", "запис" in history_win.count_label.kwargs["text"], True)

# --------------------------------------------- управление главным окном
check("возврат из разворота определён",
      callable(getattr(window, "_valid_restore_geometry", None)), True)
window._restore_geometry = window.geometry()
window.toggle_maximize()
check("разворот — на рабочую область", window.geometry_calls[-1].split("+")[0],
      "1920x1080")
window.toggle_maximize()
check("возврат — к прежнему размеру", window.geometry_calls[-1].split("+")[0],
      "1450x900")

window._restore_geometry = "9999x9999+5000+5000"
check("возврат не увозит окно за экран",
      window._valid_restore_geometry().split("+")[0], "1904x1064")

# сворачивание: на Windows — системное, withdraw() не используется
saved_platform = sys.platform
saved_win32 = app._win32_minimize
sys.platform = "win32"
app._win32_minimize = lambda _w: False      # Win32-вызовы на заглушках не выполняем
try:
    window.calls.clear()
    window.minimize_window()
finally:
    sys.platform = saved_platform
    app._win32_minimize = saved_win32
names = [call[0] for call in window.calls]
check("win: сворачивание без withdraw", "withdraw" in names, False)
check("win: окно свёрнуто", "iconify" in names, True)
check("win: системная шапка отдана на время сворачивания",
      ("overrideredirect", False) in window.calls, True)


class _Click:
    def __init__(self, x, y):
        self.x_root, self.y_root = x, y


# двойной клик по верхней панели — разворот и обратно
window.maximized = False
window._drag_last = None
window.start_move(_Click(100, 100))
window.start_move(_Click(103, 101))
check("двойной клик — разворот", window.maximized, True)
window.start_move(_Click(103, 101))
window.start_move(_Click(105, 102))
check("двойной клик — возврат", window.maximized, False)
window._restore_geometry = window.geometry()

# смена темы сохраняет введённый заказ
window.toggle_theme()
check("заказ пережил смену темы",
      (len(window.rows), window.rows[0].product_var.get()), (2, "Фантазия груша"))
check("итого сохранилось", window.total_label.kwargs["text"], "3 646,00 руб.")
check("вторая строка сохранилась", window.rows[1].qty_var.get(), "1,5")
window.toggle_theme()

# безвредные ошибки виджетов не показывают окно, а пишутся в лог
TclErr = type("TclError", (Exception,), {})
dialogs.clear()
window._on_unhandled_error(TclErr,
                           TclErr('bad window path name ".!neucard.!neubutton3.!label"'),
                           None)
check("безвредная ошибка — без окна", dialogs, [])
window._on_unhandled_error(ValueError, ValueError("настоящая проблема"), None)
check("настоящая ошибка показана", len(dialogs), 1)
check("ошибки пишутся в лог",
      os.path.exists(os.path.join(TMP, "errors.log")), True)

# удаление строки и очистка
window.remove_row(window.rows[0])
check("осталась одна строка", (len(window.rows), window.rows[0].number_label.kwargs["text"]),
      (1, "1"))
window.clear_order()
check("после очистки пусто",
      (len(window.rows), window.rows[0].is_empty(), window.buyer_var.get()),
      (1, True, ""))

# степпер количества [−] [+]
window.rows[0].step_qty(1)
check("+1 к количеству", window.rows[0].qty_var.get(), "2")
window.rows[0].step_qty(-2)
check("минус до нуля — пустое поле", window.rows[0].qty_var.get(), "")

# ------------------------------------------------- первый запуск «с нуля»
for name in ("products.xlsx", "buyers.xlsx", "settings.json"):
    path = os.path.join(TMP, name)
    if os.path.exists(path):
        os.remove(path)
fresh = app.App()
check("справочники пересоздались",
      all(os.path.exists(os.path.join(TMP, n))
          for n in ("products.xlsx", "buyers.xlsx")), True)
check("маме показано сообщение", fresh.startup_message is not None, True)
check("программа готова к работе", len(fresh.rows) == 1 and len(fresh.products) > 0, True)

shutil.rmtree(TMP, ignore_errors=True)

print()
print("ИТОГ:", "всё хорошо" if ok else "ЕСТЬ ОШИБКИ")
sys.exit(0 if ok else 1)

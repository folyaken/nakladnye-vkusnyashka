# -*- coding: utf-8 -*-
"""
Резервные копии: создание, поиск свежей, восстановление, авто-бэкап.
Запуск: python tests/test_backup.py
"""
import os
import sys
import tempfile
from pathlib import Path

from openpyxl import Workbook, load_workbook

# на Windows консоль по умолчанию cp1252 — кириллица в логах её ломает
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

ROOT = Path(__file__).resolve().parents[1]
TMP = Path(tempfile.mkdtemp(prefix="nakladnye_test_"))
sys.path.insert(0, str(ROOT))
import core as app  # noqa: E402

app.app_folder = lambda: str(TMP)

ok = True


def check(label, got, expected):
    global ok
    good = got == expected
    ok = ok and good
    print(("  OK  " if good else " FAIL "), label, "->", repr(got),
          "" if good else f"(ожидалось {expected!r})")


print("== создание копии ==")
app.create_products_template(app.external_path("products.xlsx"))
app.create_buyers_template(app.external_path("buyers.xlsx"))
os.makedirs(app.history_folder(), exist_ok=True)
with open(os.path.join(app.history_folder(), "Накладная_1.html"), "w",
          encoding="utf-8") as handle:
    handle.write("<html>тест</html>")

path = app.make_backup()
check("файл создан", path is not None and os.path.exists(path), True)
check("имя с датой", "Резервная_копия_" in os.path.basename(path), True)

from zipfile import ZipFile  # noqa: E402
with ZipFile(path) as archive:
    names = sorted(archive.namelist())
check("товары в копии", "products.xlsx" in names, True)
check("покупатели в копии", "buyers.xlsx" in names, True)
check("история в копии", "Накладные/Накладная_1.html" in names, True)

check("свежая копия найдена", app.latest_backup() == path, True)

print("== восстановление ==")
# ломаем данные
wb = Workbook()
wb.active.append(["Только один товар"])
wb.save(app.external_path("products.xlsx"))
wb.close()
os.remove(os.path.join(app.history_folder(), "Накладная_1.html"))

restored = app.restore_backup()
check("копия применена", restored == path, True)
check("товары вернулись", len(app.load_products(app.external_path("products.xlsx"))),
      len(app.SAMPLE_PRODUCTS))
check("история вернулась",
      os.path.exists(os.path.join(app.history_folder(), "Накладная_1.html")), True)

print("== защита от сюрпризов ==")
check("нет копий -> None", app.restore_backup(str(TMP / "нет.zip")), None)
# архив с чужими путями не должен выйти за пределы папки данных
evil = TMP / "evil.zip"
with ZipFile(evil, "w") as archive:
    archive.writestr("../хитрый.txt", "boo")
    archive.writestr("Накладные/../../хитрый2.txt", "boo")
    archive.writestr("products.xlsx", "не excel")
check("чужие пути пропущены",
      app.restore_backup(str(evil)) == str(evil), True)
check("за пределы ничего не ушло",
      os.path.exists(str(TMP.parent / "хитрый.txt")), False)

print("== авто-бэкап раз в сутки ==")
count_before = len(os.listdir(app.backup_folder()))
app.auto_backup()
check("второй раз за день — без новой копии",
      len(os.listdir(app.backup_folder())), count_before)

print("== начальные данные (без резервных копий) ==")
TMP2 = Path(tempfile.mkdtemp(prefix="nakladnye_test2_"))
app.app_folder = lambda: str(TMP2)
starter_dir = TMP2 / app.STARTER_DIR
starter_dir.mkdir()
app.create_products_template(str(starter_dir / "products.xlsx"))
app.create_buyers_template(str(starter_dir / "buyers.xlsx"))
check("прайс подставлен из начальных", app.restore_data_file("products.xlsx"), True)
check("прайс на месте", os.path.exists(app.external_path("products.xlsx")), True)
check("покупатели подставлены", app.restore_data_file("buyers.xlsx"), True)
check("нет нигде -> False", app.restore_data_file("нет_такого.xlsx"), False)

print("== свежая копия важнее начальных ==")
with open(app.external_path("buyers.xlsx"), "wb") as handle:
    handle.write(b"USERDATA")
check("копия создана", app.make_backup() is not None, True)
os.remove(app.external_path("buyers.xlsx"))
check("файл восстановлен", app.restore_data_file("buyers.xlsx"), True)
with open(app.external_path("buyers.xlsx"), "rb") as handle:
    check("взято из копии, не из начальных", handle.read(), b"USERDATA")

print("\nИТОГ:", "ok" if ok else "ЕСТЬ ОШИБКИ")
sys.exit(0 if ok else 1)

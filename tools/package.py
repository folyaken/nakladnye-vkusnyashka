# -*- coding: utf-8 -*-
"""
Собирает пакет для мамы: Nakladnye.zip (программа + справочники + памятка).

Запускается после сборки .exe:
    python tools/package.py          — собрать пакет
    python tools/package.py --check  — проверить, что пакет полный
"""
import shutil
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DIST = ROOT / "dist"
STAGE = ROOT / "пакет"
# имя архива латиницей: GitHub портит кириллицу в именах файлов релиза
OUT_ZIP = ROOT / "Nakladnye.zip"

EXE_NAMES = ("Накладные.exe", "Накладные")   # windows / linux (для проверки)
# справочники лежат в подпапке: распаковка нового архива поверх старой папки
# НЕ затирает файлы пользователя (обновление безопасно)
STARTER_DIR = "Начальные данные"
DATA_FILES = ("products.xlsx", "buyers.xlsx")
REQUIRED = DATA_FILES + ("ПАМЯТКА.txt", "ИНСТРУКЦИЯ.html", "logo.png")


def build() -> int:
    exe = next((DIST / name for name in EXE_NAMES if (DIST / name).exists()), None)
    if exe is None:
        print("Не найден .exe в папке dist — сначала соберите программу.", file=sys.stderr)
        return 1

    if STAGE.exists():
        shutil.rmtree(STAGE)
    STAGE.mkdir()
    shutil.copy2(exe, STAGE / exe.name)

    for name in REQUIRED:
        src = ROOT / name
        if not src.exists():
            print(f"ПРЕДУПРЕЖДЕНИЕ: не найден {name}", file=sys.stderr)
            continue
        if name in DATA_FILES:
            target = STAGE / STARTER_DIR / name
            target.parent.mkdir(exist_ok=True)
            shutil.copy2(src, target)
        else:
            shutil.copy2(src, STAGE / name)

    if OUT_ZIP.exists():
        OUT_ZIP.unlink()
    with zipfile.ZipFile(OUT_ZIP, "w", zipfile.ZIP_DEFLATED) as archive:
        for path in sorted(STAGE.rglob("*")):
            if path.is_file():
                archive.write(path, arcname=path.relative_to(STAGE).as_posix())

    print(f"Пакет готов: {OUT_ZIP.name}")
    for path in sorted(STAGE.rglob("*")):
        if path.is_file():
            rel = path.relative_to(STAGE).as_posix()
            print(f"  {rel} — {path.stat().st_size // 1024} КБ")
    return 0


def check() -> int:
    """Проверяет, что в архиве есть всё, что нужно маме."""
    if not OUT_ZIP.exists():
        print(f"Нет архива {OUT_ZIP.name}", file=sys.stderr)
        return 1

    with zipfile.ZipFile(OUT_ZIP) as archive:
        names = archive.namelist()

    problems = []
    if not any(name.startswith("Накладные") for name in names):
        problems.append("в архиве нет программы Накладные.exe")
    for name in REQUIRED:
        expected = f"{STARTER_DIR}/{name}" if name in DATA_FILES else name
        if expected not in names:
            problems.append(f"в архиве нет файла {expected}")
    for name in DATA_FILES:
        if name in names:
            problems.append(f"{name} лежит в корне архива — обновление затрёт данные")

    if problems:
        for problem in problems:
            print("ПРОБЛЕМА:", problem, file=sys.stderr)
        print("Содержимое архива:", names, file=sys.stderr)
        return 1

    print("Пакет полный, всё на месте:")
    for name in names:
        print("  ", name)
    return 0


if __name__ == "__main__":
    sys.exit(check() if "--check" in sys.argv else build())

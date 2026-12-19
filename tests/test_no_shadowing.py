# -*- coding: utf-8 -*-
"""
Защита от перекрытия методов customtkinter.

Если наследник виджета определит метод с тем же именем, что и внутри
customtkinter (например _on_release у кнопки), библиотека будет вызывать
НАШ метод вместо своего — и, например, перестанет работать клик.
Тест сравнивает имена методов наших классов с именами методов библиотеки.
Запуск: python tests/test_no_shadowing.py
"""
import ast
import os
import re
import sys
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

ROOT = Path(__file__).resolve().parents[1]

# намеренные переопределения, которые корректно вызывают super()
ALLOWED = {"grid", "destroy"}


def find_ctk_dir():
    """Папка с исходниками customtkinter (работает без tkinter)."""
    import site
    entries = list(sys.path) + list(getattr(site, "getsitepackages", lambda: [])())
    for entry in entries:
        if not entry:
            continue
        candidate = os.path.join(entry, "customtkinter")
        if os.path.isdir(candidate):
            return candidate
    return None


def library_method_names(ctk_dir: str) -> set:
    names = set()
    pattern = re.compile(r"^\s*def\s+(\w+)\s*\(")
    for path in Path(ctk_dir).rglob("*.py"):
        try:
            for line in path.read_text(encoding="utf-8").splitlines():
                match = pattern.match(line)
                if match:
                    names.add(match.group(1))
        except Exception:
            continue
    return names


def our_widget_methods(app_path: Path) -> dict:
    """{класс: {методы}} для всех классов-наследников виджетов customtkinter."""
    tree = ast.parse(app_path.read_text(encoding="utf-8"))
    result = {}
    for node in ast.walk(tree):
        if not isinstance(node, ast.ClassDef):
            continue
        bases = [ast.unparse(base) for base in node.bases]
        if any(base.startswith("ctk.") or base.startswith("customtkinter") for base in bases):
            methods = {item.name for item in node.body if isinstance(item, ast.FunctionDef)}
            result[node.name] = methods
    return result


def main() -> int:
    ctk_dir = find_ctk_dir()
    if ctk_dir is None:
        print(" customtkinter не найден — проверку перекрытий пропускаем")
        return 0

    lib_names = library_method_names(ctk_dir)
    our = our_widget_methods(ROOT / "app.py")

    problems = []
    for class_name, methods in sorted(our.items()):
        shadowed = {m for m in methods if m in lib_names} - ALLOWED - {m for m in methods if m.startswith("__")}
        for name in sorted(shadowed):
            problems.append(f"{class_name}.{name} перекрывает метод customtkinter")

    print("Классы-наследники виджетов:", ", ".join(sorted(our)) or "нет")
    if problems:
        for problem in problems:
            print(" FAIL ", problem)
        print("\nТак делать нельзя: библиотека вызовет наш метод вместо своего.")
        print("Переименуйте методы (например, _on_release -> _neu_release).")
        return 1

    print("  OK   ни один метод не перекрывает методы customtkinter")
    return 0


if __name__ == "__main__":
    sys.exit(main())

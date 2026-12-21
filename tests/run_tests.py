# -*- coding: utf-8 -*-
"""Запускает все тесты подряд: python tests/run_tests.py"""
import subprocess
import sys
from pathlib import Path

# на Windows консоль по умолчанию cp1252 — кириллица в логах её ломает
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

HERE = Path(__file__).resolve().parent
TESTS = ("test_no_shadowing.py", "test_logic.py", "test_app_flow.py",
         "test_totals.py", "test_animations.py", "test_pricelist.py",
         "test_edit.py", "test_print.py", "test_backup.py",
         "test_day_summary.py")

failed = 0
for name in TESTS:
    print(f"\n{'=' * 20} {name} {'=' * 20}")
    result = subprocess.call([sys.executable, str(HERE / name)])
    failed += 1 if result else 0

print()
print("ВСЕ ТЕСТЫ:", "пройдены" if failed == 0 else f"ЕСТЬ ОШИБКИ ({failed})")
sys.exit(1 if failed else 0)

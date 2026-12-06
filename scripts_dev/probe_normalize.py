"""Проверка приведения ID через настоящий импорт файла агента.

Правило 6 от 28.11: прежде чем верить выводу, убедиться, что инструмент читает
то, что ему дали. Здесь импортируем сам check_charges.py и печатаем результат
нормализации для тех записей, что встречаются в наших файлах.
"""
import importlib.util
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
spec = importlib.util.spec_from_file_location(
    "check_charges", ROOT / "skill_giga_utilities" / "scripts" / "check_charges.py")
m = importlib.util.module_from_spec(spec)
sys.modules["check_charges"] = m
spec.loader.exec_module(m)

cases = ["m001", "M001", "m 001", "M 001", "M-001", "M.001", "0001", "  M001 ", "M998", None, ""]
print(f"файл: {ROOT / 'skill_giga_utilities' / 'scripts' / 'check_charges.py'}")
for v in cases:
    print(f"  {v!r:12} -> {m.normalize_shop_id(v)!r}")

print("периоды:")
for v in ["2026-03", "2026.03", "03/2026", "март", None]:
    print(f"  {v!r:12} -> {m.normalize_period(v)!r}")
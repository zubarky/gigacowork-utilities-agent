"""Проверить форму результата против бизнес-требований.

БТ задают жёстко: три листа с определёнными именами и 13 колонок листа
«Отклонения» в определённом порядке. Метрика приёмки — 100% прогонов.

Запуск: python scripts_dev/check_form.py out/runs/run1.xlsx
"""
from __future__ import annotations

import sys
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:  # noqa: BLE001
    pass

from openpyxl import load_workbook

# То, что требует БТ, раздел «Состав результата».
EXPECTED_SHEETS = ["Отклонения", "Реестр исключений", "Журнал решений"]
EXPECTED_COLS = [
    "ID магазина", "Период", "Потребление, кВт·ч", "Начислено без НДС, руб.",
    "Норматив, кВт·ч", "Норматив, руб.", "Версия норматива", "Отклонение, кВт·ч",
    "Отклонение, % (кВт·ч)", "Отклонение, руб.", "Отклонение, % (руб.)",
    "Статус", "Обоснование",
]


def main() -> None:
    path = Path(sys.argv[1] if len(sys.argv) > 1 else "out/runs/run1.xlsx")
    wb = load_workbook(path, data_only=True, read_only=True)
    names = wb.sheetnames
    ok = True

    print(f"файл: {path.name}")
    print()
    print("--- листы ---")
    for want in EXPECTED_SHEETS:
        there = want in names
        ok = ok and there
        print(f"  «{want}»: {'есть' if there else 'НЕТ'}")
    extra = [n for n in names if n not in EXPECTED_SHEETS]
    if extra:
        print(f"  лишние листы: {extra}")

    print()
    print("--- колонки листа «Отклонения» ---")
    ws = wb["Отклонения"]
    header = [c for c in next(ws.iter_rows(values_only=True))]
    rows = ws.max_row - 1
    for i, want in enumerate(EXPECTED_COLS):
        got = header[i] if i < len(header) else "<нет>"
        mark = "ок" if got == want else "НЕ СОВПАЛО"
        if got != want:
            ok = False
        print(f"  {i + 1:>2}. {want:<26} -> {got:<26} {mark}")
    if len(header) != len(EXPECTED_COLS):
        ok = False
        print(f"  колонок {len(header)}, а требуется {len(EXPECTED_COLS)}")
    wb.close()

    print()
    print(f"строк данных в «Отклонения»: {rows}")
    print()
    print("ИТОГ: " + ("форма соответствует БТ" if ok else "ФОРМА НЕ СООТВЕТСТВУЕТ БТ"))


if __name__ == "__main__":
    main()

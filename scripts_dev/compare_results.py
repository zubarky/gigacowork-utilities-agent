"""Сравнить два файла результата по СОДЕРЖИМОМУ (не по байтам).

xlsx — это zip, и в него попадает время создания, поэтому хеши файлов
могут различаться при полностью одинаковых данных. Проверяем то, что
требует БТ: одинаковый ли результат по существу.

Запуск:
    python scripts_dev/compare_results.py out/runs/run1.xlsx out/runs/run2.xlsx ...
"""
from __future__ import annotations

import sys
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:  # noqa: BLE001
    pass

from openpyxl import load_workbook


def read_all(path: Path) -> dict[str, list[list]]:
    wb = load_workbook(path, data_only=True, read_only=True)
    data = {ws.title: [list(r) for r in ws.iter_rows(values_only=True)] for ws in wb.worksheets}
    wb.close()
    return data


def main() -> None:
    paths = [Path(p) for p in sys.argv[1:]]
    if len(paths) < 2:
        print("нужно минимум два файла")
        return

    base = read_all(paths[0])
    print(f"эталон сравнения: {paths[0].name}, листов {len(base)}")
    for title, rows in base.items():
        print(f"  лист «{title}»: строк {len(rows)}, колонок {len(rows[0]) if rows else 0}")
    print()

    all_same = True
    for other in paths[1:]:
        cur = read_all(other)
        same = True
        notes = []
        if set(cur) != set(base):
            same = False
            notes.append(f"  набор листов отличается: {sorted(cur)} против {sorted(base)}")
        for title in base:
            if title not in cur:
                continue
            if cur[title] != base[title]:
                same = False
                # найти первую различающуюся строку - это полезнее, чем "не совпало"
                for i, (a, b) in enumerate(zip(base[title], cur[title])):
                    if a != b:
                        notes.append(f"  лист «{title}», строка {i + 1}:")
                        notes.append(f"     {paths[0].name}: {a}")
                        notes.append(f"     {other.name}: {b}")
                        break
                else:
                    notes.append(f"  лист «{title}»: разное число строк "
                                 f"({len(base[title])} против {len(cur[title])})")
        print(f"{other.name}: {'СОВПАДАЕТ по содержимому' if same else 'ОТЛИЧАЕТСЯ'}")
        for n in notes:
            print(n)
        all_same = all_same and same

    print()
    print("ИТОГ: " + ("все файлы совпадают по содержимому" if all_same
                      else "ЕСТЬ РАСХОЖДЕНИЯ — воспроизводимость не доказана"))


if __name__ == "__main__":
    main()

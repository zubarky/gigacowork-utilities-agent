"""Сделать «неудобные» копии выгрузок: так заказчик и будет проверять.

Что делаем:
  1. charges_permuted.xlsx — колонки переставлены в случайном порядке, среди них
     лишние (Комментарий, Кто загрузил), которых нет в шаблоне.
  2. charges_oddsheet.xlsx — лист назван «Выгрузка за март» вместо «charges»,
     плюс перед таблицей две пустые строки-шапки отчёта.
  3. norms_permuted.xlsx, shops_permuted.xlsx — то же для нормативов и справочника.

Смысл проверки: агент ищет колонки по заголовкам, а лист берёт первый.
Если это так — результат обязан совпасть с прогоном на исходных файлах.

Запуск: python scripts_dev/make_awkward.py
"""
import sys
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:  # noqa: BLE001
    pass

from openpyxl import Workbook, load_workbook

BASE = Path(__file__).resolve().parent.parent
DATA = BASE / "data"
AWK = BASE / "data_awkward"


def read_sheet(path: Path) -> tuple[list, list[list]]:
    wb = load_workbook(path, data_only=True, read_only=True)
    ws = wb[wb.sheetnames[0]]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    wb.close()
    return rows[0], rows[1:]


def write_sheet(path: Path, sheet_title: str, headers: list, rows: list[list],
                blank_rows_before: int = 0) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title
    for _ in range(blank_rows_before):
        ws.append([None])
    ws.append(headers)
    for r in rows:
        ws.append(r)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def permute(headers: list, rows: list[list], order: list[int],
            extra: dict[str, list]) -> tuple[list, list[list]]:
    """Переставить колонки по order и дописать лишние колонки."""
    new_headers = [headers[i] for i in order] + list(extra)
    new_rows = []
    for r in rows:
        base = [(r[i] if i < len(r) else None) for i in order]
        new_rows.append(base + [extra[k][len(new_rows) % len(extra[k])] for k in extra])
    return new_headers, new_rows


def main() -> None:
    AWK.mkdir(exist_ok=True)

    # --- 1. начисления: перестановка + лишние колонки -----------------------
    h, rows = read_sheet(DATA / "charges.xlsx")
    n = len(h)
    # обратный порядок: самая неприятная перестановка
    order = list(range(n - 1, -1, -1))
    extra = {
        "Комментарий": ["", "сверено", "", "уточнить у поставщика"],
        "Кто загрузил": ["Иванова", "Петров", "Иванова", "Сидорова"],
    }
    nh, nrows = permute(h, rows, order, extra)
    write_sheet(AWK / "charges_permuted.xlsx", "charges", nh, nrows)
    print(f"charges_permuted.xlsx: колонок {len(nh)} (было {n}), порядок обратный, +2 лишние")

    # --- 2. начисления: другое имя листа + пустые строки сверху -------------
    write_sheet(AWK / "charges_oddsheet.xlsx", "Выгрузка за март", h, rows,
                blank_rows_before=2)
    print("charges_oddsheet.xlsx: лист «Выгрузка за март», 2 пустые строки сверху")

    # --- 3. нормативы: перестановка ----------------------------------------
    h, rows = read_sheet(DATA / "norms.xlsx")
    order = list(range(len(h) - 1, -1, -1))
    nh, nrows = permute(h, rows, order, {"Примечание": ["", "проверено"]})
    write_sheet(AWK / "norms_permuted.xlsx", "Нормативы", nh, nrows)
    print(f"norms_permuted.xlsx: колонок {len(nh)} (было {len(h)}), порядок обратный")

    # --- 4. справочник: перестановка ---------------------------------------
    h, rows = read_sheet(DATA / "shops.xlsx")
    order = list(range(len(h) - 1, -1, -1))
    nh, nrows = permute(h, rows, order, {})
    write_sheet(AWK / "shops_permuted.xlsx", "Справочник магазинов", nh, nrows)
    print(f"shops_permuted.xlsx: колонок {len(nh)} (было {len(h)}), порядок обратный")


if __name__ == "__main__":
    main()

"""Сверить результат агента с эталоном: по статусу и по номеру правила.

Сравнивает лист «Журнал решений» файла результата с листом «etalon» эталона
по порядку строк. Отвечает на один вопрос: делает ли агент задуманное.

Запуск:
    python compare_etalon.py --result out/result.xlsx --etalon data/etalon.xlsx
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:  # noqa: BLE001
    pass

from openpyxl import load_workbook


def read(path: Path, sheet: str | None = None) -> list[list]:
    wb = load_workbook(path, data_only=True, read_only=True)
    ws = wb[sheet] if sheet and sheet in wb.sheetnames else wb[wb.sheetnames[0]]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    wb.close()
    return rows


def main() -> None:
    p = argparse.ArgumentParser(description="Сверка результата агента с эталоном")
    p.add_argument("--result", default="out/result.xlsx")
    p.add_argument("--etalon", default="data/etalon.xlsx")
    p.add_argument("--quiet", action="store_true", help="только итог, без построчной таблицы")
    a = p.parse_args()

    et = read(Path(a.etalon))
    # лист журнала ищем по имени, а не по позиции
    res_raw = load_workbook(Path(a.result), data_only=True, read_only=True)
    sheet = next((s for s in res_raw.sheetnames if "Журнал" in s), res_raw.sheetnames[0])
    res_raw.close()
    res = read(Path(a.result), sheet)

    # В листе эталона после строк данных идёт блок «ПОЯСНЕНИЕ К ОТДЕЛЬНЫМ СЛУЧАЯМ»:
    # те же случаи, но без ожидаемого статуса и правила. Если брать все непустые
    # строки, пояснения попадают в знаменатель и точность падает вдвое.
    # Признак строки данных — целое число в колонке «Строка».
    def is_case_row(r: list) -> bool:
        return any(r) and isinstance(r[0], int)

    et_head, et_rows = et[0], [r for r in et[1:] if is_case_row(r)]
    res_head, res_rows = res[0], [r for r in res[1:] if is_case_row(r)]

    i_status = et_head.index("Ожидаемый статус")
    i_rule = et_head.index("Ожидаемое правило")
    j_rule = res_head.index("Правило")
    j_status = res_head.index("Статус")

    if not a.quiet:
        print(f"{'стр':>4} {'эталон':<22} {'агент':<22} {'правило эталона':<22} {'правило агента':<22}")

    ok_status = ok_rule = 0
    diffs = []
    for n, (e, g) in enumerate(zip(et_rows, res_rows), start=1):
        es, gs = str(e[i_status]).strip(), str(g[j_status]).strip()
        er, gr = str(e[i_rule]).strip(), str(g[j_rule]).strip()
        if es == gs:
            ok_status += 1
        else:
            diffs.append(f"  строка {n}: статус эталон «{es}», агент «{gs}»")
        if er == gr:
            ok_rule += 1
        else:
            diffs.append(f"  строка {n}: правило эталон «{er}», агент «{gr}»")
        if not a.quiet:
            print(f"{n:>4} {es:<22} {gs:<22} {er:<22} {gr:<22}")

    total = len(et_rows)
    print()
    print(f"строк: {total}")
    print(f"статус совпал: {ok_status}/{total} ({ok_status / total * 100:.1f}%)")
    print(f"правило совпало: {ok_rule}/{total} ({ok_rule / total * 100:.1f}%)")
    if len(res_rows) != total:
        print(f"ВНИМАНИЕ: строк в результате {len(res_rows)}, в эталоне {total}")
    for d in diffs:
        print(d)


if __name__ == "__main__":
    main()

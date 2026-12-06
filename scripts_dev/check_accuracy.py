"""Метрика БТ: точность по каждому полю, а не только «совпало/не совпало» целиком.

БТ требуют: «долю строк, где результат совпал с эталоном по всем полям, и
точность по каждому полю». Эталон хранит только статус и правило, поэтому
точность по полям считаем там, где эталон поля содержит.

Запуск: python scripts_dev/check_accuracy.py out/runs/run1.xlsx data/etalon.xlsx
"""
from __future__ import annotations

import sys
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:  # noqa: BLE001
    pass

from openpyxl import load_workbook


def main() -> None:
    res_path = Path(sys.argv[1] if len(sys.argv) > 1 else "out/runs/run1.xlsx")
    et_path = Path(sys.argv[2] if len(sys.argv) > 2 else "data/etalon.xlsx")

    wb = load_workbook(res_path, data_only=True, read_only=True)
    jr = [list(r) for r in wb["Журнал решений"].iter_rows(values_only=True)]
    wb.close()
    et = load_workbook(et_path, data_only=True, read_only=True)
    erows = [list(r) for r in et[et.sheetnames[0]].iter_rows(values_only=True)]
    et.close()

    jh, jrows = jr[0], [r for r in jr[1:] if any(r)]
    # В эталоне после строк данных идёт блок пояснений к отдельным случаям: те же
    # случаи, но без ожидаемого статуса и правила. Признак строки данных — целое
    # число в колонке «Строка»; без фильтра пояснения портят знаменатель.
    eh, erows = erows[0], [r for r in erows[1:] if any(r) and isinstance(r[0], int)]

    i_rule, i_status = jh.index("Правило"), jh.index("Статус")
    e_status, e_rule = eh.index("Ожидаемый статус"), eh.index("Ожидаемое правило")

    fields = {"Статус": (i_status, e_status), "Правило": (i_rule, e_rule)}
    hits = {k: 0 for k in fields}
    full = 0
    total = len(erows)

    for e, g in zip(erows, jrows):
        row_ok = True
        for name, (gi, ei) in fields.items():
            if str(e[ei]).strip() == str(g[gi]).strip():
                hits[name] += 1
            else:
                row_ok = False
        if row_ok:
            full += 1

    print(f"результат: {res_path.name}, эталон: {et_path.name}")
    print(f"строк: {total}")
    print()
    print("--- точность по полям ---")
    for name in fields:
        print(f"  {name:<10} {hits[name]}/{total} = {hits[name] / total * 100:.1f}%")
    print()
    print(f"--- строк, совпавших по ВСЕМ полям ---")
    print(f"  {full}/{total} = {full / total * 100:.1f}%")
    print()
    need = 95.0
    verdict = "выполнена" if full / total * 100 >= need else "НЕ выполнена"
    print(f"ИТОГ: метрика БТ «точность не менее {need:.0f}%» {verdict}")


if __name__ == "__main__":
    main()

"""Свежий замер метрики приёмки: три прогона, сверка с эталоном, форма, время.

Зачем: 28.11 метрики считались скриптами, которые читали заранее сохранённые
файлы. Здесь всё считается заново в одном месте и с одним временем, чтобы в
PDF уходили цифры, которые я только что получил сам.

Печатает таблицу «метрика / требование БТ / факт» и сохраняет out/metrics.txt.
"""
import subprocess
import sys
import time
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DEV = ROOT / "scripts_dev"
RUNS = ROOT / "out" / "runs"
RESULT = ROOT / "out" / "result.xlsx"
ETALON = ROOT / "data" / "etalon.xlsx"
CHARGES = ROOT / "data" / "charges.xlsx"
NORMS = ROOT / "data" / "norms.xlsx"
SHOPS = ROOT / "data" / "shops.xlsx"
CHECK = ROOT / "skill_giga_utilities" / "scripts" / "check_charges.py"
PARAMS = ROOT / "skill_giga_utilities" / "references" / "rules.json"

BT_COLUMNS = [
    "ID магазина", "Период", "Потребление, кВт·ч", "Начислено без НДС, руб.",
    "Норматив, кВт·ч", "Норматив, руб.", "Версия норматива",
    "Отклонение, кВт·ч", "Отклонение, % (кВт·ч)", "Отклонение, руб.",
    "Отклонение, % (руб.)", "Статус", "Обоснование",
]


def run_once(out: Path) -> float:
    t0 = time.perf_counter()
    # Кодировку stdout не задаём жёстко: на русской Windows python пишет в
    # cp866, на UTF-8-системе — в UTF-8. Жёсткое encoding="utf-8" роняло разбор
    # с UnicodeDecodeError ещё до сверки. Ошибки декодирования заменяем, чтобы
    # прогон не падал из-за одной нечитаемой буквы в сообщении.
    proc = subprocess.run(
        [sys.executable, str(CHECK), "--charges", str(CHARGES), "--norms", str(NORMS),
         "--shops", str(SHOPS), "--out", str(out), "--params", str(PARAMS)],
        capture_output=True, text=True, errors="replace",
    )
    dt = time.perf_counter() - t0
    if proc.returncode != 0:
        raise SystemExit(f"прогон упал: {proc.stderr}")
    return dt


def read_sheet(path: Path, name: str, stop_at_blank: bool = False):
    """Шапка и строки листа.

    stop_at_blank=True обрывает чтение на первой пустой строке. Так читается
    эталон: под таблицей в 30 строк идёт блок «ПОЯСНЕНИЕ К ОТДЕЛЬНЫМ СЛУЧАЯМ»,
    где те же случаи повторены без статуса и без правила. Если читать его
    вместе с таблицей, пояснения попадают в счёт и метрика падает до 46%.
    """
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[name]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    wb.close()
    body = []
    for r in rows[1:]:
        if stop_at_blank and not any(r):
            break
        body.append(r)
    return rows[0], body


def form_check(path: Path):
    wb = openpyxl.load_workbook(path)
    sheets_ok = all(s in wb.sheetnames for s in ("Отклонения", "Реестр исключений", "Журнал решений"))
    head, _ = read_sheet(path, "Отклонения")
    cols_ok = [str(h).strip() for h in head] == BT_COLUMNS
    return sheets_ok, cols_ok, wb.sheetnames


def accuracy(path: Path):
    """Свежая сверка с эталоном: строки сопоставляются по номеру строки.

    Эталон (data/etalon.xlsx, лист «etalon») хранит на каждую строку выгрузки
    ожидаемый статус и ожидаемое правило. Строки сопоставляем по номеру строки
    в выгрузке — по ключу «магазин + период» нельзя: в контрольном наборе есть
    строка без ID магазина, и ключ схлопнется.
    """
    head_g, rows_g = read_sheet(path, "Журнал решений")
    head_e, rows_e = read_sheet(ETALON, "etalon", stop_at_blank=True)
    names_g = [str(h).strip() for h in head_g]
    names_e = [str(h).strip() for h in head_e]

    i_num = names_g.index("Строка")
    i_rule = names_g.index("Правило")
    i_status = names_g.index("Статус")
    e_num = names_e.index("Строка")
    e_rule = names_e.index("Ожидаемое правило")
    e_status = names_e.index("Ожидаемый статус")

    got = {str(r[i_num]).strip(): r for r in rows_g if r[i_num] is not None}
    matched_rule = matched_status = matched_all = 0
    misses = []
    for er in rows_e:
        num = str(er[e_num]).strip()
        gr = got.get(num)
        if gr is None:
            misses.append(f"строка {num}: нет в результате")
            continue
        ok_rule = str(gr[i_rule]).strip() == str(er[e_rule]).strip()
        ok_status = str(gr[i_status]).strip() == str(er[e_status]).strip()
        matched_rule += ok_rule
        matched_status += ok_status
        if ok_rule and ok_status:
            matched_all += 1
        else:
            misses.append(f"строка {num}: ждали {er[e_rule]}/«{er[e_status]}», "
                          f"получили {gr[i_rule]}/«{gr[i_status]}»")
    for m in misses:
        print("  НЕ СОВПАЛО:", m)
    return matched_all, len(rows_e)


def main():
    RUNS.mkdir(parents=True, exist_ok=True)
    times = []
    for i in (1, 2, 3):
        times.append(run_once(RUNS / f"run{i}.xlsx"))
    run_once(RESULT)

    sheets_ok, cols_ok, names = form_check(RESULT)
    matched, total = accuracy(RESULT)
    acc = 100.0 * matched / total if total else 0.0
    fastest, slowest = min(times), max(times)

    # Воспроизводимость: сравниваем все ячейки: значения, без формул.
    base = [[c for row in read_sheet(RUNS / "run1.xlsx", s) for c in row] for s in names]
    same = True
    for run in ("run2.xlsx", "run3.xlsx"):
        cur = [[c for row in read_sheet(RUNS / run, s) for c in row] for s in names]
        if cur != base:
            same = False
            print(f"  РАСХОЖДЕНИЕ: {run} отличается от run1.xlsx")

    lines = [
        "МЕТРИКИ ПРИЁМКИ — СВЕЖИЙ ЗАМЕР (scripts_dev/make_metrics.py)",
        "=" * 62,
        f"Интерпретатор: {sys.executable}",
        f"Прогонов: 3 (+1 в out/result.xlsx)",
        "",
        "| Метрика БТ | Требование | Факт |",
        "|---|---|---|",
        f"| Точность (статус, правило) | не менее 95% | {acc:.0f}% ({matched} из {total}) |",
        f"| Форма результата | 3 листа, 13 колонок | листы {'все' if sheets_ok else 'НЕ ВСЕ'}, "
        f"колонки {'в порядке БТ' if cols_ok else 'НЕ В ПОРЯДКЕ'} |",
        f"| Воспроизводимость, 3 запуска | одинаковый результат | "
        f"{'совпадает по содержимому' if same else 'РАСХОДИТСЯ'} |",
        f"| Время ответа | до 1 минуты | {fastest:.2f} – {slowest:.2f} сек |",
        "",
        "Время каждого прогона: " + ", ".join(f"{t:.2f} сек" for t in times),
        "Листы результата: " + ", ".join(names),
    ]
    text = "\n".join(lines)
    print(text)
    (ROOT / "out" / "metrics.txt").write_text(text + "\n", encoding="utf-8")
    if not (sheets_ok and cols_ok and same and acc >= 95):
        raise SystemExit("МЕТРИКА НЕ ВЫПОЛНЕНА")


if __name__ == "__main__":
    main()
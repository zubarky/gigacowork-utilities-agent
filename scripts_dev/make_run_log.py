"""Сделать лог прогона агента: команда, вывод скрипта, время, состав файлов.

Нужен для PDF по задаче 7 («приложите скриншоты или лог одного прогона»)
и для метрики «время ответа агента».

Запуск: python scripts_dev/make_run_log.py
"""
from __future__ import annotations

import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:  # noqa: BLE001
    pass

from openpyxl import load_workbook

BASE = Path(__file__).resolve().parent.parent
PY = sys.executable
OUT = BASE / "out" / "run_log.txt"

CMD = [
    PY, "skill_giga_utilities/scripts/check_charges.py",
    "--charges", "data/charges.xlsx",
    "--norms", "data/norms.xlsx",
    "--shops", "data/shops.xlsx",
    "--out", "out/result.xlsx",
    "--params", "skill_giga_utilities/references/rules.json",
]


def sheet_summary(path: Path) -> list[str]:
    wb = load_workbook(path, data_only=True, read_only=True)
    lines = []
    for ws in wb.worksheets:
        lines.append(f"    лист «{ws.title}»: строк {ws.max_row - 1}, колонок {ws.max_column}")
    wb.close()
    return lines


def main() -> None:
    started = datetime.now()
    t0 = time.perf_counter()
    proc = subprocess.run(CMD, cwd=BASE, capture_output=True, text=True, encoding="utf-8")
    elapsed = time.perf_counter() - t0

    lines = []
    lines.append("ЛОГ ПРОГОНА АГЕНТА ПРОВЕРКИ КОММУНАЛЬНЫХ ПЛАТЕЖЕЙ")
    lines.append("=" * 70)
    lines.append(f"Дата и время прогона: {started.strftime('%d.%m.%Y %H:%M:%S')} (МСК)")
    lines.append(f"Время работы скрипта: {elapsed:.2f} секунды")
    lines.append(f"Код возврата: {proc.returncode}")
    lines.append("")
    lines.append("КОМАНДА ЗАПУСКА")
    lines.append("-" * 70)
    # пути в команде делаем относительными - так её можно повторить у себя
    shown = [c if not c.startswith(str(BASE)) else c.replace(str(BASE) + "\\", "") for c in CMD]
    shown[0] = "python"
    lines.append("python " + " ".join(shown[1:]))
    lines.append("")
    lines.append("ВЫВОД СКРИПТА")
    lines.append("-" * 70)
    lines.append(proc.stdout.strip() or "(пусто)")
    if proc.stderr.strip():
        lines.append("")
        lines.append("СООБЩЕНИЯ ОБ ОШИБКАХ")
        lines.append("-" * 70)
        lines.append(proc.stderr.strip())
    lines.append("")
    lines.append("ФАЙЛ РЕЗУЛЬТАТА")
    lines.append("-" * 70)
    res = BASE / "out" / "result.xlsx"
    if res.exists():
        lines.append(f"    out/result.xlsx, размер {res.stat().st_size} байт")
        lines.extend(sheet_summary(res))
    else:
        lines.append("    файл не создан")
    lines.append("")
    lines.append("ВХОДНЫЕ ФАЙЛЫ")
    lines.append("-" * 70)
    for name in ("data/charges.xlsx", "data/norms.xlsx", "data/shops.xlsx"):
        p = BASE / name
        lines.append(f"    {name}: {p.stat().st_size} байт" if p.exists() else f"    {name}: НЕТ")
    lines.append("")
    lines.append("=" * 70)
    lines.append("Примечание: решение по каждой строке принимает скрипт. Модель")
    lines.append("запускает скрипт и пересказывает результат, статусы не меняет.")

    text = "\n".join(lines)
    OUT.write_text(text, encoding="utf-8")
    print(text)
    print()
    print(f"записано в {OUT}")


if __name__ == "__main__":
    main()

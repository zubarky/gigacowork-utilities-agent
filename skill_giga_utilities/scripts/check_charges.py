#!/usr/bin/env python3
"""Сверка начислений за электроэнергию с нормативами потребления.

Решение принимает этот скрипт по правилам заказчика, а не языковая модель:
модель только запускает скрипт и пересказывает результат.

Вход: три файла Excel — начисления, нормативы, справочник магазинов.
Колонки ищутся ПО ЗАГОЛОВКАМ, а не по номеру, потому что проверять будут
на своих файлах с другим порядком и лишними колонками.

Выход: один файл Excel с тремя листами — «Отклонения», «Реестр исключений»,
«Журнал решений».

Запуск:
    python check_charges.py --charges data/charges.xlsx \
        --norms data/norms.xlsx --shops data/shops.xlsx \
        --out out/result.xlsx --params references/rules.json
"""
from __future__ import annotations

import argparse
import calendar
import json
import re
import sys
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import List, Optional, Tuple

# На Windows консоль по умолчанию отдаёт cp1251, и любой, кто читает наш вывод
# как UTF-8 (в том числе сборка релиза), падает на UnicodeDecodeError. Печатаем
# всегда в UTF-8; на расчёт это не влияет.
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:  # noqa: BLE001
    pass

from openpyxl import Workbook, load_workbook

# ---------------------------------------------------------------- правила ---

DEFAULT_PARAMS = {
    "threshold_pct": 0.10,          # порог превышения: 10% и по кВт·ч, и по руб.
    # Какая версия норматива берётся, когда на период подходят несколько.
    # "period_start" — последняя с датой начала не позже первого дня периода.
    "multi_version_policy": "period_start",
}

# Почему в параметрах только два ключа.
#
# Раньше здесь стояли ещё три — compare_vat, dedupe_keys и units_convert, — но
# код их не читал: сравнение всегда идёт по сумме без НДС, ключ дубля собирается
# из четырёх полей прямо в check_one, а единицы приводит parse_unit. Параметр,
# который ничего не меняет, хуже отсутствующего: он обещает настройку, которой
# нет. Заказчик выставит compare_vat = "including" и решит, что расчёт изменится.
#
# Ключ дубля намеренно не вынесен в параметры: требования задают его одной
# строкой — магазин, период, номер документа и тип начисления, — и менять его
# настройкой значило бы разрешить отойти от требований. Если понадобится, он
# добавляется здесь же, но вместе с проверкой, что все четыре поля учтены.

# ------------------------------------------------------------- заголовки ---

SYNONYMS = {
    "shop_id": ["ID магазина", "магазин", "код магазина", "id_shop", "shop"],
    "account": ["Лицевой счёт", "лицевой счет", "л/с", "account"],
    "meter": ["Счётчик", "счетчик", "meter"],
    "period": ["Период", "период", "period", "Период (месяц)", "месяц", "Период, месяц"],
    "date_from": ["Начало периода", "начало", "date_from"],
    "date_to": ["Конец периода", "конец", "date_to"],
    "doc_number": ["Номер документа", "документ", "doc"],
    "charge_type": ["Тип начисления", "тип", "charge_type",
                    "Тип начисления (основное, перерасчёт)",
                    "Тип начисления (основное, перерасчет)"],
    "consumption": ["Потребление", "кВт·ч", "квтч", "consumption",
                    "Потребление (кВт·ч)", "Расход"],
    "unit": ["Единица измерения", "единица", "unit"],
    "tariff": ["Тариф", "tariff"],
    "sum_net": ["Сумма без НДС", "без НДС", "sum_net"],
    "vat": ["НДС", "vat"],
    "sum_gross": ["Сумма с НДС", "с НДС", "sum_gross"],
    # нормативы
    "norm_kwh": ["Норматив потребления", "норматив кВт·ч", "norm_kwh"],
    "norm_unit": ["Единица измерения", "единица", "unit"],
    "norm_rub": ["Норматив суммы", "Норматив суммы (руб. без НДС)", "norm_rub"],
    "version": ["Версия", "version"],
    "valid_from": ["Действует с", "valid_from"],
    "calc_desc": ["Описание расчёта", "описание", "calc_desc"],
    # справочник
    "shop_name": ["Название", "название", "shop_name"],
    "area": ["Площадь", "площадь", "area"],
    "schedule": ["Режим работы", "режим", "schedule"],
    "state": ["Состояние", "состояние", "state",
              "Состояние (работает, закрыт)"],
}


def norm_text(value) -> str:
    """Нормализация текста для сравнения: регистр, пробелы, ё/е."""
    if value is None:
        return ""
    s = str(value).strip().lower().replace("ё", "е")
    s = re.sub(r"\s+", " ", s)
    return s


def get_col_letter(index: int) -> str:
    """Номер колонки (0-based) -> буква столбца Excel: 0 -> A, 25 -> Z, 26 -> AA."""
    n = int(index) + 1
    letters = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def get_sheet() -> str:
    """Имя листа файла начислений (для адреса ячейки в причине)."""
    return _CURRENT_SHEET[0] if _CURRENT_SHEET else "?"


_CURRENT_SHEET: list[str] = []


def find_columns(headers: list, needed: list[str]) -> dict[str, int]:
    """Найти индексы колонок по заголовкам (синонимы, регистр не важен)."""
    found: dict[str, int] = {}
    norm_headers = [norm_text(h) for h in headers]
    for key in needed:
        cands = [norm_text(x) for x in SYNONYMS.get(key, [key])]
        for i, h in enumerate(norm_headers):
            if h in cands and i not in found.values():
                found[key] = i
                break
    return found


def normalize_shop_id(value) -> str:
    """Приведение ID магазина к одному виду: регистр, пробелы и дефисы,
    ведущие нули.

    В разных файлах один магазин бывает записан как M001 и m001, «M 001»
    или «M-001» — тестовое задание прямо называет это ловушкой. Пробел и
    дефис считаются нормализуемыми знаками-разделителями и удаляются,
    поэтому «m 001» и «M-001» дают «M001».

    Точка нормализуемым знаком НЕ считается: оснований полагать её
    разделителем в нумерации магазинов нет, а удаление значимого знака
    склеило бы разные магазины. «M.001» остаётся «M.001» и, не найдясь
    в справочнике, честно даёт причину «магазин не найден».

    Ведущими нулями считается непрерывный ряд нулей в НАЧАЛЕ записи, до
    первого значащего знака: «000000000M0001» даёт «M0001», «0001» даёт «1».
    Нули после буквы — внутренние и значимые: «M0001» и «M001» это разные
    записи, они не склеиваются.
    """
    if value is None:
        return ""
    s = str(value).strip().upper()
    s = re.sub(r"[\s\-]+", "", s)
    s = re.sub(r"^0+", "", s)
    return s


def normalize_period(value) -> str:
    """Период в вид ГГГГ-ММ."""
    if value is None:
        return ""
    s = str(value).strip()
    m = re.match(r"^(\d{4})[-./](\d{1,2})", s)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}"
    m = re.match(r"^(\d{1,2})[-./](\d{4})$", s)
    if m:
        return f"{m.group(2)}-{int(m.group(1)):02d}"
    return s


def to_float(value):
    """Число или None, если значение не число. Никаких подстановок нулём.

    Понимает: число, «1668,3», «1 668,3» (в том числе с неразрывным пробелом),
    «1668.3 кВт·ч» (единица измерения внутри ячейки), «1 668,30».
    Отрицательные значения сохраняются — перерасчёт в минус бывает.
    """
    got, _why = parse_number(value)
    return got


# ------------------------------------------------- приведение вида данных ---
#
# В выгрузках одно и то же значение записывают по-разному: дату — датой, строкой
# ISO, строкой с точками или словом; число — числом, текстом с запятой, с
# пробелами между разрядами или с единицей внутри; ячейка бывает в текстовом
# формате (@), и тогда даже число приходит строкой.
#
# Поэтому всё приводится в одном месте и до всяких правил. У каждого разбора два
# результата: значение и способ, которым оно получено. Способ нужен, чтобы
# отличить «прочитал» от «угадал»: если разбор не удался, значение None, а в
# причине — как выглядело исходное. Правило «не смог прочитать» обязано давать
# «требуется уточнение» с адресом ячейки, а не «данных нет».

SPACES = "\u00a0\u202f\u2009 "  # обычный, неразрывный, узкий неразрывный, тонкий
MONTH_NAMES = (
    "январ", "феврал", "март", "апрел", "ма", "июн", "июл", "август", "сентябр",
    "октябр", "ноябр", "декабр",
)
MONTH_INDEX = {
    "янв": 1, "фев": 2, "мар": 3, "апр": 4, "мая": 5, "май": 5, "июн": 6,
    "июл": 7, "авг": 8, "сен": 9, "окт": 10, "ноя": 11, "дек": 12,
}


def parse_number(value) -> Tuple[Optional[float], str]:
    """Число из значения. Возвращает (число|None, как разобрали).

    Второй элемент — человеческая пометка: «числом», «из текста», «пусто»,
    «не разобрать: <исходное>». Она и делает разбор проверяемым.
    """
    if value is None:
        return None, "пусто"
    if isinstance(value, bool):  # bool — наследник int, но числом не является
        return None, "не число: логическое значение"
    if isinstance(value, (int, float)):
        return float(value), "числом"
    s = str(value)
    for ch in SPACES:
        s = s.replace(ch, "")
    s = s.strip()
    if not s:
        return None, "пусто"
    # число в начале строки: «1668.3 кВт·ч», «1668,30 ₽», «-300»
    m = re.match(r"^(-?\d+(?:[.,]\d+)?)", s)
    if not m:
        return None, f"не разобрать: {str(value).strip()[:40]!r}"
    try:
        return float(m.group(1).replace(",", ".")), "из текста"
    except ValueError:
        return None, f"не разобрать: {str(value).strip()[:40]!r}"


def parse_date(value) -> Tuple[Optional[date], str]:
    """Дата из значения. Возвращает (date|None, как разобрали).

    Понимает: дату, дату со временем, «2026-03-01», «01.03.2026», «1.3.2026»,
    «2026-03» (первое число месяца), «1 марта 2026».
    """
    if value is None:
        return None, "пусто"
    if isinstance(value, datetime):
        return value.date(), "дата со временем"
    if isinstance(value, date):
        return value, "дата"
    s = str(value)
    for ch in SPACES:
        s = s.replace(ch, " ")
    s = " ".join(s.split()).lower()
    if not s:
        return None, "пусто"
    m = re.match(r"^(\d{4})[-.](\d{1,2})[-.](\d{1,2})", s)                 # 2026-03-01
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3))), "ГГГГ-ММ-ДД"
        except ValueError:
            return None, f"не разобрать дату: {s[:40]!r}"
    m = re.match(r"^(\d{1,2})[./](\d{1,2})[./](\d{4})$", s)                # 01.03.2026
    if m:
        try:
            return date(int(m.group(3)), int(m.group(2)), int(m.group(1))), "ДД.ММ.ГГГГ"
        except ValueError:
            return None, f"не разобрать дату: {s[:40]!r}"
    m = re.match(r"^(\d{4})-(\d{1,2})$", s)                                # 2026-03
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), 1), "месяц"
        except ValueError:
            return None, f"не разобрать дату: {s[:40]!r}"
    m = re.match(r"^(\d{1,2})\s+([а-яё]+)\s*(\d{4})?$", s)                 # 1 марта 2026
    if m:
        word = m.group(2)
        for key, num in MONTH_INDEX.items():
            if word.startswith(key):
                year = int(m.group(3)) if m.group(3) else date.today().year
                try:
                    return date(year, num, int(m.group(1))), "словом"
                except ValueError:
                    return None, f"не разобрать дату: {s[:40]!r}"
    return None, f"не разобрать дату: {str(value).strip()[:40]!r}"


def parse_unit(value) -> Tuple[str, str]:
    """Единица измерения к виду «кВт·ч». Возвращает (единица, как разобрали).

    ВНИМАНИЕ: кВт — мощность, а кВт·ч — энергия. Их нельзя приравнивать,
    поэтому в приведении намеренно нет "кВт".

    кВт (мощность) намеренно НЕ приводится к кВт·ч: это разные величины.
    Понимает: кВт·ч, кВт*ч, кВт.ч, кВт ч, кВтч, кВт-ч, kWh, в любом регистре.
    """
    if value is None:
        return "", "пусто"
    s = str(value)
    for ch in SPACES:
        s = s.replace(ch, " ")
    s = s.strip().lower().replace("ё", "е")
    s = re.sub(r"\s+", "", s)
    if not s:
        return "", "пусто"
    if s in ("квтч", "квт*ч", "квт.ч", "квт-ч", "квт·ч", "kwh"):
        return "кВт·ч", "приведено"
    if s == "квт":
        return "кВт", "мощность, не приводится"
    return str(value).strip(), "не менялось"


def read_sheet_name(path: Path, sheet_name: Optional[str] = None) -> str:
    """Имя листа, с которым работает агент (для адреса ячейки в причинах)."""
    wb = load_workbook(path, data_only=True, read_only=True)
    name = sheet_name if sheet_name and sheet_name in wb.sheetnames else wb.sheetnames[0]
    wb.close()
    return name


def read_header_row(path: Path, sheet_name: Optional[str] = None,
                    expected: Optional[list[str]] = None) -> int:
    """Номер строки заголовков в файле (1-based), чтобы адрес ячейки был точным."""
    wb = load_workbook(path, data_only=True, read_only=True)
    ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb[wb.sheetnames[0]]
    known = set()
    if expected:
        for key in expected:
            for syn in SYNONYMS.get(key, [key]):
                known.add(norm_text(syn))
    best_row, best_hits = 1, -1
    for i, row in enumerate(ws.iter_rows(values_only=True), start=1):
        if not any(row):
            continue
        hits = sum(1 for c in row if c is not None and norm_text(c) in known)
        if hits > best_hits:
            best_row, best_hits = i, hits
    wb.close()
    return best_row


# ------------------------------------------------------------ чтение файлов ---


def read_table(path: Path, sheet_name: Optional[str] = None,
               expected: Optional[list[str]] = None) -> Tuple[list, List[List]]:
    """Прочитать первый (или указанный) лист и найти в нём строку заголовков.

    Заголовок не обязательно в первой строке: у выгрузок бывает шапка отчёта,
    название организации, пустые строки. Поэтому строку заголовков ИЩЕМ —
    ту, в которой больше всего узнаваемых названий колонок. Если `expected`
    не передан, берём первую непустую строку.

    Возвращает заголовки и строки данных под ними.
    """
    wb = load_workbook(path, data_only=True, read_only=True)
    ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb[wb.sheetnames[0]]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    wb.close()
    if not rows:
        return [], []

    if expected is None:
        for i, r in enumerate(rows):
            if any(r):
                return r, rows[i + 1:]
        return [], []

    # Собираем все известные названия колонок, чтобы узнать заголовок.
    known = set()
    for key in expected:
        for syn in SYNONYMS.get(key, [key]):
            known.add(norm_text(syn))

    best_i, best_hits = 0, -1
    for i, r in enumerate(rows[:20]):        # шапка выше 20 строк — уже не выгрузка
        hits = sum(1 for c in r if norm_text(c) in known)
        if hits > best_hits:
            best_i, best_hits = i, hits
    if best_hits <= 0:
        return rows[0], rows[1:]
    return rows[best_i], rows[best_i + 1:]


# --------------------------------------------------------------- проверки ---


@dataclass
class Decision:
    row_no: int
    shop_id: str
    period: str
    consumption: float | None
    sum_net: float | None
    norm_kwh: float | None
    norm_rub: float | None
    version: str
    dev_kwh: float | None
    dev_kwh_pct: float | None
    dev_rub: float | None
    dev_rub_pct: float | None
    status: str
    reason: str
    rule: str = ""
    action: str = ""


STATUS_OK = "в норме"
STATUS_OVER = "превышение"
STATUS_EXCL = "исключение"
STATUS_CHECK = "требуется уточнение"


def load_norms(path: Path) -> dict[tuple[str, str], list[dict]]:
    """Нормативы: (магазин, период) -> список версий, отсортированный по дате."""
    headers, rows = read_table(path, expected=["shop_id", "period", "norm_kwh", "norm_unit",
                                              "norm_rub", "version", "valid_from", "calc_desc"])
    cols = find_columns(headers, ["shop_id", "period", "norm_kwh", "norm_unit", "norm_rub",
                                 "version", "valid_from", "calc_desc"])
    missing = [c for c in ("shop_id", "period", "norm_kwh") if c not in cols]
    if missing:
        raise ValueError(f"в файле нормативов не найдены колонки: {missing}")

    table: dict[tuple[str, str], list[dict]] = {}
    for r in rows:
        if not any(r):
            continue
        shop = normalize_shop_id(r[cols["shop_id"]])
        period = normalize_period(r[cols["period"]])
        rec = {
            "norm_kwh": to_float(r[cols["norm_kwh"]]) if "norm_kwh" in cols else None,
            # исходное значение хранится отдельно: если числа из него не вышло,
            # причина должна назвать, что лежит в ячейке норматива
            "norm_kwh_raw": r[cols["norm_kwh"]] if "norm_kwh" in cols else None,
            "norm_unit": r[cols["norm_unit"]] if "norm_unit" in cols else None,
            "norm_rub": to_float(r[cols["norm_rub"]]) if "norm_rub" in cols else None,
            "version": r[cols["version"]] if "version" in cols else "",
            "valid_from": r[cols["valid_from"]] if "valid_from" in cols else None,
            "calc_desc": r[cols["calc_desc"]] if "calc_desc" in cols else "",
        }
        table.setdefault((shop, period), []).append(rec)
    for key in table:
        table[key].sort(key=lambda x: str(x["valid_from"] or ""))
    return table


def load_shops(path: Path) -> dict[str, dict]:
    headers, rows = read_table(path, expected=["shop_id", "shop_name", "account", "meter",
                                              "area", "schedule", "state"])
    cols = find_columns(headers, ["shop_id", "shop_name", "account", "meter", "area", "schedule", "state"])
    shops: dict[str, dict] = {}
    for r in rows:
        if not any(r):
            continue
        sid = normalize_shop_id(r[cols["shop_id"]]) if "shop_id" in cols else ""
        if not sid:
            continue
        shops[sid] = {
            "name": r[cols["shop_name"]] if "shop_name" in cols else "",
            "account": r[cols["account"]] if "account" in cols else "",
            "meter": r[cols["meter"]] if "meter" in cols else "",
            "area": r[cols["area"]] if "area" in cols else None,
            "schedule": r[cols["schedule"]] if "schedule" in cols else "",
            "state": r[cols["state"]] if "state" in cols else "",
        }
    return shops


def _period_first_day(period: str) -> Optional[str]:
    """Первый день периода в виде ГГГГ-ММ-ДД."""
    m = re.match(r"^(\d{4})-(\d{2})$", period or "")
    return f"{m.group(1)}-{m.group(2)}-01" if m else None


def is_partial_month(date_from, date_to) -> Tuple[bool, str]:
    """Неполный месяц по БТ 144: даты периода не покрывают календарный месяц.

    Берётся ровно то, что написано в требованиях: начало периода — первое число
    месяца, конец — последнее число того же месяца. Никакого порога в днях:
    прежние «25 дней» в документе не назывались.

    Возвращает (неполный?, пояснение). Пояснение нужно, чтобы отличить «месяц
    полный» от «даты не удалось прочитать»: раньше сбой чтения молча
    превращался в «месяц полный».

    Обе даты разбираются одним приведением (parse_date), поэтому понимаются
    дата, дата со временем, строка ГГГГ-ММ-ДД, ДД.ММ.ГГГГ и дата словом.
    """
    d1, why1 = parse_date(date_from)
    d2, why2 = parse_date(date_to)
    if d1 is None or d2 is None:
        # Называем только ту дату, которая не прочиталась: если одна разобралась,
        # повторять её значение незачем — человеку нужна сломанная ячейка.
        parts = []
        if d1 is None:
            parts.append("начало — "
                         f"{unreadable_reason(date_from, 'дата, например 2026-05-01')}")
        if d2 is None:
            parts.append("конец — "
                         f"{unreadable_reason(date_to, 'дата, например 2026-05-31')}")
        return False, "даты: " + ", ".join(parts)
    first = date(d1.year, d1.month, 1)
    last = date(d1.year, d1.month, calendar.monthrange(d1.year, d1.month)[1])
    if d1 == first and d2 == last:
        return False, "период покрывает календарный месяц"
    days = (d2 - d1).days + 1
    return True, (f"период {d1:%d.%m}–{d2:%d.%m} не покрывает календарный месяц "
                  f"({days} дн. из {calendar.monthrange(d1.year, d1.month)[1]})")


def unreadable_reason(raw, expected: str) -> str:
    """Причина для ячейки, из которой не вышло значения.

    Различие «пусто» и «мусор» намеренно не делается: действие человека в обоих
    случаях одно — вписать значение в нужном формате. Поэтому причина называет
    две вещи: что лежит в ячейке и что там ожидается.

    Пустота и пробелы описываются одинаково: для человека ячейка с одним
    пробелом и совсем пустая — одно и то же.
    """
    if raw is None or (isinstance(raw, str) and not raw.strip()):
        what = "ячейка пуста"
    else:
        what = f"в ячейке лежит {str(raw).strip()[:40]!r}"
    return f"{what}; ожидается {expected}"


def check_one(r, cols, shops, norms, params, seen_keys, row_no: Optional[int] = None) -> Decision:
    """Одна строка начислений -> одно решение по правилам (первое сработавшее)."""

    def get(name):
        return r[cols[name]] if name in cols else None

    # Номер строки берём из порядка перебора, а не из первой колонки: при
    # переставленных колонках в первой окажется что угодно (сумма, дата).
    if row_no is None:
        row_no = r[0] if isinstance(r[0], int) else None
    raw_shop = get("shop_id")
    shop_id = normalize_shop_id(raw_shop)
    period = normalize_period(get("period"))
    # Значение приводится один раз и вместе со способом разбора: если число не
    # прочиталось, это надо назвать «не разобрать», а не объявить «данных нет».
    cons, cons_how = parse_number(get("consumption"))
    sum_net, sum_how = parse_number(get("sum_net"))
    unit_raw = get("unit")
    unit, unit_how = parse_unit(unit_raw)

    def where(field_name: str) -> str:
        """Адрес значения в файле — чтобы человек нашёл ячейку, а не гадал."""
        col = get_col_letter(cols[field_name]) if field_name in cols else "?"
        return (f"файл начислений, лист «{get_sheet()}», колонка «{field_name}» "
                f"(столбец {col}), строка {row_no if row_no is not None else '?'}")

    def d(status, reason, rule, action="", norm=None):
        return Decision(
            row_no=row_no, shop_id=shop_id, period=period, consumption=cons, sum_net=sum_net,
            norm_kwh=norm.get("norm_kwh") if norm else None,
            norm_rub=norm.get("norm_rub") if norm else None,
            version=str(norm.get("version") or "") if norm else "",
            dev_kwh=None, dev_kwh_pct=None, dev_rub=None, dev_rub_pct=None,
            status=status, reason=reason, rule=rule, action=action,
        )

    # П1. нет обязательных данных
    #
    # Отдельно различаются два случая: значения в файле НЕТ и значение ЕСТЬ, но
    # не читается. Второй раньше объявлялся «нет потребления» — ложный диагноз,
    # человек шёл к поставщику за цифрой, которая лежала у него в файле.
    if not shop_id:
        return d(STATUS_CHECK, "не указан ID магазина", "П1_нет_ID",
                 "уточнить ID магазина в документе поставщика")
    if not period:
        return d(STATUS_CHECK, "не указан период начисления", "П1_нет_периода",
                 "уточнить период в документе поставщика")
    if cons is None:
        raw = get("consumption")
        # Причина — короткая метка, как в таблице правил: «не указано
        # потребление». Адрес ячейки и то, что в ней лежит, — часть
        # реализации: человеку они нужны, но не в причине, а в действии.
        return d(STATUS_CHECK,
                 "не указано потребление",
                 "П1_нет_потребления",
                 f"вписать потребление числом: {unreadable_reason(raw, 'число, например 1402.9')}; "
                 f"{where('consumption')}")

    # П2. магазин не найден в справочнике
    if shop_id not in shops:
        return d(STATUS_CHECK, "магазин не найден", "П2_нет_магазина",
                 f"добавить магазин в справочник или исправить ID: искали {shop_id}")

    # ПОРЯДОК ПРАВИЛ — ПО БИЗНЕС-ТРЕБОВАНИЯМ, строки 139–148.
    #
    # В БТ порядок задан явно: «Первое сработавшее условие определяет статус».
    # Нумерация БТ и кода совпадает. Правил сверх восьми из БТ здесь нет
    # намеренно: агент делает только то, что написано в задании. Проверки
    # лицевого счёта, счётчика и закрытого магазина, которые делались раньше,
    # убраны и вынесены в вопросы заказчику.
    #
    # БТ 3. дубль — РАНЬШЕ отсутствия норматива (БТ 6) и раньше проверки счёта.
    key = (shop_id, period, str(get("doc_number") or ""), norm_text(get("charge_type")))
    if key in seen_keys:
        return d(STATUS_EXCL,
                 "дубль строки: тот же магазин, период, документ и тип начисления",
                 "П3_дубль",
                 "сверить с первой строкой и убрать одну")
    seen_keys.add(key)

    # БТ 4. перерасчёт
    ctype = norm_text(get("charge_type"))
    if "перерасч" in ctype:
        return d(STATUS_EXCL, "перерасчёт за прошедший период", "П4_перерасчёт",
                 "сверить с ранее начисленным периодом вручную")

    # БТ 5. неполный месяц — по БТ 144: даты не покрывают календарный месяц
    partial, partial_why = is_partial_month(get("date_from"), get("date_to"))
    if partial:
        # Причина — по таблице правил: даты периода не покрывают календарный
        # месяц. Число дней в причину не входит: оно часть реализации, а
        # причина должна быть сравнимой со статусом.
        return d(STATUS_EXCL,
                 "начисление за неполный месяц: даты периода не покрывают календарный месяц",
                 "П5_неполный_месяц",
                 f"решить вручную: норматив на месяц не сопоставим с частью месяца ({partial_why})")
    if partial_why.startswith("даты:"):
        # Раньше здесь молча считалось, что месяц полный. Это ошибка: не смогли
        # прочитать данные — значит, данных не хватает, а не «всё в порядке».
        return d(STATUS_CHECK, "даты не прочитаны", "П5_неполный_месяц",
                 f"вписать даты начала и конца периода: {partial_why}")

    # БТ 6. нет норматива — РАНЬШЕ проверки единиц (БТ 7).
    #
    # В БТ порядок такой: сначала «нет норматива», потом «единица не совпадает».
    # Раньше в коде было наоборот, и строка 32 (дубль по магазину без норматива)
    # получала «нет норматива» вместо «дубль».
    # Проверка выполняется один раз: versions нужны и для отсутствия норматива,
    # и для выбора действующей версии, поэтому читаем словарь здесь.
    versions = norms.get((shop_id, period), [])
    if not versions:
        return d(STATUS_CHECK, "нет норматива на магазин и период", "П6_нет_норматива",
                 "запросить норматив у ответственного специалиста")

    # БТ 7. единицы измерения — по документу это правило раньше выбора версии,
    # но позже отсутствия норматива.
    if unit and unit != "кВт·ч":
        return d(STATUS_CHECK,
                 f"несовпадение единиц: единица измерения {str(unit_raw).strip()!r} "
                 f"несопоставима с нормативом (кВт·ч)",
                 "П7_единицы",
                 f"уточнить, это потребление (кВт·ч) или мощность (кВт); пересчёт не выполняется: {unit_how}")

    if len(versions) > 1:
        policy = params.get("multi_version_policy", "period_start")
        if policy == "period_start":
            # как в БТ: последняя версия с датой начала не позже первого дня периода
            period_start = _period_first_day(period)
            eligible = [v for v in versions
                        if v["valid_from"] is None or period_start is None
                        or str(v["valid_from"])[:10] <= period_start]
            if not eligible:
                dates = ", ".join(str(v["valid_from"]) for v in versions)
                return d(STATUS_CHECK, f"ни одна версия норматива не действует на начало периода ({dates})",
                         "П6_версии", "подтвердить, какая версия действует на этот период")
            # Решение 29.11: если подходят две версии с ОДНОЙ датой начала, выбрать
            # не по чему — порядок строк в файле не гарантирован, а три прогона
            # обязаны совпасть (БТ 96). Такой случай отдаём человеку.
            top_date = str(eligible[-1]["valid_from"])[:10]
            same_date = [v for v in eligible if str(v["valid_from"])[:10] == top_date]
            if len(same_date) > 1:
                marks = ", ".join(str(v.get("version") or "?") for v in same_date)
                return d(STATUS_CHECK,
                         f"у норматива две версии на одну дату начала ({top_date}): {marks}; "
                         f"выбор неоднозначен",
                         "П6_версии",
                         "подтвердить у специалиста по нормативам, какая версия действует")
            norm = eligible[-1]
            versions_note = f"версий {len(versions)}, взята действующая на начало периода"
        elif policy == "latest":
            norm = versions[-1]
            valid_from = norm["valid_from"]
            versions_note = (f"версий {len(versions)}, взята самая свежая "
                             f"(действует с {valid_from})")
        else:
            dates = ", ".join(str(v["valid_from"]) for v in versions)
            return d(STATUS_CHECK, f"у норматива {len(versions)} версии ({dates}), выбор неоднозначен",
                     "П6_версии", "подтвердить, какая версия действует на этот период")
    else:
        norm = versions[0]
        versions_note = ""
    if norm["norm_kwh"] is None:
        # Запись норматива есть, но значение в ней не заполнено. Для человека
        # это тот же случай, что и отсутствие записи: норматива нет, считать
        # не с чем. Требования называют одно условие — «нет норматива на
        # магазин и период», — и второго, «норматив есть, но пустой», не
        # задают; поэтому и правило одно.
        return d(STATUS_CHECK, "нет норматива на магазин и период", "П6_нет_норматива",
                 "запросить норматив у ответственного специалиста")

    # П8. сравнение с нормативом
    dev_kwh = cons - norm["norm_kwh"]
    dev_kwh_pct = dev_kwh / norm["norm_kwh"] if norm["norm_kwh"] else None
    dev_rub = None
    dev_rub_pct = None
    if sum_net is not None and norm["norm_rub"] not in (None, 0):
        dev_rub = sum_net - float(norm["norm_rub"])
        dev_rub_pct = dev_rub / float(norm["norm_rub"])

    thr = params["threshold_pct"]
    # БТ 148: «Превышение, если отклонение по кВт·ч или по сумме больше порога
    # (по умолчанию 10%); иначе "В норме"». Полосы вокруг порога в тексте нет, поэтому
    # ровно порог превышением НЕ считается — решает простое сравнение.
    over_kwh = dev_kwh_pct is not None and dev_kwh_pct > thr
    over_rub = dev_rub_pct is not None and dev_rub_pct > thr

    dec = Decision(
        row_no=row_no, shop_id=shop_id, period=period, consumption=cons, sum_net=sum_net,
        norm_kwh=norm["norm_kwh"], norm_rub=norm["norm_rub"], version=str(norm["version"] or ""),
        dev_kwh=dev_kwh, dev_kwh_pct=dev_kwh_pct, dev_rub=dev_rub, dev_rub_pct=dev_rub_pct,
        status=STATUS_OVER if (over_kwh or over_rub) else STATUS_OK,
        reason="", rule="",
    )
    if over_kwh or over_rub:
        parts = []
        if over_kwh:
            parts.append(f"потребление {cons:g} кВт·ч против норматива {norm['norm_kwh']:g} "
                         f"(+{dev_kwh_pct*100:.1f}%)")
        else:
            parts.append(f"потребление {cons:g} кВт·ч при нормативе {norm['norm_kwh']:g} "
                         f"({dev_kwh_pct*100:+.1f}%) — в пределах порога")
        if dev_rub_pct is not None:
            if over_rub:
                parts.append(f"сумма {sum_net:g} руб. против норматива {float(norm['norm_rub']):g} "
                             f"(+{dev_rub_pct*100:.1f}%)")
            else:
                parts.append(f"сумма {sum_net:g} руб. при нормативе {float(norm['norm_rub']):g} "
                             f"({dev_rub_pct*100:+.1f}%) — в пределах порога")
        dec.reason = "; ".join(parts)
        dec.rule = "П8_превышение"
        dec.action = "сигнал к проверке, а не доказанная переплата: сверить счётчик и документ"
    else:
        if dev_kwh_pct is not None and dev_kwh_pct < 0:
            dec.reason = (f"потребление {cons:g} кВт·ч против норматива {norm['norm_kwh']:g} кВт·ч "
                          f"— на {abs(dev_kwh_pct)*100:.1f}% ниже норматива")
        else:
            dec.reason = (f"потребление {cons:g} кВт·ч при нормативе {norm['norm_kwh']:g} кВт·ч "
                          f"({dev_kwh_pct*100:+.1f}%), в пределах порога {thr*100:.0f}%")
        dec.rule = "П9_в_норме"

    return dec


# ---------------------------------------------------------------- запись ---


def _r2(value):
    """Округлить до двух знаков для записи в файл. None остаётся None.

    Нужно, чтобы в отчёте не было компьютерных хвостов вида 144.2799999999997.
    На расчёт не влияет: вызывается только при формировании листа.
    """
    if value is None:
        return None
    try:
        return round(float(value), 2)
    except (TypeError, ValueError):
        return value


def write_report(out_path: Path, decisions: list[Decision]) -> None:
    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Отклонения"
    ws1.append([
        "ID магазина", "Период", "Потребление, кВт·ч", "Начислено без НДС, руб.",
        "Норматив, кВт·ч", "Норматив, руб.", "Версия норматива", "Отклонение, кВт·ч",
        "Отклонение, % (кВт·ч)", "Отклонение, руб.", "Отклонение, % (руб.)",
        "Статус", "Обоснование",
    ])
    for d in decisions:
        # Округляем ТОЛЬКО при записи в файл. Решение о превышении принято выше
        # по полным числам: если округлять до сравнения с порогом, строка на
        # границе 10% может уехать в другую сторону. Здесь же мы просто не
        # показываем заказчику компьютерный хвост вида 144.2799999999997,
        # который получается из двоичного представления дробных чисел.
        ws1.append([
            d.shop_id, d.period, _r2(d.consumption), _r2(d.sum_net),
            _r2(d.norm_kwh), _r2(d.norm_rub), d.version,
            _r2(d.dev_kwh),
            None if d.dev_kwh_pct is None else round(d.dev_kwh_pct * 100, 2),
            _r2(d.dev_rub),
            None if d.dev_rub_pct is None else round(d.dev_rub_pct * 100, 2),
            d.status, d.reason,
        ])

    ws2 = wb.create_sheet("Реестр исключений")
    ws2.append(["ID магазина", "Период", "Правило", "Причина", "Что сделать человеку"])
    for d in decisions:
        if d.status in (STATUS_EXCL, STATUS_CHECK):
            ws2.append([d.shop_id, d.period, d.rule, d.reason, d.action])

    ws3 = wb.create_sheet("Журнал решений")
    ws3.append(["Строка", "ID магазина", "Период", "Правило", "Основание", "Статус"])
    for d in decisions:
        ws3.append([d.row_no, d.shop_id, d.period, d.rule, d.reason, d.status])

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def run(charges: Path, norms: Path, shops: Path, out: Path, params_path: Optional[Path]) -> dict:
    params = dict(DEFAULT_PARAMS)
    if params_path and params_path.exists():
        params.update(json.loads(params_path.read_text(encoding="utf-8-sig")))

    shops_map = load_shops(shops)
    norms_map = load_norms(norms)
    headers, rows = read_table(charges, expected=list(SYNONYMS))
    cols = find_columns(headers, list(SYNONYMS))
    missing = [c for c in ("shop_id", "period", "consumption") if c not in cols]
    if missing:
        raise ValueError(f"в файле начислений не найдены колонки: {missing}")

    # Имя листа и номер строки заголовков — чтобы в причине можно было указать
    # адрес ячейки в самом файле, а не номер строки в списке данных.
    _CURRENT_SHEET.clear()
    _CURRENT_SHEET.append(read_sheet_name(charges))
    header_row = read_header_row(charges, expected=list(SYNONYMS))

    seen: set = set()
    decisions = []
    file_row = header_row
    for r in rows:
        if not any(r):
            continue
        file_row += 1
        decisions.append(
            check_one(r, cols, shops_map, norms_map, params, seen, row_no=file_row))
    write_report(out, decisions)

    counts = {s: sum(1 for d in decisions if d.status == s)
              for s in (STATUS_OK, STATUS_OVER, STATUS_EXCL, STATUS_CHECK)}
    return {
        "строк проверено": len(decisions),
        "в норме": counts[STATUS_OK],
        "превышений": counts[STATUS_OVER],
        "исключений": counts[STATUS_EXCL],
        "требует уточнения": counts[STATUS_CHECK],
        "файл результата": str(out),
    }


def main() -> None:
    p = argparse.ArgumentParser(description="Сверка начислений с нормативами")
    p.add_argument("--charges", required=True)
    p.add_argument("--norms", required=True)
    p.add_argument("--shops", required=True)
    p.add_argument("--out", required=True)
    p.add_argument("--params", default=None)
    a = p.parse_args()
    result = run(Path(a.charges), Path(a.norms), Path(a.shops), Path(a.out),
                 Path(a.params) if a.params else None)
    for k, v in result.items():
        print(f"{k}: {v}")


if __name__ == "__main__":
    main()
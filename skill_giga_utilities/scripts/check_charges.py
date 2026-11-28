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
import json
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import List, Optional, Tuple

from openpyxl import Workbook, load_workbook

# ---------------------------------------------------------------- правила ---

DEFAULT_PARAMS = {
    "threshold_pct": 0.10,          # порог превышения: 10% и по кВт·ч, и по руб.
    "compare_vat": "excluding",     # сумма сравнивается без НДС
    "dedupe_keys": ["shop_id", "period", "doc_number"],
    # ВНИМАНИЕ: кВт — мощность, а кВт·ч — энергия. Их нельзя приравнивать,
    # поэтому в приведении намеренно нет "кВт".
    "units_convert": {"kWh": "кВт·ч", "кВт*ч": "кВт·ч", "квтч": "кВт·ч", "кВт-ч": "кВт·ч"},
}

# ------------------------------------------------------------- заголовки ---

SYNONYMS = {
    "shop_id": ["ID магазина", "магазин", "код магазина", "id_shop", "shop"],
    "account": ["Лицевой счёт", "лицевой счет", "л/с", "account"],
    "meter": ["Счётчик", "счетчик", "meter"],
    "period": ["Период", "период", "period", "Период (месяц)", "месяц", "Период, месяц"],
    "date_from": ["Начало периода", "начало", "date_from"],
    "date_to": ["Конец периода", "конец", "date_to"],
    "doc_number": ["Номер документа", "документ", "doc"],
    "charge_type": ["Тип начисления", "тип", "charge_type"],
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
    "state": ["Состояние", "состояние", "state"],
}


def norm_text(value) -> str:
    """Нормализация текста для сравнения: регистр, пробелы, ё/е."""
    if value is None:
        return ""
    s = str(value).strip().lower().replace("ё", "е")
    s = re.sub(r"\s+", " ", s)
    return s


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
    """Приведение ID магазина к одному виду: регистр, пробелы внутри и по краям,
    ведущие нули, дефисы и точки.

    В разных файлах один магазин бывает записан как M001 и m001, «M 001»,
    «0001» или «M-001» — тестовое задание прямо называет это ловушкой.
    Пробелы и разделители удаляются, поэтому «m 001» и «M-001» дают «M001».
    """
    if value is None:
        return ""
    s = str(value).strip().upper()
    s = re.sub(r"[\s\-_.]+", "", s)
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
    """Число или None, если значение не число. Никаких подстановок нулём."""
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        return float(value)
    s = str(value).replace(" ", "").replace(",", ".").replace("₽", "")
    try:
        return float(s)
    except ValueError:
        return None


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


def is_partial_month(date_from, date_to) -> bool:
    """Неполный месяц: период длится явно меньше месяца."""
    try:
        d1 = date_from.date() if hasattr(date_from, "date") else None
        d2 = date_to.date() if hasattr(date_to, "date") else None
    except AttributeError:
        return False
    if not d1 or not d2:
        return False
    return (d2 - d1).days + 1 < 25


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
    cons = to_float(get("consumption"))
    sum_net = to_float(get("sum_net"))
    unit_raw = get("unit")
    unit = DEFAULT_PARAMS["units_convert"].get(str(unit_raw).strip(), str(unit_raw).strip())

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
    if not shop_id:
        return d(STATUS_CHECK, "не указан ID магазина", "П1_нет_ID",
                 "уточнить ID магазина в документе поставщика")
    if not period:
        return d(STATUS_CHECK, "не указан период начисления", "П1_нет_периода",
                 "уточнить период в документе поставщика")
    if cons is None:
        return d(STATUS_CHECK, "не указано потребление", "П1_нет_потребления",
                 "уточнить потребление в документе поставщика")

    # П2. магазин не найден в справочнике
    if shop_id not in shops:
        return d(STATUS_CHECK, f"магазин {shop_id} не найден в справочнике", "П2_нет_магазина",
                 "добавить магазин в справочник или исправить ID")

    # П3. дубль
    key = (shop_id, period, str(get("doc_number") or ""), norm_text(get("charge_type")))
    if key in seen_keys:
        return d(STATUS_EXCL, "дубль строки: тот же магазин, период и документ", "П3_дубль",
                 "сверить с первой строкой и убрать одну")
    seen_keys.add(key)

    # П4. перерасчёт
    ctype = norm_text(get("charge_type"))
    if "перерасч" in ctype:
        return d(STATUS_EXCL, "перерасчёт за прошедший период", "П4_перерасчёт",
                 "сверить с ранее начисленным периодом вручную")

    # П5. неполный месяц
    if is_partial_month(get("date_from"), get("date_to")):
        return d(STATUS_EXCL, "начисление за неполный месяц", "П5_неполный_месяц",
                 "решить вручную: норматив на месяц не сопоставим с частью месяца")

    # П6. единицы измерения
    if unit and unit != "кВт·ч":
        return d(STATUS_CHECK, f"единица измерения «{unit_raw}» несопоставима с нормативом (кВт·ч)", "П6_единицы",
                 "уточнить, это потребление (кВт·ч) или мощность (кВт)")

    # П7. нет норматива
    versions = norms.get((shop_id, period), [])
    if not versions:
        return d(STATUS_CHECK, "нет норматива на магазин и период", "П7_нет_норматива",
                 "запросить норматив у ответственного специалиста")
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
                         "П7_версии", "подтвердить, какая версия действует на этот период")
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
                     "П7_версии", "подтвердить, какая версия действует на этот период")
    else:
        norm = versions[0]
        versions_note = ""
    if norm["norm_kwh"] is None:
        return d(STATUS_CHECK, "в нормативе не указано потребление", "П7_норматив_пуст",
                 "дополнить норматив")

    # П8. сравнение с нормативом
    dev_kwh = cons - norm["norm_kwh"]
    dev_kwh_pct = dev_kwh / norm["norm_kwh"] if norm["norm_kwh"] else None
    dev_rub = None
    dev_rub_pct = None
    if sum_net is not None and norm["norm_rub"] not in (None, 0):
        dev_rub = sum_net - float(norm["norm_rub"])
        dev_rub_pct = dev_rub / float(norm["norm_rub"])

    thr = params["threshold_pct"]
    # на самой границе порога решение принимает человек: код не должен решать за него
    border = params.get("border_band_pct", 0.5) / 100
    over_kwh = dev_kwh_pct is not None and dev_kwh_pct > thr
    over_rub = dev_rub_pct is not None and dev_rub_pct > thr
    on_border = (dev_kwh_pct is not None and thr <= dev_kwh_pct <= thr + border) or \
                (dev_rub_pct is not None and thr <= dev_rub_pct <= thr + border)
    if on_border:
        dec_border = Decision(
            row_no=row_no, shop_id=shop_id, period=period, consumption=cons, sum_net=sum_net,
            norm_kwh=norm["norm_kwh"], norm_rub=norm["norm_rub"], version=str(norm["version"] or ""),
            dev_kwh=dev_kwh, dev_kwh_pct=dev_kwh_pct, dev_rub=dev_rub, dev_rub_pct=dev_rub_pct,
            status=STATUS_CHECK,
            reason=(f"отклонение на границе порога: потребление {dev_kwh_pct*100:.1f}%, "
                    f"сумма {(dev_rub_pct*100 if dev_rub_pct is not None else float('nan')):.1f}% "
                    f"при пороге {thr*100:.0f}%"),
            rule="П8_граница_порога",
            action="подтвердить у руководителя направления, считать ли это превышением",
        )
        return dec_border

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
        ws1.append([
            d.shop_id, d.period, d.consumption, d.sum_net, d.norm_kwh, d.norm_rub, d.version,
            d.dev_kwh,
            None if d.dev_kwh_pct is None else round(d.dev_kwh_pct * 100, 2),
            d.dev_rub,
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
        params.update(json.loads(params_path.read_text(encoding="utf-8")))

    shops_map = load_shops(shops)
    norms_map = load_norms(norms)
    headers, rows = read_table(charges, expected=list(SYNONYMS))
    cols = find_columns(headers, list(SYNONYMS))
    missing = [c for c in ("shop_id", "period", "consumption") if c not in cols]
    if missing:
        raise ValueError(f"в файле начислений не найдены колонки: {missing}")

    seen: set = set()
    decisions = [
        check_one(r, cols, shops_map, norms_map, params, seen, row_no=i + 1)
        for i, r in enumerate(r for r in rows if any(r))
    ]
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
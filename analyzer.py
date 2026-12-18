# -*- coding: utf-8 -*-
"""
K02 — ядро агента разбора отчёта по продажам.

Что делает:
  1) читает xlsx-отчёт K02 (листы «По клиентам», «По регионам», «По месяцам», «Исходные данные»);
  2) прогоняет 10 проверок качества данных (OK / WARN / FAIL);
  3) собирает «пакет фактов» — готовые числа и наблюдения для LLM.

LLM здесь не вызывается: все цифры считает только код.
"""
from __future__ import annotations

import calendar
import difflib
import re
from dataclasses import dataclass, asdict
from typing import Any

import pandas as pd

# ------------------------------------------------------------------ настройки

SHEET_NAMES = {
    "clients": ("По клиентам", "Клиент"),
    "regions": ("По регионам", "Регион"),
    "months": ("По месяцам", "Месяц"),
    "raw": ("Исходные данные", "Дата"),
}

COLUMNS = {
    "clients": {"клиент": "name", "заказов": "orders", "штук": "units",
                "выручка": "revenue", "доля": "share"},
    "regions": {"регион": "name", "заказов": "orders", "штук": "units",
                "выручка": "revenue", "доля": "share"},
    "months": {"месяц": "month", "заказов": "orders", "штук": "units",
               "выручка": "revenue", "прирост": "growth", "доля": "share"},
    "raw": {"дата": "date", "клиент": "client", "регион": "region",
            "товар": "product", "штук": "units", "цена": "price",
            "выручка": "revenue"},
}

NUMERIC = {"orders", "units", "revenue", "share", "growth", "price"}
SIMILAR_CUTOFF = 0.85


# ------------------------------------------------------------------ чтение

def _norm(v: Any) -> str:
    return re.sub(r"\s+", " ", str(v)).strip().lower().replace("ё", "е")


def _to_num(v: Any):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    t = (str(v).replace("\xa0", "").replace(" ", "")
         .replace(",", ".").replace("%", "").strip())
    if t in ("", "—", "–", "-"):
        return None
    try:
        return float(t)
    except ValueError:
        return None


def _is_dash(v: Any) -> bool:
    return isinstance(v, str) and v.strip() in ("—", "–", "-")


def _find_sheet(xls: pd.ExcelFile, wanted: str) -> str:
    for name in xls.sheet_names:
        if _norm(name) == _norm(wanted):
            return name
    for name in xls.sheet_names:
        if _norm(wanted) in _norm(name):
            return name
    raise ValueError(f"В файле нет листа «{wanted}». Есть: {', '.join(xls.sheet_names)}")


def _read_table(xls: pd.ExcelFile, sheet: str, first_col: str) -> pd.DataFrame:
    """Находит строку шапки по первому столбцу и возвращает таблицу под ней."""
    raw = pd.read_excel(xls, sheet_name=sheet, header=None)
    header_row = None
    for i in range(len(raw)):
        vals = [_norm(v) for v in raw.iloc[i].tolist() if pd.notna(v)]
        if vals and vals[0] == _norm(first_col):
            header_row = i
            break
    if header_row is None:
        raise ValueError(f"На листе «{sheet}» не нашёл шапку (первый столбец «{first_col}»)")

    header = [str(v).strip() if pd.notna(v) else f"_{j}"
              for j, v in enumerate(raw.iloc[header_row])]
    df = raw.iloc[header_row + 1:].copy()
    df.columns = header

    first = df.columns[0]
    blank = df[first].isna() | (df[first].astype(str).str.strip() == "")
    if blank.any():
        df = df.iloc[: int(blank.idxmax())]
    return df.reset_index(drop=True)


def _rename_columns(df: pd.DataFrame, sheet_key: str) -> pd.DataFrame:
    mapping = {}
    for col in df.columns:
        n = _norm(col)
        for prefix, canonical in COLUMNS[sheet_key].items():
            if n.startswith(prefix):
                mapping[col] = canonical
                break
    return df.rename(columns=mapping)


def _read_period(xls: pd.ExcelFile):
    """Период из шапки отчёта: «Отчёт по продажам · 01.01.2026 — 16.03.2026»."""
    pat = re.compile(r"\d{2}\.\d{2}\.\d{4}")
    for name in xls.sheet_names:
        head = pd.read_excel(xls, sheet_name=name, header=None, nrows=3)
        for v in head.values.flatten():
            if isinstance(v, str):
                found = pat.findall(v)
                if len(found) >= 2:
                    return (pd.to_datetime(found[0], dayfirst=True),
                            pd.to_datetime(found[1], dayfirst=True))
    return None, None


def _prepare(data: dict[str, pd.DataFrame]):
    """Приводит типы; отдельно запоминает текст, который не стал числом."""
    out, bad = {}, {}
    for key, df in data.items():
        df = df.copy()
        for c in list(df.columns):
            if c in NUMERIC:
                vals = df[c]
                conv = vals.map(_to_num)
                mask = vals.notna() & conv.isna() & ~vals.map(_is_dash)
                if mask.any():
                    bad[f"{key}.{c}"] = [str(v) for v in vals[mask].tolist()]
                df[c] = conv.astype("float64")
        if key == "raw":
            df["date"] = pd.to_datetime(df["date"], errors="coerce")
            for c in ("client", "region", "product"):
                df[c] = df[c].astype(str).str.strip()
        if key == "months":
            df["month"] = df["month"].astype(str).str.strip()
        out[key] = df
    return out, bad


# ------------------------------------------------------------------ проверки

@dataclass
class Check:
    n: int
    name: str
    level: str      # OK | WARN | FAIL
    detail: str


def run_checks(data: dict[str, pd.DataFrame], bad: dict, period) -> list[Check]:
    raw, months = data["raw"], data["months"]
    checks: list[Check] = []

    # 1. Пустые ячейки
    empties = []
    for key, df in data.items():
        for c in df.columns:
            if str(c).startswith("_"):
                continue
            m = df[c].isna()
            if key == "months" and c == "growth" and len(m):
                m = m.copy()
                m.iloc[0] = False          # у первого месяца прироста нет — это норма
            if m.any():
                empties.append(f"{key}/{c}: {int(m.sum())}")
    if empties:
        checks.append(Check(1, "Пустые ячейки", "WARN", "пусто: " + "; ".join(empties)))
    else:
        checks.append(Check(1, "Пустые ячейки", "OK", "пустых ячеек нет"))

    # 2. Числа вместо текста
    if bad:
        checks.append(Check(2, "Числа вместо текста", "WARN",
                            "; ".join(f"{k}: {v}" for k, v in bad.items())))
    else:
        checks.append(Check(2, "Числа вместо текста", "OK",
                            "в числовых столбцах только числа"))

    # 3. Даты читаются
    n_bad = int(raw["date"].isna().sum())
    if n_bad:
        checks.append(Check(3, "Даты читаются", "FAIL",
                            f"{n_bad} дат не распознаны — строки: "
                            f"{', '.join(map(str, raw.index[raw['date'].isna()] + 5))}"))
    else:
        dmin, dmax = raw["date"].min(), raw["date"].max()
        checks.append(Check(3, "Даты читаются", "OK",
                            f"{len(raw)} дат, диапазон {dmin:%d.%m.%Y} — {dmax:%d.%m.%Y}"))

    # 4. Полные дубликаты строк
    dup = int(raw.duplicated().sum())
    if dup:
        checks.append(Check(4, "Полные дубликаты строк", "WARN",
                            f"найдено {dup} — строки {list(raw.index[raw.duplicated()] + 5)}"))
    else:
        checks.append(Check(4, "Полные дубликаты строк", "OK", "дубликатов нет"))

    # 5. Похожие названия клиентов
    names = sorted({str(x) for x in raw["client"].dropna()})
    similar = []
    for i, a in enumerate(names):
        for b in names[i + 1:]:
            r = difflib.SequenceMatcher(None, a.lower(), b.lower()).ratio()
            if r >= SIMILAR_CUTOFF:
                similar.append(f"«{a}» ~ «{b}» ({r:.0%})")
    if similar:
        checks.append(Check(5, "Похожие названия клиентов", "WARN", "; ".join(similar)))
    else:
        checks.append(Check(5, "Похожие названия клиентов", "OK",
                            f"клиентов: {len(names)}, похожих пар нет"))

    # 6. Нули и отрицательные значения
    zeros = []
    for c in ("units", "price", "revenue"):
        n = int((raw[c] <= 0).sum())
        if n:
            zeros.append(f"{c}: {n}")
    for key in ("clients", "regions", "months"):
        n = int((data[key]["orders"] <= 0).sum() + (data[key]["revenue"] <= 0).sum())
        if n:
            zeros.append(f"{key}: {n}")
    if zeros:
        checks.append(Check(6, "Нули и отрицательные значения", "WARN", "; ".join(zeros)))
    else:
        checks.append(Check(6, "Нули и отрицательные значения", "OK",
                            "нулей и минусов нет"))

    # 7. Последний месяц неполный
    last_month = str(months["month"].iloc[-1])
    year, mon = map(int, last_month.split("-"))
    days_in = calendar.monthrange(year, mon)[1]
    days_done = int(raw["date"].max().day)
    left = days_in - days_done
    last_row = months.iloc[-1]
    if left > 0:
        checks.append(Check(7, "Последний месяц неполный", "WARN",
                            f"{last_month}: данные по {days_done:02d}.{mon:02d} — "
                            f"{days_done} из {days_in} дн., ещё {left} дн.; "
                            f"в месяце {int(last_row['orders'])} зак. "
                            f"Сравнивать с полными месяцами напрямую нельзя"))
    else:
        checks.append(Check(7, "Последний месяц неполный", "OK",
                            f"{last_month}: месяц полный"))

    # 8. Даты вне периода
    start, end = period
    if start is None:
        checks.append(Check(8, "Даты вне периода", "OK", "период в шапке не указан"))
    else:
        outside = int(((raw["date"] < start) | (raw["date"] > end)).sum())
        if outside:
            checks.append(Check(8, "Даты вне периода", "WARN", f"{outside} строк вне периода"))
        else:
            checks.append(Check(8, "Даты вне периода", "OK",
                                f"все даты внутри {start:%d.%m.%Y} — {end:%d.%m.%Y}"))

    # 9. Выручка = Штук × Цена
    calc = raw["units"] * raw["price"]
    mism = int(((raw["revenue"] - calc).abs() > 0.5).sum())
    if mism:
        checks.append(Check(9, "Выручка = Штук × Цена", "WARN",
                            f"не сходится в {mism} строках"))
    else:
        checks.append(Check(9, "Выручка = Штук × Цена", "OK",
                            f"сходится во всех {len(raw)} строках"))

    # 10. Сводки сходятся с исходными данными
    t_orders, t_units, t_rev = len(raw), float(raw["units"].sum()), float(raw["revenue"].sum())
    problems, shares = [], []
    for key in ("clients", "regions", "months"):
        s = data[key][["orders", "units", "revenue"]].sum()
        if (int(s["orders"]) != t_orders or abs(float(s["units"]) - t_units) > 0.01
                or abs(float(s["revenue"]) - t_rev) > 0.5):
            problems.append(key)
        shares.append(float(data[key]["share"].sum()))
    share_ok = all(99.0 <= x <= 101.0 for x in shares)
    if problems or not share_ok:
        checks.append(Check(10, "Сводки сходятся с исходными данными", "WARN",
                            f"расхождения: {problems or 'доли'}; "
                            f"суммы долей: {', '.join(f'{x:.1f}' for x in shares)}"))
    else:
        checks.append(Check(10, "Сводки сходятся с исходными данными", "OK",
                            f"заказы {t_orders}, штук {_fmt(t_units)}, "
                            f"выручка {_fmt(t_rev)} ₽ — совпадает во всех трёх сводках; "
                            f"доли {', '.join(f'{x:.1f}' for x in shares)}"))

    return checks


# ------------------------------------------------------------------ факты

def _fmt(n) -> str:
    return f"{float(n):,.0f}".replace(",", " ")


def build_facts(data: dict[str, pd.DataFrame], checks: list[Check], period) -> dict:
    raw, months = data["raw"], data["months"]

    total = {
        "revenue": float(raw["revenue"].sum()),
        "orders": int(len(raw)),
        "units": float(raw["units"].sum()),
    }
    total["avg_check"] = total["revenue"] / total["orders"] if total["orders"] else 0.0

    # --- месяцы
    last_month = str(months["month"].iloc[-1])
    months_rows = []
    for _, r in months.iterrows():
        orders = int(r["orders"]) if pd.notna(r["orders"]) else 0
        months_rows.append({
            "month": str(r["month"]),
            "orders": orders,
            "units": float(r["units"]) if pd.notna(r["units"]) else 0.0,
            "revenue": float(r["revenue"]) if pd.notna(r["revenue"]) else 0.0,
            "growth": None if pd.isna(r["growth"]) else float(r["growth"]),
            "share": None if pd.isna(r["share"]) else float(r["share"]),
            "avg_check": (float(r["revenue"]) / orders) if orders else 0.0,
            "incomplete": str(r["month"]) == last_month,
        })

    # --- сравнимое окно «с 1-го по N-е число» (N = день последней даты)
    day = int(raw["date"].max().day)
    window, prev = [], None
    for m in months_rows:
        sub = raw[(raw["date"].dt.strftime("%Y-%m") == m["month"]) &
                  (raw["date"].dt.day <= day)]
        rev = float(sub["revenue"].sum())
        window.append({
            "month": m["month"], "orders": int(len(sub)), "revenue": rev,
            "growth": None if not prev else (rev - prev) / prev * 100.0,
        })
        prev = rev

    # --- срезы из листов
    def _slice(df: pd.DataFrame) -> list[dict]:
        return [{
            "name": str(r["name"]), "orders": int(r["orders"]),
            "units": float(r["units"]), "revenue": float(r["revenue"]),
            "share": float(r["share"]),
        } for _, r in df.iterrows()]

    clients = _slice(data["clients"])
    regions = _slice(data["regions"])

    # --- товары — только из исходных данных (в сводках их нет)
    prod = (raw.groupby("product", as_index=False)
               .agg(units=("units", "sum"), revenue=("revenue", "sum"),
                    orders=("revenue", "size"))
               .sort_values("revenue", ascending=False))
    products = [{
        "name": str(r["product"]), "orders": int(r["orders"]),
        "units": float(r["units"]), "revenue": float(r["revenue"]),
        "share": float(r["revenue"]) / total["revenue"] * 100.0 if total["revenue"] else 0.0,
    } for _, r in prod.iterrows()]

    # --- концентрация
    top_client = max(clients, key=lambda x: x["share"]) if clients else None
    top_region = max(regions, key=lambda x: x["share"]) if regions else None

    # --- наблюдения (текстом, для человека и для LLM)
    notes: list[str] = []
    last = months_rows[-1]
    if last["incomplete"]:
        g = f" ({last['growth']:+.1f}% к прошлому месяцу)" if last["growth"] is not None else ""
        notes.append(
            f"Последний месяц {last['month']} неполный: данные по {day:02d}.{int(last['month'][5:]):02d}, "
            f"{last['orders']} зак., {_fmt(last['revenue'])} ₽{g}. "
            f"Сравнение с полными месяцами некорректно.")
    if len(window) >= 2:
        parts = " → ".join(f"{w['month']}: {_fmt(w['revenue'])} ₽ ({w['orders']} зак.)" for w in window)
        growths = ", ".join(f"{w['month']}: {w['growth']:+.1f}%"
                            for w in window[1:] if w["growth"] is not None)
        notes.append(f"Сравнимое окно (дни 1–{day}): {parts}. Изменение: {growths}.")
    if top_client:
        notes.append(f"Концентрация: клиент {top_client['name']} — {top_client['share']:.1f}% выручки; "
                     f"регион {top_region['name']} — {top_region['share']:.1f}%.")
    if products:
        notes.append("Товары: " + "; ".join(
            f"{p['name']} — {p['share']:.1f}% ({_fmt(p['revenue'])} ₽, {_fmt(p['units'])} шт)"
            for p in products) + ".")
    notes.append("Средний чек: " + ", ".join(
        f"{m['month']} — {_fmt(m['avg_check'])} ₽" for m in months_rows)
        + f"; за период — {_fmt(total['avg_check'])} ₽.")

    # --- сводка проверок
    levels = {"OK": 0, "WARN": 0, "FAIL": 0}
    for c in checks:
        levels[c.level] = levels.get(c.level, 0) + 1

    if period[0] is not None:
        period_text = f"{period[0]:%d.%m.%Y} — {period[1]:%d.%m.%Y}"
    else:
        period_text = "не указан"

    return {
        "period_text": period_text,
        "total": total,
        "months": months_rows,
        "window": {"day": day, "rows": window},
        "clients": clients,
        "regions": regions,
        "products": products,
        "concentration": {
            "top_client": top_client["name"] if top_client else None,
            "top_client_share": top_client["share"] if top_client else None,
            "top_region": top_region["name"] if top_region else None,
            "top_region_share": top_region["share"] if top_region else None,
        },
        "notes": notes,
        "check_levels": levels,
    }


def build_fact_text(facts: dict) -> str:
    """Текст «пакета фактов» — единственное, что увидит LLM."""
    t = facts["total"]
    L: list[str] = []
    L.append("ОТЧЁТ K02 · ПРОДАЖИ")
    L.append(f"Период: {facts['period_text']}")
    L.append(f"Строк в исходных данных: {t['orders']}")
    L.append("")
    L.append("ИТОГИ")
    L.append(f"- Выручка: {_fmt(t['revenue'])} ₽")
    L.append(f"- Заказов: {t['orders']}")
    L.append(f"- Штук: {_fmt(t['units'])}")
    L.append(f"- Средний чек: {_fmt(t['avg_check'])} ₽")

    L.append("")
    L.append("ПО МЕСЯЦАМ (лист «По месяцам»)")
    L.append("| Месяц | Заказов | Штук | Выручка, ₽ | Прирост | Доля |")
    L.append("|---|---|---|---|---|---|")
    for m in facts["months"]:
        g = "—" if m["growth"] is None else f"{m['growth']:+.1f}%"
        s = "—" if m["share"] is None else f"{m['share']:.1f}%"
        mark = " ⚠ неполный" if m["incomplete"] else ""
        L.append(f"| {m['month']}{mark} | {m['orders']} | {_fmt(m['units'])} | "
                 f"{_fmt(m['revenue'])} | {g} | {s} |")

    L.append("")
    L.append(f"СРАВНИМОЕ ОКНО (дни 1–{facts['window']['day']}, по исходным данным)")
    L.append("| Месяц | Заказов | Выручка, ₽ | К прошлому месяцу |")
    L.append("|---|---|---|---|")
    for w in facts["window"]["rows"]:
        g = "—" if w["growth"] is None else f"{w['growth']:+.1f}%"
        L.append(f"| {w['month']} | {w['orders']} | {_fmt(w['revenue'])} | {g} |")

    L.append("")
    L.append("ПО КЛИЕНТАМ (лист «По клиентам»)")
    L.append("| Клиент | Заказов | Штук | Выручка, ₽ | Доля |")
    L.append("|---|---|---|---|---|")
    for c in facts["clients"]:
        L.append(f"| {c['name']} | {c['orders']} | {_fmt(c['units'])} | "
                 f"{_fmt(c['revenue'])} | {c['share']:.1f}% |")

    L.append("")
    L.append("ПО РЕГИОНАМ (лист «По регионам»)")
    L.append("| Регион | Заказов | Штук | Выручка, ₽ | Доля |")
    L.append("|---|---|---|---|---|")
    for r in facts["regions"]:
        L.append(f"| {r['name']} | {r['orders']} | {_fmt(r['units'])} | "
                 f"{_fmt(r['revenue'])} | {r['share']:.1f}% |")

    L.append("")
    L.append("ПО ТОВАРАМ (из листа «Исходные данные» — в сводках товаров нет)")
    L.append("| Товар | Заказов | Штук | Выручка, ₽ | Доля |")
    L.append("|---|---|---|---|---|")
    for p in facts["products"]:
        L.append(f"| {p['name']} | {p['orders']} | {_fmt(p['units'])} | "
                 f"{_fmt(p['revenue'])} | {p['share']:.1f}% |")

    L.append("")
    L.append("НАБЛЮДЕНИЯ (посчитаны кодом)")
    for n in facts["notes"]:
        L.append(f"- {n}")

    lv = facts["check_levels"]
    L.append("")
    L.append(f"ПРОВЕРКИ КАЧЕСТВА: OK {lv.get('OK', 0)}, WARN {lv.get('WARN', 0)}, FAIL {lv.get('FAIL', 0)}")
    return "\n".join(L)


# ------------------------------------------------------------------ точка входа

def analyze_report(path_or_file) -> dict:
    """Полный проход: файл → таблицы → проверки → факты → текст фактов."""
    xls = pd.ExcelFile(path_or_file)
    period = _read_period(xls)

    data = {}
    for key, (sheet_name, first_col) in SHEET_NAMES.items():
        sheet = _find_sheet(xls, sheet_name)
        data[key] = _rename_columns(_read_table(xls, sheet, first_col), key)

    data, bad = _prepare(data)
    checks = run_checks(data, bad, period)
    facts = build_facts(data, checks, period)

    return {
        "data": data,
        "checks": checks,
        "facts": facts,
        "fact_text": build_fact_text(facts),
    }


if __name__ == "__main__":
    import sys
    res = analyze_report(sys.argv[1])
    for c in res["checks"]:
        print(f"[{c.level:4}] {c.n:>2}. {c.name}: {c.detail}")
    print()
    print(res["fact_text"])

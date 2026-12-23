# диагностика_ТТ_живые_chicago_v1.py
# -*- coding: utf-8 -*-
# Назначение: по Справочнику ТТ и Sales_all.parquet показать:
#             A) "Хороший (Командор)" — сколько из его 48 Chicago живых в Sales 2026 / P1..P9
#             Б) 79 Chicago с 2+ КТ — какие живые, какие КТ у них, есть ли "помечен"
# Вход:  Справочник_ТТ_для_Python.py, sales_all.parquet
# Выход: <ЛОГИ>\диагностика_ТТ_живые_chicago_v1_<штамп>.xlsx + лог
# Запуск: python "# диагностика_ТТ_живые_chicago_v1.py"

import os
import re
import sys
import time
import importlib.util
import datetime as dt
from collections import defaultdict

# ----------------------------- Tee-лог -----------------------------
LOG_DIR = r"c:\Users\m.tarasov\Documents\Рабочие документы\2026-10 Октябрь\2026-10-02\Логи"
os.makedirs(LOG_DIR, exist_ok=True)
_stamp = dt.datetime.now().strftime("%Y-%m-%d_%H%M%S")
LOG_PATH = os.path.join(LOG_DIR, f"диагностика_ТТ_живые_chicago_v1_{_stamp}.log")

class Tee:
    def __init__(self, path):
        self.f = open(path, "w", encoding="utf-8")
    def write(self, s):
        sys.__stdout__.write(s); self.f.write(s)
    def flush(self):
        sys.__stdout__.flush(); self.f.flush()

sys.stdout = Tee(LOG_PATH)

print("# Файл: диагностика_ТТ_живые_chicago_v1.py")
print(f"# Время: {dt.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
print(f"# Лог: {LOG_PATH}")
print("=" * 70)

t0 = time.time()

# ----------------------------- Пути -----------------------------
SPR_TT   = r"y:\Тарасов М.А\Справочные данные\Справочник_ТТ_для_Python.py"
CONFIG   = r"y:\Тарасов М.А\01. Единая база данных Корма (1С + SO&SKU)\Код\config.py"
OUT_XLSX = os.path.join(LOG_DIR, f"диагностика_ТТ_живые_chicago_v1_{_stamp}.xlsx")

for p in (SPR_TT, CONFIG):
    if not os.path.exists(p):
        print(f"ОШИБКА: не найден {p}")
        sys.exit(1)

# ----------------------------- Загрузка -----------------------------
print(f"\nЧитаю справочник: {SPR_TT}")
_spec = importlib.util.spec_from_file_location("spr_tt", SPR_TT)
spr = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(spr)
TT_MAP = spr.TT_MAP
BY_CONTRAGENT = spr.BY_CONTRAGENT
print(f"TT_MAP:         {len(TT_MAP):,}")
print(f"BY_CONTRAGENT:  {len(BY_CONTRAGENT):,}")

print(f"\nЧитаю config: {CONFIG}")
_spec = importlib.util.spec_from_file_location("config", CONFIG)
config = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(config)
SALES_PARQUET = config.PARQUET_SALES
print(f"PARQUET_SALES: {SALES_PARQUET}")

# ----------------------------- Нормализация Chicago -----------------------------
def norm_ch(v):
    if v is None:
        return ""
    s = str(v).strip().replace(" ", "")
    if s == "":
        return ""
    try:
        f = float(s)
        if f == int(f):
            return str(int(f))
    except (TypeError, ValueError):
        pass
    return s

# ----------------------------- Читаем Sales -----------------------------
print("\nЧитаю Sales (только нужные колонки)...")
import pandas as pd
sales = pd.read_parquet(
    SALES_PARQUET,
    columns=["pos_chicago_code", "mars_year", "mars_period"],
)
print(f"Строк: {len(sales):,}")

print("Нормализация ключей Sales...")
sales["_ch"]   = sales["pos_chicago_code"].apply(norm_ch)
sales["_year"] = sales["mars_year"].astype(str).str.strip()
sales["_per"]  = sales["mars_period"].astype(str).str.strip()

# P1..P9 2026
PERIODS = {"1", "2", "3", "4", "5", "6", "7", "8", "9"}
sales_2026 = sales[sales["_year"] == "2026"]
sales_p19  = sales_2026[sales_2026["_per"].isin(PERIODS)]
print(f"Sales 2026:      {len(sales_2026):,}")
print(f"Sales 2026 P1..P9: {len(sales_p19):,}")

# Агрегаты по Chicago
print("\nАгрегирую по Chicago...")
agg_2026 = sales_2026.groupby("_ch").size().to_dict()
agg_p19  = sales_p19.groupby("_ch").size().to_dict()

# ----------------------------- A. "Хороший (Командор)" -----------------------------
print("\n" + "=" * 70)
print("A. Хороший (Командор) — распределяющий центр")
print("=" * 70)

# Ищем по имени — оно длинное и точное
HOROSHIY_KT_CANDIDATES = [
    k for k in BY_CONTRAGENT.keys()
    if str(k).startswith("ТС Хороший")
]
print(f"Найдено КТ с префиксом 'ТС Хороший': {len(HOROSHIY_KT_CANDIDATES)}")
for k in HOROSHIY_KT_CANDIDATES:
    print(f"  - {k!r}")

if len(HOROSHIY_KT_CANDIDATES) != 1:
    print("ПРЕДУПРЕЖДЕНИЕ: ожидал ровно один КТ 'ТС Хороший ...', нашёл "
          f"{len(HOROSHIY_KT_CANDIDATES)}. Возьму первый.")
HOROSHIY_KT = HOROSHIY_KT_CANDIDATES[0] if HOROSHIY_KT_CANDIDATES else None

rows_horoshiy = []
if HOROSHIY_KT:
    ch_list = [norm_ch(x) for x in (BY_CONTRAGENT[HOROSHIY_KT].get("Chicago") or [])]
    ch_list = [c for c in ch_list if c]
    print(f"\nКТ: {HOROSHIY_KT!r}")
    print(f"Всего Chicago у КТ: {len(ch_list)}")

    n_alive_2026 = 0
    n_alive_p19  = 0
    total_rows_2026 = 0
    total_rows_p19  = 0
    for ch in ch_list:
        n26 = agg_2026.get(ch, 0)
        n19 = agg_p19.get(ch, 0)
        if n26 > 0: n_alive_2026 += 1
        if n19 > 0: n_alive_p19 += 1
        total_rows_2026 += n26
        total_rows_p19  += n19
        net = ""
        rec = TT_MAP.get(ch)
        if rec: net = rec.get("Сеть", "")
        rows_horoshiy.append({
            "Chicago": ch,
            "Сеть": net,
            "строк_2026": n26,
            "строк_P1_P9": n19,
            "живой_2026": "да" if n26 > 0 else "нет",
            "живой_P1_P9": "да" if n19 > 0 else "нет",
        })
    rows_horoshiy.sort(key=lambda r: (-r["строк_P1_P9"], r["Chicago"]))

    print(f"Живых в 2026:    {n_alive_2026} из {len(ch_list)}")
    print(f"Живых в P1..P9:  {n_alive_p19}  из {len(ch_list)}")
    print(f"Строк Sales 2026 (сумма по его Chicago): {total_rows_2026:,}")
    print(f"Строк Sales P1..P9 (сумма):             {total_rows_p19:,}")

    print("\nТОП-10 Chicago по числу строк в P1..P9:")
    for r in rows_horoshiy[:10]:
        print(f"  {r['Chicago']:>10}  {r['Сеть'][:30]:<30}  P1..P9: {r['строк_P1_P9']:>7,}")

    print("\nМёртвые (0 строк P1..P9):")
    dead = [r for r in rows_horoshiy if r["строк_P1_P9"] == 0]
    print(f"  всего: {len(dead)}")
    for r in dead[:20]:
        print(f"  {r['Chicago']:>10}  {r['Сеть'][:30]:<30}")

# ----------------------------- Б. 79 Chicago с 2+ КТ -----------------------------
print("\n" + "=" * 70)
print("Б. Chicago с 2+ КТ — какие живые, какие КТ")
print("=" * 70)

def flags_of(name: str) -> dict:
    s = "" if name is None else str(name)
    return {
        "мусор_помечен": bool(re.search(r"\(\s*помечен на удаление\s*\)", s, re.IGNORECASE)),
        "мусор_(*)":     bool(re.search(r"\(\s*\*\s*\)", s)),
        "мусор_#":       bool(re.search(r"#", s)),
        "мусор_не_испо": bool(re.search(r"\bне\s+исп\w*", s, re.IGNORECASE)),
        "мусор_точка":   bool(re.search(r"\.\s*$", s)),
        "мусор_ё":       bool(re.search(r"[ёЁ]", s)),
    }

rows_ch79 = []
for ch, rec in TT_MAP.items():
    kts = [str(x).strip() for x in (rec.get("Контрагенты") or []) if str(x).strip()]
    if len(kts) < 2:
        continue
    ch_n = norm_ch(ch)
    n26 = agg_2026.get(ch_n, 0)
    n19 = agg_p19.get(ch_n, 0)
    fl_all = [flags_of(k) for k in kts]
    rows_ch79.append({
        "Chicago": ch_n,
        "Сеть": rec.get("Сеть", ""),
        "кол-во_КТ": len(kts),
        "КТ1": kts[0] if len(kts) > 0 else "",
        "КТ2": kts[1] if len(kts) > 1 else "",
        "КТ3": kts[2] if len(kts) > 2 else "",
        "строк_2026": n26,
        "строк_P1_P9": n19,
        "живой_2026": "да" if n26 > 0 else "нет",
        "живой_P1_P9": "да" if n19 > 0 else "нет",
        "есть_помечен": any(f["мусор_помечен"] for f in fl_all),
        "есть_(*)":     any(f["мусор_(*)"] for f in fl_all),
        "есть_#":       any(f["мусор_#"] for f in fl_all),
        "есть_не_испо": any(f["мусор_не_испо"] for f in fl_all),
        "есть_ё":       any(f["мусор_ё"] for f in fl_all),
        "есть_точка":   any(f["мусор_точка"] for f in fl_all),
    })
rows_ch79.sort(key=lambda r: (-r["строк_P1_P9"], r["Chicago"]))
print(f"Chicago с 2+ КТ: {len(rows_ch79):,}")

alive79 = [r for r in rows_ch79 if r["строк_P1_P9"] > 0]
dead79  = [r for r in rows_ch79 if r["строк_P1_P9"] == 0]
with_musor79 = [r for r in rows_ch79 if r["есть_помечен"] or r["есть_(*)"] or r["есть_#"] or r["есть_не_испо"]]
print(f"  живых в P1..P9:  {len(alive79):,}")
print(f"  мёртвых:         {len(dead79):,}")
print(f"  с мусором в КТ:  {len(with_musor79):,}")

print("\nЖивые (P1..P9 > 0), топ-20 по строкам:")
for r in alive79[:20]:
    print(f"  {r['Chicago']:>10}  {r['Сеть'][:25]:<25}  P1..P9: {r['строк_P1_P9']:>7,}  КТ: {r['кол-во_КТ']}")

# ----------------------------- Сводка -----------------------------
summary = [
    ("A. Хороший — всего Chicago", len(rows_horoshiy)),
    ("A. Хороший — живых в 2026", sum(1 for r in rows_horoshiy if r["живой_2026"] == "да")),
    ("A. Хороший — живых в P1..P9", sum(1 for r in rows_horoshiy if r["живой_P1_P9"] == "да")),
    ("A. Хороший — сумма строк Sales 2026", sum(r["строк_2026"] for r in rows_horoshiy)),
    ("A. Хороший — сумма строк Sales P1..P9", sum(r["строк_P1_P9"] for r in rows_horoshiy)),
    ("", ""),
    ("Б. Chicago с 2+ КТ — всего", len(rows_ch79)),
    ("Б. живых в 2026", sum(1 for r in rows_ch79 if r["живой_2026"] == "да")),
    ("Б. живых в P1..P9", len(alive79)),
    ("Б. мёртвых в P1..P9", len(dead79)),
    ("Б. с мусором в КТ", len(with_musor79)),
]

# ----------------------------- Excel -----------------------------
print(f"\nПишу Excel: {OUT_XLSX}")
with pd.ExcelWriter(OUT_XLSX, engine="openpyxl") as w:
    pd.DataFrame(summary, columns=["показатель", "значение"]).to_excel(
        w, sheet_name="Сводка", index=False)
    pd.DataFrame(rows_horoshiy).to_excel(w, sheet_name="Хороший_все_Chicago", index=False)
    pd.DataFrame(rows_ch79).to_excel(w, sheet_name="Chicago_2plus_КТ_живые", index=False)

print(f"Готово: {OUT_XLSX}")
print("=" * 70)
print(f"# ВЫПОЛНЕНО за {time.time()-t0:.2f} сек")
sys.stdout.flush()
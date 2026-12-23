# диагностика_справочника_ТТ_v1.py
# -*- coding: utf-8 -*-
# Назначение: прочитать Справочник_ТТ_для_Python.py, выдать Excel-обзор:
#             - сводка по Chicago / Контрагентам
#             - Chicago с 2+ КТ (сценарий "точка + опт" / "старый + новый")
#             - Контрагент с 2+ Chicago (распределяющие центры, "Хороший")
#             - мусор в именах КТ ((помечен...), (*), #, не испо, точка, ё)
#             - кандидаты в один КТ после нормализации имени
# Вход:  y:\Тарасов М.А\Справочные данные\Справочник_ТТ_для_Python.py
# Выход: <ЛОГИ>\Справочник_ТТ_обзор_<штамп>.xlsx  + лог
# Запуск: python "# диагностика_справочника_ТТ_v1.py"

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
LOG_PATH = os.path.join(LOG_DIR, f"диагностика_справочника_ТТ_v1_{_stamp}.log")

class Tee:
    def __init__(self, path):
        self.f = open(path, "w", encoding="utf-8")
    def write(self, s):
        sys.__stdout__.write(s); self.f.write(s)
    def flush(self):
        sys.__stdout__.flush(); self.f.flush()

sys.stdout = Tee(LOG_PATH)

print("# Файл: диагностика_справочника_ТТ_v1.py")
print(f"# Время: {dt.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
print(f"# Лог: {LOG_PATH}")
print("=" * 70)

t0 = time.time()

# ----------------------------- Пути -----------------------------
SPR_TT = r"y:\Тарасов М.А\Справочные данные\Справочник_ТТ_для_Python.py"
OUT_XLSX = os.path.join(LOG_DIR, f"Справочник_ТТ_обзор_{_stamp}.xlsx")

if not os.path.exists(SPR_TT):
    print(f"ОШИБКА: не найден {SPR_TT}")
    sys.exit(1)

# ----------------------------- Загрузка справочника -----------------------------
print(f"Читаю: {SPR_TT}")
_spec = importlib.util.spec_from_file_location("spr_tt", SPR_TT)
spr = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(spr)

TT_MAP = spr.TT_MAP
BY_CONTRAGENT = spr.BY_CONTRAGENT

print(f"TT_MAP:         {len(TT_MAP):,}")
print(f"BY_CONTRAGENT:  {len(BY_CONTRAGENT):,}")

# ----------------------------- Нормализация имени КТ (только для кандидатов) -----------------------------
MUSOR_PATTERNS = {
    "помечен":      re.compile(r"\(\s*помечен на удаление\s*\)", re.IGNORECASE),
    "(*)":          re.compile(r"\(\s*\*\s*\)"),
    "#":            re.compile(r"#"),
    "не_испо":      re.compile(r"\bне\s+исп\w*", re.IGNORECASE),
    "финальная_точка": re.compile(r"\.\s*$"),
    "ё":            re.compile(r"[ёЁ]"),
}

def flags_of(name: str) -> dict:
    s = "" if name is None else str(name)
    return {
        "мусор_помечен": bool(MUSOR_PATTERNS["помечен"].search(s)),
        "мусор_(*)":     bool(MUSOR_PATTERNS["(*)"].search(s)),
        "мусор_#":       bool(MUSOR_PATTERNS["#"].search(s)),
        "мусор_не_испо": bool(MUSOR_PATTERNS["не_испо"].search(s)),
        "мусор_точка":   bool(MUSOR_PATTERNS["финальная_точка"].search(s)),
        "мусор_ё":       bool(MUSOR_PATTERNS["ё"].search(s)),
    }

def any_musor(flags: dict) -> bool:
    return any(flags.values())

def clean_kt_name(name: str) -> str:
    """Нормализация имени КТ — для группировки кандидатов. НЕ пишется обратно в справочник."""
    if name is None:
        return ""
    s = str(name).strip()
    # мусорные хвосты
    s = MUSOR_PATTERNS["помечен"].sub("", s)
    s = MUSOR_PATTERNS["(*)"].sub("", s)
    s = MUSOR_PATTERNS["#"].sub("", s)
    s = MUSOR_PATTERNS["не_испо"].sub("", s)
    s = MUSOR_PATTERNS["финальная_точка"].sub("", s)
    # ё->е
    s = s.replace("ё", "е").replace("Ё", "Е")
    # префиксы ООО / ИП / АО / ОАО / ЗАО в начале — убираем (для группировки)
    s = re.sub(r"^\s*(ООО|ОАО|ЗАО|АО|ИП)\s+", "", s, flags=re.IGNORECASE)
    # сжать пробелы
    s = re.sub(r"\s{2,}", " ", s).strip()
    # нижний регистр — чтобы "Зооаптека" и "зооаптека" склеивались
    s = s.lower()
    return s

# ----------------------------- Лист 1. Сводка -----------------------------
print("\nСтрою лист «Сводка»...")

# распределение Chicago по числу КТ
ch_kt_counts = {}
for ch, rec in TT_MAP.items():
    kts = rec.get("Контрагенты") or []
    ch_kt_counts[ch] = len([x for x in kts if str(x).strip()])

# распределение КТ по числу Chicago
kt_ch_counts = {}
for kt, rec in BY_CONTRAGENT.items():
    chs = rec.get("Chicago") or []
    kt_ch_counts[kt] = len([x for x in chs if str(x).strip()])

def dist_bucket(n):
    if n == 0: return "0"
    if n == 1: return "1"
    if n == 2: return "2"
    if n == 3: return "3"
    if n <= 5: return "4-5"
    if n <= 9: return "6-9"
    if n <= 19: return "10-19"
    if n <= 49: return "20-49"
    return "50+"

ch_dist = defaultdict(int)
for ch, n in ch_kt_counts.items():
    ch_dist[dist_bucket(n)] += 1

kt_dist = defaultdict(int)
for kt, n in kt_ch_counts.items():
    kt_dist[dist_bucket(n)] += 1

# мусор в именах КТ
musor_counts = defaultdict(int)
kt_with_musor = 0
for kt, rec in BY_CONTRAGENT.items():
    fl = flags_of(kt)
    if any_musor(fl):
        kt_with_musor += 1
        for k, v in fl.items():
            if v:
                musor_counts[k] += 1

# Chicago, у которых среди КТ есть мусорные
ch_with_musor_kt = 0
for ch, rec in TT_MAP.items():
    kts = rec.get("Контрагенты") or []
    if any(any_musor(flags_of(k)) for k in kts):
        ch_with_musor_kt += 1

summary_rows = [
    ("Всего Chicago (TT_MAP)", len(TT_MAP)),
    ("Всего Контрагентов (BY_CONTRAGENT)", len(BY_CONTRAGENT)),
    ("", ""),
    ("--- Chicago по числу КТ ---", ""),
]
for b in ["0", "1", "2", "3", "4-5", "6-9", "10-19", "20-49", "50+"]:
    summary_rows.append((f"  Chicago с {b} КТ", ch_dist.get(b, 0)))

summary_rows.append(("", ""))
summary_rows.append(("--- Контрагенты по числу Chicago ---", ""))
for b in ["0", "1", "2", "3", "4-5", "6-9", "10-19", "20-49", "50+"]:
    summary_rows.append((f"  КТ с {b} Chicago", kt_dist.get(b, 0)))

summary_rows.append(("", ""))
summary_rows.append(("--- Мусор в именах КТ ---", ""))
summary_rows.append(("  Всего КТ с мусором в имени", kt_with_musor))
for k, v in sorted(musor_counts.items()):
    summary_rows.append((f"    {k}", v))
summary_rows.append(("  Chicago, у которых есть мусорный КТ", ch_with_musor_kt))

# ----------------------------- Лист 2. Chicago_2plus_КТ -----------------------------
print("Строю лист «Chicago_2plus_КТ»...")
rows_ch = []
for ch, rec in TT_MAP.items():
    kts = [str(x).strip() for x in (rec.get("Контрагенты") or []) if str(x).strip()]
    if len(kts) < 2:
        continue
    fl_all = [flags_of(k) for k in kts]
    rows_ch.append({
        "Chicago": ch,
        "Сеть": rec.get("Сеть", ""),
        "кол-во_КТ": len(kts),
        "КТ1": kts[0] if len(kts) > 0 else "",
        "КТ2": kts[1] if len(kts) > 1 else "",
        "КТ3": kts[2] if len(kts) > 2 else "",
        "есть_помечен": any(f["мусор_помечен"] for f in fl_all),
        "есть_(*)":     any(f["мусор_(*)"] for f in fl_all),
        "есть_#":       any(f["мусор_#"] for f in fl_all),
        "есть_не_испо": any(f["мусор_не_испо"] for f in fl_all),
        "есть_ё":       any(f["мусор_ё"] for f in fl_all),
        "есть_точка":   any(f["мусор_точка"] for f in fl_all),
    })
rows_ch.sort(key=lambda r: (-r["кол-во_КТ"], r["Chicago"]))
print(f"  Chicago с 2+ КТ: {len(rows_ch):,}")

# ----------------------------- Лист 3. Контрагент_2plus_Chicago -----------------------------
print("Строю лист «Контрагент_2plus_Chicago»...")
rows_kt = []
for kt, rec in BY_CONTRAGENT.items():
    chs = [str(x).strip() for x in (rec.get("Chicago") or []) if str(x).strip()]
    if len(chs) < 2:
        continue
    fl = flags_of(kt)
    rows_kt.append({
        "Контрагент": kt,
        "Сеть": rec.get("Сеть", ""),
        "кол-во_Chicago": len(chs),
        "первые_10_Chicago": ", ".join(chs[:10]) + ("..." if len(chs) > 10 else ""),
        "весь_список_Chicago": ", ".join(chs),
        "есть_помечен": fl["мусор_помечен"],
        "есть_(*)":     fl["мусор_(*)"],
        "есть_#":       fl["мусор_#"],
        "есть_не_испо": fl["мусор_не_испо"],
        "есть_ё":       fl["мусор_ё"],
        "есть_точка":   fl["мусор_точка"],
    })
rows_kt.sort(key=lambda r: (-r["кол-во_Chicago"], r["Контрагент"]))
print(f"  КТ с 2+ Chicago: {len(rows_kt):,}")

# ----------------------------- Лист 4. Мусор_в_именах -----------------------------
print("Строю лист «Мусор_в_именах»...")
rows_musor = []
for kt, rec in BY_CONTRAGENT.items():
    fl = flags_of(kt)
    if not any_musor(fl):
        continue
    chs = [str(x).strip() for x in (rec.get("Chicago") or []) if str(x).strip()]
    rows_musor.append({
        "Контрагент_сырое": kt,
        "Контрагент_чистое": clean_kt_name(kt),
        "Сеть": rec.get("Сеть", ""),
        "кол-во_Chicago": len(chs),
        "какой_мусор": ", ".join([k for k, v in fl.items() if v]),
    })
rows_musor.sort(key=lambda r: r["Контрагент_сырое"].lower())
print(f"  КТ с мусором: {len(rows_musor):,}")

# ----------------------------- Лист 5. Кандидаты_в_один_КТ -----------------------------
print("Строю лист «Кандидаты_в_один_КТ»...")

# группировка по (норм_имя, сеть) — сеть нужна, чтобы не склеивать "Маяк" в разных городах
by_key = defaultdict(list)
for kt, rec in BY_CONTRAGENT.items():
    key = (clean_kt_name(kt), str(rec.get("Сеть", "")))
    by_key[key].append(kt)

rows_cand = []
for (norm, net), raws in by_key.items():
    if len(raws) < 2:
        continue
    raw_sorted = sorted(set(raws))
    # объединение Chicago
    ch_all = set()
    for kt in raw_sorted:
        chs = BY_CONTRAGENT[kt].get("Chicago") or []
        for c in chs:
            c_s = str(c).strip()
            if c_s:
                ch_all.add(c_s)
    rows_cand.append({
        "Норм_имя": norm,
        "Сеть": net,
        "кол-во_сырых": len(raw_sorted),
        "сырые_КТ": " || ".join(raw_sorted),
        "Chicago_объединение": ", ".join(sorted(ch_all)),
    })
rows_cand.sort(key=lambda r: (-r["кол-во_сырых"], r["Норм_имя"]))
print(f"  групп-кандидатов (2+ сырых КТ): {len(rows_cand):,}")

# ----------------------------- Excel -----------------------------
print(f"\nПишу Excel: {OUT_XLSX}")
import pandas as pd
with pd.ExcelWriter(OUT_XLSX, engine="openpyxl") as w:
    pd.DataFrame(summary_rows, columns=["показатель", "значение"]).to_excel(
        w, sheet_name="Сводка", index=False)
    pd.DataFrame(rows_ch).to_excel(w, sheet_name="Chicago_2plus_КТ", index=False)
    pd.DataFrame(rows_kt).to_excel(w, sheet_name="Контрагент_2plus_Chicago", index=False)
    pd.DataFrame(rows_musor).to_excel(w, sheet_name="Мусор_в_именах", index=False)
    pd.DataFrame(rows_cand).to_excel(w, sheet_name="Кандидаты_в_один_КТ", index=False)

print(f"Готово: {OUT_XLSX}")
print("=" * 70)
print(f"# ВЫПОЛНЕНО за {time.time()-t0:.2f} сек")
sys.stdout.flush()
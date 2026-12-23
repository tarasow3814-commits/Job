# обзор_справочника_номенклатура_v2.py
# -*- coding: utf-8 -*-
# Назначение: взять обзор из логов (Пары + Номенклатура_норм),
#             подтянуть к каждой паре Номенклатура_норм по ключу Номенклатура,
#             выгрузить Excel с тремя столбцами + лист проверок.
# Вход:  <ЛОГИ>\Справочник_Номенклатура_обзор_*.xlsx  (последний по имени)
# Выход: <ЛОГИ>\Справочник_Номенклатура_с_норм_<штамп>.xlsx
# Запуск: python "обзор_справочника_номенклатура_v2.py"

import os
import sys
import glob
import time
import datetime as dt

# ----------------------------- Tee-лог -----------------------------
LOG_DIR = r"c:\Users\m.tarasov\Documents\Рабочие документы\2026-10 Октябрь\2026-10-02\Логи"
os.makedirs(LOG_DIR, exist_ok=True)
_stamp = dt.datetime.now().strftime("%Y-%m-%d_%H%M%S")
LOG_PATH = os.path.join(LOG_DIR, f"обзор_справочника_номенклатура_v2_{_stamp}.log")

class Tee:
    def __init__(self, path):
        self.f = open(path, "w", encoding="utf-8")
    def write(self, s):
        sys.__stdout__.write(s)
        self.f.write(s)
    def flush(self):
        sys.__stdout__.flush()
        self.f.flush()

sys.stdout = Tee(LOG_PATH)

print("# Файл: обзор_справочника_номенклатура_v2.py")
print(f"# Время: {dt.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
print(f"# Лог: {LOG_PATH}")
print("=" * 70)

t0 = time.time()

# ----------------------------- Поиск последнего обзора -----------------------------
mask = os.path.join(LOG_DIR, "Справочник_Номенклатура_обзор_*.xlsx")
cands = sorted(glob.glob(mask))
if not cands:
    print(f"ОШИБКА: в {LOG_DIR} нет файлов Справочник_Номенклатура_обзор_*.xlsx")
    sys.exit(1)

IN_XLSX = cands[-1]   # последний по имени = последний по штампу
OUT_XLSX = os.path.join(LOG_DIR, f"Справочник_Номенклатура_с_норм_{_stamp}.xlsx")

print(f"Входной обзор: {IN_XLSX}")
print(f"Выходной файл: {OUT_XLSX}")

# ----------------------------- Чтение листов -----------------------------
import pandas as pd

print("\nЧитаю листы...")
df_pairs = pd.read_excel(IN_XLSX, sheet_name="Пары", dtype=str).fillna("")
df_norm  = pd.read_excel(IN_XLSX, sheet_name="Номенклатура_норм", dtype=str).fillna("")

print(f"  Пары:              {len(df_pairs):,} строк, колонки: {list(df_pairs.columns)}")
print(f"  Номенклатура_норм: {len(df_norm):,} строк, колонки: {list(df_norm.columns)}")

# ----------------------------- Словарь Номенклатура -> Номенклатура_норм -----------------------------
print("\nСтрою словарь Номенклатура -> Номенклатура_норм...")
onec_to_norm = {}
conflicts = []   # одна Номенклатура -> разные норм
for _, r in df_norm.iterrows():
    nom = str(r["Номенклатура"]).strip()
    nrm = str(r["Номенклатура_норм"]).strip()
    if nom in onec_to_norm and onec_to_norm[nom] != nrm:
        conflicts.append((nom, onec_to_norm[nom], nrm))
    else:
        onec_to_norm[nom] = nrm
print(f"  ключей: {len(onec_to_norm):,}")
print(f"  конфликтов (1 Номенклатура -> разные норм): {len(conflicts)}")
for c in conflicts[:20]:
    print(f"    {c[0]!r}: {c[1]!r} vs {c[2]!r}")

# ----------------------------- Подтягиваю норм в Пары -----------------------------
print("\nПодтягиваю Номенклатура_норм в Пары...")
rows = []
no_norm = []          # Номенклатура не нашлась в словаре
for _, r in df_pairs.iterrows():
    prod = str(r["product_name_ru"]).strip()
    nom  = str(r["Номенклатура"]).strip()
    nrm  = onec_to_norm.get(nom, "")
    if not nrm:
        no_norm.append((prod, nom))
    rows.append({
        "product_name_ru": prod,
        "Номенклатура": nom,
        "Номенклатура_норм": nrm,
    })

# сортировка — по Номенклатура_норм, затем по product_name_ru, чтобы глазами легче
rows.sort(key=lambda x: (x["Номенклатура_норм"], x["product_name_ru"]))

print(f"  строк: {len(rows):,}")
print(f"  без норм (не нашлось): {len(no_norm):,}")
for p, n in no_norm[:20]:
    print(f"    {p!r} -> {n!r}")

# ----------------------------- Проверки -----------------------------
from collections import defaultdict
by_norm = defaultdict(set)
for r in rows:
    by_norm[r["Номенклатура_норм"]].add(r["product_name_ru"])

dup_norm = {k: v for k, v in by_norm.items() if len(v) > 1 and k}

checks = [
    ("Всего пар", len(rows)),
    ("Пустых Номенклатура_норм", sum(1 for r in rows if not r["Номенклатура_норм"])),
    ("Конфликтов (1 Номенклатура -> разные норм)", len(conflicts)),
    ("Уникальных Номенклатура_норм", len({r["Номенклатура_норм"] for r in rows if r["Номенклатура_норм"]})),
    ("Номенклатура_норм с 2+ product_name_ru", len(dup_norm)),
]

print("\nПРОВЕРКИ:")
for k, v in checks:
    print(f"  {k:<45} {v:>8,}")

# детально по дублям норм (это и есть будущие задвоения со стороны дашборда)
dup_rows = []
for nrm, prods in sorted(dup_norm.items()):
    dup_rows.append({
        "Номенклатура_норм": nrm,
        "кол-во_product_name_ru": len(prods),
        "product_name_ru": " || ".join(sorted(prods)),
    })
print(f"\nДубли по Номенклатура_норм (2+ product_name_ru): {len(dup_rows)}")
for d in dup_rows[:20]:
    print(f"  [{d['кол-во_product_name_ru']}] {d['Номенклатура_норм']!r}")
    print(f"        {d['product_name_ru']}")

# ----------------------------- Excel -----------------------------
print(f"\nПишу Excel: {OUT_XLSX}")
with pd.ExcelWriter(OUT_XLSX, engine="openpyxl") as w:
    pd.DataFrame(rows).to_excel(w, sheet_name="Пары_с_норм", index=False)
    pd.DataFrame(checks, columns=["показатель", "значение"]).to_excel(
        w, sheet_name="Проверки", index=False)
    if dup_rows:
        pd.DataFrame(dup_rows).to_excel(w, sheet_name="Дубли_по_норм", index=False)

print(f"Готово: {OUT_XLSX}")
print("=" * 70)
print(f"# ВЫПОЛНЕНО за {time.time()-t0:.2f} сек")
sys.stdout.flush()
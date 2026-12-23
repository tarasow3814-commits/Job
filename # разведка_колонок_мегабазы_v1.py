# разведка_колонок_мегабазы_v1.py
# -*- coding: utf-8 -*-
# Назначение: показать список колонок мегабазы v2 (только схема, без данных).
# Вход:  База_данных_Python_Корма_v2.parquet
# Выход: лог + список колонок
# Запуск: python "разведка_колонок_мегабазы_v1.py"

import os, sys, time, datetime as dt
import pyarrow.parquet as pq

LOG_DIR = r"c:\Users\m.tarasov\Documents\Рабочие документы\2026-10 Октябрь\2026-10-02\Логи"
os.makedirs(LOG_DIR, exist_ok=True)
_stamp = dt.datetime.now().strftime("%Y-%m-%d_%H%M%S")
LOG_PATH = os.path.join(LOG_DIR, f"разведка_колонок_мегабазы_v1_{_stamp}.log")

class Tee:
    def __init__(self, path):
        self.f = open(path, "w", encoding="utf-8")
    def write(self, s):
        sys.__stdout__.write(s); self.f.write(s)
    def flush(self):
        sys.__stdout__.flush(); self.f.flush()

sys.stdout = Tee(LOG_PATH)

MB = r"y:\Тарасов М.А\01. Единая база данных Корма (1С + SO&SKU)\База\База_данных_Python_Корма_v2.parquet"

print("# Файл: разведка_колонок_мегабазы_v1.py")
print(f"# Время: {dt.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
print(f"# Лог:   {LOG_PATH}")
print("=" * 70)
print(f"Читаю схему: {MB}")

t0 = time.time()
pf = pq.ParquetFile(MB)
schema = pf.schema_arrow
names = list(schema.names)

print(f"Колонок: {len(names)}")
print(f"Строк:   {pf.metadata.num_rows:,}")
print("=" * 70)

for i, n in enumerate(names, 1):
    print(f"  {i:>3}. {n}")

print("=" * 70)

# --- группировка по префиксам — чтобы понять, что где ---
print("\nГруппировка по префиксам:")
groups = {}
for n in names:
    if n.startswith("onec_"):
        groups.setdefault("onec_*", []).append(n)
    elif n.startswith("cat_"):
        groups.setdefault("cat_*", []).append(n)
    elif n.startswith("_"):
        groups.setdefault("_*", []).append(n)
    else:
        groups.setdefault("прочие", []).append(n)

for g, cols in groups.items():
    print(f"\n  [{g}] — {len(cols)} колонок:")
    for c in cols:
        print(f"    {c}")

print("\n" + "=" * 70)
print(f"# ВЫПОЛНЕНО за {time.time()-t0:.2f} сек")
sys.stdout.flush()
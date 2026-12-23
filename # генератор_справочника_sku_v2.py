# генератор_справочника_sku_v2.py
# -*- coding: utf-8 -*-
# Назначение: из Excel "Справочник_Номенклатура_с_норм_*.xlsx" (лист Пары_с_норм)
#             собрать новый Справочник_SKU_для_Python.py.
# Вход:  <ЛОГИ>\Справочник_Номенклатура_с_норм_*.xlsx (последний по имени)
# Выход: <ЛОГИ>\Справочник_SKU_для_Python.py
# Запуск: python "генератор_справочника_sku_v2.py"

import os
import sys
import glob
import time
import datetime as dt
from collections import defaultdict

# ----------------------------- Tee-лог -----------------------------
LOG_DIR = r"c:\Users\m.tarasov\Documents\Рабочие документы\2026-10 Октябрь\2026-10-02\Логи"
os.makedirs(LOG_DIR, exist_ok=True)
_stamp = dt.datetime.now().strftime("%Y-%m-%d_%H%M%S")
LOG_PATH = os.path.join(LOG_DIR, f"генератор_справочника_sku_v2_{_stamp}.log")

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

print("# Файл: генератор_справочника_sku_v2.py")
print(f"# Время: {dt.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
print(f"# Лог: {LOG_PATH}")
print("=" * 70)

t0 = time.time()

# ----------------------------- Поиск последнего трёхстолбцового Excel -----------------------------
mask = os.path.join(LOG_DIR, "Справочник_Номенклатура_с_норм_*.xlsx")
cands = sorted(glob.glob(mask))
if not cands:
    print(f"ОШИБКА: в {LOG_DIR} нет файлов Справочник_Номенклатура_с_норм_*.xlsx")
    sys.exit(1)

IN_XLSX = cands[-1]
OUT_PY  = os.path.join(LOG_DIR, "Справочник_SKU_для_Python.py")

print(f"Входной Excel: {IN_XLSX}")
print(f"Выходной .py:  {OUT_PY}")

# ----------------------------- Чтение -----------------------------
import pandas as pd

print("\nЧитаю лист «Пары_с_норм»...")
df = pd.read_excel(IN_XLSX, sheet_name="Пары_с_норм", dtype=str).fillna("")
need = {"product_name_ru", "Номенклатура", "Номенклатура_норм"}
if not need.issubset(df.columns):
    print(f"ОШИБКА: нет нужных колонок. Есть: {list(df.columns)}")
    sys.exit(1)
print(f"  строк: {len(df):,}")

# ----------------------------- Сборка словарей -----------------------------
print("\nСобираю SKU_MAP / SKU_MAP_RAW / SKU_MAP_REVERSE...")
SKU_MAP     = {}
SKU_MAP_RAW = {}
problems    = []

for _, r in df.iterrows():
    prod = str(r["product_name_ru"]).strip()
    raw  = str(r["Номенклатура"]).strip()
    nrm  = str(r["Номенклатура_норм"]).strip()

    if not prod:
        problems.append(f"пустой product_name_ru: {r.to_dict()}")
        continue
    if not nrm:
        problems.append(f"пустой Номенклатура_норм: product_name_ru={prod!r}")
        continue
    if prod in SKU_MAP and SKU_MAP[prod] != nrm:
        problems.append(
            f"дубль product_name_ru с разными норм: {prod!r} "
            f"{SKU_MAP[prod]!r} vs {nrm!r}")
    SKU_MAP[prod]     = nrm
    SKU_MAP_RAW[prod] = raw

rev_tmp = defaultdict(list)
for prod, nrm in SKU_MAP.items():
    rev_tmp[nrm].append(prod)
SKU_MAP_REVERSE = {nrm: sorted(set(prods)) for nrm, prods in sorted(rev_tmp.items())}

print(f"  SKU_MAP:          {len(SKU_MAP):,}")
print(f"  SKU_MAP_RAW:      {len(SKU_MAP_RAW):,}")
print(f"  SKU_MAP_REVERSE:  {len(SKU_MAP_REVERSE):,}")
print(f"  проблем:          {len(problems)}")
for p in problems[:20]:
    print(f"    {p}")

# ----------------------------- Рендер -----------------------------
def py_repr(d, indent="    "):
    lines = ["{"]
    for k, v in d.items():
        lines.append(f"{indent}{k!r}: {v!r},")
    lines.append("}")
    return "\n".join(lines)

def py_repr_list(d, indent="    "):
    lines = ["{"]
    for k, v in d.items():
        lines.append(f"{indent}{k!r}: {list(v)!r},")
    lines.append("}")
    return "\n".join(lines)

py_map = py_repr(SKU_MAP)
py_raw = py_repr(SKU_MAP_RAW)
py_rev = py_repr_list(SKU_MAP_REVERSE)

# Шапка — обычная строка (НЕ f-string). Подстановка через .replace().
header = r'''# Справочник_SKU_для_Python.py
# -*- coding: utf-8 -*-
# Назначение: справочник соответствия SKU (дашборд) и Номенклатуры (1С)
#             через нормализованное значение Номенклатура_норм.
# Источник: <IN_XLSX_NAME> (лист "Пары_с_норм")
# Сгенерировано: <STAMP>
#
# Ключевые словари:
#   SKU_MAP          - product_name_ru   -> Номенклатура_норм   (для сборки мегабазы)
#   SKU_MAP_RAW      - product_name_ru   -> Номенклатура (сырое 1С-имя, для справки)
#   SKU_MAP_REVERSE  - Номенклатура_норм -> [product_name_ru, ...]
#
# Функции:
#   clean_onec(s)    - нормализация 1С-имени тем же правилом, что применялось
#                      при построении справочника.
#   sku_to_onec(sku) - product_name_ru -> Номенклатура_норм (или None).
#   onec_to_sku(nrm) - Номенклатура_норм -> [product_name_ru, ...] (или []).
#
# ВАЖНО: при сборке мегабазы 1С-название нормализуется через clean_onec()
#        и связывается с SKU_MAP по Номенклатура_норм. Сырое имя 1С
#        (Номенклатура) для join НЕ используется - иначе снова получим
#        размножение 1С-строк при 1 Номенклатура -> 2 SKU.

import re

SKU_MAP = __PY_MAP__

SKU_MAP_RAW = __PY_RAW__

SKU_MAP_REVERSE = __PY_REV__


# ----------------------------- Нормализация -----------------------------
_SUFFIX_PATTERNS = [
    r"\s*\*\*\s*$",
    r"\s+mask\s*$",
    r"\s+LAR\s*$",
    r"\s+CEAB\s*$",
    r"\s*\(\*\)\s*$",
    r"\s*#\s*$",
    r"\s*\(помечен на удаление\)\s*$",
    r"\s+не исп\w*\s*$",
    r"\s*\.\s*$",
]
_SUFFIX_RE = [re.compile(p, flags=re.IGNORECASE) for p in _SUFFIX_PATTERNS]
_PROMO_RE  = re.compile(r"\bпромо\b|\bpromo\b", flags=re.IGNORECASE)
_MULTI_SP  = re.compile(r"\s{2,}")


def clean_onec(s):
    """Нормализация 1С-имени: убрать суффиксы, промо, ё->е, 1,3->1.3, пробелы."""
    if s is None:
        return ""
    cur = str(s)
    prev = None
    while prev != cur:
        prev = cur
        for rx in _SUFFIX_RE:
            cur = rx.sub("", cur)
        cur = _MULTI_SP.sub(" ", cur).strip()
    cur = _PROMO_RE.sub(" ", cur)
    cur = cur.replace("ё", "е").replace("Ё", "Е")
    cur = re.sub(r"(\d),(\d)", r"\1.\2", cur)
    cur = _MULTI_SP.sub(" ", cur).strip()
    return cur


def sku_to_onec(sku):
    """product_name_ru -> Номенклатура_норм (или None, если нет)."""
    if sku is None:
        return None
    return SKU_MAP.get(str(sku))


def onec_to_sku(nrm):
    """Номенклатура_норм -> список product_name_ru (или [])."""
    if nrm is None:
        return []
    return list(SKU_MAP_REVERSE.get(str(nrm), []))


# ----------------------------- Самопроверка -----------------------------
def _self_check():
    """Лёгкая проверка целостности справочника при импорте."""
    bad = []
    for sku, nrm in SKU_MAP.items():
        if not nrm:
            bad.append("SKU_MAP[%r] -> пусто" % (sku,))
    for nrm, prods in SKU_MAP_REVERSE.items():
        if not prods:
            bad.append("SKU_MAP_REVERSE[%r] -> пустой список" % (nrm,))
    if bad:
        import sys as _sys
        print("Справочник SKU: ПРОБЛЕМЫ:", file=_sys.stderr)
        for b in bad[:20]:
            print("  " + b, file=_sys.stderr)
    return not bad


if __name__ == "__main__":
    print("SKU_MAP:         {:,}".format(len(SKU_MAP)))
    print("SKU_MAP_RAW:     {:,}".format(len(SKU_MAP_RAW)))
    print("SKU_MAP_REVERSE: {:,}".format(len(SKU_MAP_REVERSE)))
    print("_self_check OK:  {}".format(_self_check()))
    for sku in list(SKU_MAP)[:3]:
        print("  {!r} -> {!r}".format(sku, SKU_MAP[sku]))
'''

header = header.replace("<IN_XLSX_NAME>", os.path.basename(IN_XLSX))
header = header.replace("<STAMP>", dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
header = header.replace("__PY_MAP__", py_map)
header = header.replace("__PY_RAW__", py_raw)
header = header.replace("__PY_REV__", py_rev)

print(f"\nПишу .py: {OUT_PY}")
with open(OUT_PY, "w", encoding="utf-8") as f:
    f.write(header)
print(f"Размер: {len(header):,} символов")

import py_compile
try:
    py_compile.compile(OUT_PY, doraise=True)
    print("Синтаксис: OK")
except py_compile.PyCompileError as e:
    print(f"Синтаксис: ОШИБКА\n{e}")

print("=" * 70)
print(f"# ВЫПОЛНЕНО за {time.time()-t0:.2f} сек")
sys.stdout.flush()
# разведка_справочника_номенклатуры_v1.py
# -*- coding: utf-8 -*-
# Назначение: разведка файла Справочник_Номенклатура.xlsx.
#             Что реально лежит в колонках product_name_ru и Номенклатура,
#             есть ли пустые, заглушки, дубли.
# Вход:  C:\Users\m.tarasov\Desktop\Инспектор Excel файлов\Файл\Справочник_Номенклатура.xlsx
# Выход: ...\Логи\разведка_справочника_номенклатуры_v1.log
# Запуск:
#   python "# разведка_справочника_номенклатуры_v1.py"

import os
import re
import sys
import time
from datetime import datetime

import pandas as pd

RUN_START = time.time()
RUN_TIME = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
RUN_FILE = os.path.abspath(__file__)

INPUT_XLSX = r"c:\Users\m.tarasov\Desktop\Инспектор Excel файлов\Файл\Справочник_Номенклатура.xlsx"
LOG_DIR = r"c:\Users\m.tarasov\Documents\Рабочие документы\2026-10 Октябрь\2026-10-01\Логи"
LOG_PATH = os.path.join(LOG_DIR, "разведка_справочника_номенклатуры_v1.log")


class Tee:
    def __init__(self, path):
        os.makedirs(os.path.dirname(path), exist_ok=True)
        self.f = open(path, "w", encoding="utf-8")
    def write(self, s):
        self.f.write(s); sys.__stdout__.write(s)
    def flush(self):
        self.f.flush(); sys.__stdout__.flush()

sys.stdout = Tee(LOG_PATH)


def sep(t):
    print("\n" + "=" * 130); print(t); print("=" * 130)


def safe_str(v):
    if v is None: return ""
    s = str(v).strip()
    return "" if s.lower() in ("nan", "none") else s


DASH_VALUES = {"", "-", "—", "nan", "none", "нет", "n/a", "na", "?"}


def main():
    print("#" * 130)
    print("# РАЗВЕДКА Справочник_Номенклатура.xlsx")
    print(f"# Файл:  {RUN_FILE}")
    print(f"# Время: {RUN_TIME}")
    print(f"# Вход:  {INPUT_XLSX}")
    print("#" * 130)

    if not os.path.exists(INPUT_XLSX):
        print(f"НЕ НАЙДЕН: {INPUT_XLSX}")
        return 1

    sep("1. Общая информация")
    xl = pd.ExcelFile(INPUT_XLSX)
    print(f"Листов: {len(xl.sheet_names)}")
    for sh in xl.sheet_names:
        df = pd.read_excel(INPUT_XLSX, sheet_name=sh)
        print(f"\n  Лист '{sh}': {len(df)} строк, {len(df.columns)} колонок")
        print(f"  Колонки:")
        for c in df.columns:
            non_empty = df[c].notna().sum()
            uniq = df[c].nunique(dropna=True)
            print(f"    '{c}'  (тип={df[c].dtype})  непустых={non_empty}  уник={uniq}")

    sep("2. Все 306 строк — как есть")
    df = pd.read_excel(INPUT_XLSX, sheet_name="Sheet1")
    # Определяем колонки
    if "product_name_ru" not in df.columns or "Номенклатура" not in df.columns:
        print(f"ОШИБКА: нет колонок 'product_name_ru' и 'Номенклатура'. Есть: {list(df.columns)}")
        return 2

    for idx, r in df.iterrows():
        sales = safe_str(r["product_name_ru"])
        onec  = safe_str(r["Номенклатура"])
        grams = safe_str(r.get("grams", ""))
        num   = safe_str(r.get("№", idx + 1))
        print(f"  [{num:>4s}] grams={grams:>6s}  Sales='{sales}'")
        print(f"          1С='{onec}'")

    sep("3. Проверка на пустые/заглушки")
    df["_sales"] = df["product_name_ru"].apply(safe_str)
    df["_onec"]  = df["Номенклатура"].apply(safe_str)

    sales_empty = df[df["_sales"].str.lower().isin(DASH_VALUES)]
    onec_empty  = df[df["_onec"].str.lower().isin(DASH_VALUES)]

    print(f"  Sales пустых/заглушек:  {len(sales_empty)}")
    for _, r in sales_empty.iterrows():
        print(f"    строка {safe_str(r.get('№',''))}: '{safe_str(r['product_name_ru'])}'")

    print(f"  1С пустых/заглушек:     {len(onec_empty)}")
    for _, r in onec_empty.iterrows():
        print(f"    строка {safe_str(r.get('№',''))}: product_name_ru='{safe_str(r['product_name_ru'])}'  →  1С='{safe_str(r['Номенклатура'])}'")

    sep("4. Проверка дублей")
    ok = df[~df["_sales"].str.lower().isin(DASH_VALUES) & ~df["_onec"].str.lower().isin(DASH_VALUES)].copy()

    dup_s = ok[ok.duplicated("_sales", keep=False)].sort_values("_sales")
    if len(dup_s) > 0:
        print(f"\n  Дубли по product_name_ru (Sales): {len(dup_s)} строк, {dup_s['_sales'].nunique()} значений")
        for k, g in dup_s.groupby("_sales"):
            print(f"    '{k}' → {len(g)} значений 1С:")
            for _, r in g.iterrows():
                print(f"       - '{safe_str(r['Номенклатура'])}'")
    else:
        print("\n  Дублей по Sales нет.")

    dup_o = ok[ok.duplicated("_onec", keep=False)].sort_values("_onec")
    if len(dup_o) > 0:
        print(f"\n  Дубли по Номенклатуре (1С): {len(dup_o)} строк, {dup_o['_onec'].nunique()} значений")
        for k, g in dup_o.groupby("_onec"):
            print(f"    '{k}' → {len(g)} значений Sales:")
            for _, r in g.iterrows():
                print(f"       - '{safe_str(r['product_name_ru'])}'")
    else:
        print("\n  Дублей по 1С нет.")

    sep("5. Сравнение с источниками")
    import importlib.util
    CONFIG_PATH = r"y:\Тарасов М.А\01. Единая база данных Корма (1С + SO&SKU)\Код\config.py"
    _spec = importlib.util.spec_from_file_location("config", CONFIG_PATH)
    config = importlib.util.module_from_spec(_spec)
    _spec.loader.exec_module(config)

    YEAR = "2026"
    PERIODS = ["1","2","3","4","5","6","7","8","9"]

    print("  Читаю Sales 2026...")
    s = pd.read_parquet(config.PARQUET_SALES,
                        columns=["product_name_ru", "mars_year", "mars_period"])
    s["_year"] = s["mars_year"].astype(str).str.strip()
    s["_per"] = s["mars_period"].astype(str).str.strip()
    s26 = s[(s["_year"] == YEAR) & (s["_per"].isin(PERIODS))]
    sales_set = {safe_str(x) for x in s26["product_name_ru"].dropna()}
    print(f"  Sales unique product_name_ru: {len(sales_set)}")

    print("  Читаю 1С 2026...")
    o = pd.read_parquet(config.PARQUET_1C,
                        columns=["Номенклатура", "ПериодМарс"])
    o["_per"] = o["ПериодМарс"].astype(str).str.strip()
    o26 = o[o["_per"].isin(PERIODS)]
    onec_set = {safe_str(x) for x in o26["Номенклатура"].dropna()}
    print(f"  1С unique Номенклатура: {len(onec_set)}")

    # Проверяем каждый product_name_ru из Excel
    print("\n  Sales-значения в Excel, которых НЕТ в источнике:")
    cnt = 0
    for v in sorted({safe_str(x) for x in df["product_name_ru"].dropna()}):
        if v in DASH_VALUES: continue
        if v not in sales_set:
            cnt += 1
            print(f"    '{v}'")
    print(f"  Итого: {cnt}")

    print("\n  1С-значения в Excel, которых НЕТ в источнике:")
    cnt = 0
    for v in sorted({safe_str(x) for x in df["Номенклатура"].dropna()}):
        if v in DASH_VALUES: continue
        if v not in onec_set:
            cnt += 1
            print(f"    '{v}'")
    print(f"  Итого: {cnt}")

    # Обратная сторона — чего нет в Excel, но есть в источнике
    print("\n  Sales-SKU 2026, которых нет в Excel:")
    in_excel_s = {safe_str(x) for x in df["product_name_ru"].dropna()} - DASH_VALUES
    missing_s = sorted(sales_set - in_excel_s)
    print(f"  Всего: {len(missing_s)}")
    for v in missing_s[:50]:
        print(f"    '{v}'")

    print("\n  1С-SKU 2026, которых нет в Excel:")
    in_excel_o = {safe_str(x) for x in df["Номенклатура"].dropna()} - DASH_VALUES
    missing_o = sorted(onec_set - in_excel_o)
    print(f"  Всего: {len(missing_o)}")
    for v in missing_o[:50]:
        print(f"    '{v}'")

    sep("ИТОГ")
    print(f"  Строк в Excel:         {len(df)}")
    print(f"  Уникальных Sales:      {df['product_name_ru'].nunique()}")
    print(f"  Уникальных 1С:         {df['Номенклатура'].nunique()}")
    print(f"  Sales пустых:          {len(sales_empty)}")
    print(f"  1С пустых:             {len(onec_empty)}")
    print(f"  Дублей Sales:          {len(dup_s)}")
    print(f"  Дублей 1С:             {len(dup_o)}")
    print(f"  Sales не из источника: {sum(1 for v in df['product_name_ru'].dropna() if safe_str(v) not in sales_set and safe_str(v) not in DASH_VALUES)}")
    print(f"  1С не из источника:    {sum(1 for v in df['Номенклатура'].dropna() if safe_str(v) not in onec_set and safe_str(v) not in DASH_VALUES)}")
    return 0


if __name__ == "__main__":
    try:
        rc = main()
    except Exception as e:
        print(f"\n!! ФАТАЛЬНАЯ ОШИБКА: {e}")
        import traceback
        traceback.print_exc()
        rc = 99
    finally:
        elapsed = time.time() - RUN_START
        print()
        print("#" * 130)
        print(f"# ВЫПОЛНЕНО за {elapsed:.2f} сек")
        print("#" * 130)
        sys.stdout.flush()
    sys.exit(rc or 0)